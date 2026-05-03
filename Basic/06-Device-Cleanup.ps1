<#
.SYNOPSIS
    17-Device-Cleanup.ps1

.DESCRIPTION
    Audita e, opcionalmente, remove dispositivos antigos/desconectados conhecidos pelo Windows.

    Por padrão, este script é AUDIT-ONLY:
      - Lista dispositivos PnP conhecidos mas não presentes.
      - Gera CSV/JSON com candidatos.
      - NÃO remove nada sem o parâmetro -RemoveDisconnected.

    Remoção:
      - Usa pnputil /remove-device <InstanceId>.
      - Não usa /force por padrão.
      - Não usa /reboot por padrão.
      - Restringe classes removíveis por uma allowlist.
      - Bloqueia classes críticas por uma denylist.

    Risco: Alto.
    Motivo: remover dispositivos do histórico PnP pode afetar drivers, pareamentos Bluetooth,
    impressoras, adaptadores, dispositivos USB e periféricos que você reconectar depois.

.PARAMETER RemoveDisconnected
    Executa a remoção dos candidatos filtrados.
    Sem este parâmetro, o script apenas audita.

.PARAMETER IncludeClasses
    Classes PnP permitidas para remoção.
    Padrão conservador: USB, HIDClass, Mouse, Keyboard, Bluetooth, Image, Media, Printer, Ports, WPD.

.PARAMETER ExcludeClasses
    Classes sempre bloqueadas.
    Padrão: System, Display, Net, DiskDrive, Volume, Processor, Firmware, Computer, SoftwareDevice,
    SCSIAdapter, Storage, Monitor, USBDevice.

.PARAMETER IncludeInstanceIdRegex
    Regex opcional: só inclui dispositivos cujo InstanceId bata com o padrão.

.PARAMETER ExcludeInstanceIdRegex
    Regex opcional: exclui dispositivos cujo InstanceId bata com o padrão.

.PARAMETER IncludeFriendlyNameRegex
    Regex opcional: só inclui dispositivos cujo FriendlyName bata com o padrão.

.PARAMETER ExcludeFriendlyNameRegex
    Regex opcional: exclui dispositivos cujo FriendlyName bata com o padrão.

.PARAMETER MinDaysSinceRemoval
    Se o Windows expuser DEVPKEY_Device_LastRemovalDate, remove apenas itens removidos há pelo menos N dias.
    Padrão: 0.
    Observação: muitos dispositivos não têm essa propriedade disponível.

.PARAMETER AllowMissingRemovalDate
    Quando MinDaysSinceRemoval > 0, permite candidatos sem LastRemovalDate.
    Sem este parâmetro, eles são pulados.

.PARAMETER Subtree
    Passa /subtree para pnputil /remove-device.
    Risco maior: remove subárvore inteira, incluindo filhos.

.PARAMETER Force
    Passa /force para pnputil /remove-device.
    Risco muito maior. Só use se você sabe exatamente o que está fazendo.

.PARAMETER AllowReboot
    Passa /reboot para pnputil /remove-device.
    Não recomendado fora de janela de manutenção.

.PARAMETER ScanAfter
    Executa pnputil /scan-devices após remoções.

.PARAMETER ReportOnly
    Mesmo com -RemoveDisconnected, não remove nada. Útil para validar filtros.

.PARAMETER LogRoot
    Pasta onde logs e relatórios serão salvos.
    Padrão: C:\ProgramData\WindowsOptimizer\Logs

.EXAMPLE
    .\17-Device-Cleanup.ps1

.EXAMPLE
    .\17-Device-Cleanup.ps1 -RemoveDisconnected -WhatIf

.EXAMPLE
    .\17-Device-Cleanup.ps1 -RemoveDisconnected -IncludeClasses USB,Bluetooth -MinDaysSinceRemoval 30

.EXAMPLE
    .\17-Device-Cleanup.ps1 -RemoveDisconnected -IncludeInstanceIdRegex '^USB\\' -ExcludeFriendlyNameRegex 'Logitech|YubiKey'

.NOTES
    Recomendação honesta:
      1. Rode primeiro sem -RemoveDisconnected.
      2. Revise o CSV.
      3. Rode com -WhatIf.
      4. Só então use -RemoveDisconnected.
#>

[CmdletBinding(SupportsShouldProcess = $true, ConfirmImpact = 'High')]
param(
    [Parameter(Mandatory = $false)]
    [switch]$RemoveDisconnected,

    [Parameter(Mandatory = $false)]
    [string[]]$IncludeClasses = @('USB', 'HIDClass', 'Mouse', 'Keyboard', 'Bluetooth', 'Image', 'Media', 'Printer', 'Ports', 'WPD'),

    [Parameter(Mandatory = $false)]
    [string[]]$ExcludeClasses = @('System', 'Display', 'Net', 'DiskDrive', 'Volume', 'Processor', 'Firmware', 'Computer', 'SoftwareDevice', 'SCSIAdapter', 'Storage', 'Monitor', 'USBDevice'),

    [Parameter(Mandatory = $false)]
    [string]$IncludeInstanceIdRegex,

    [Parameter(Mandatory = $false)]
    [string]$ExcludeInstanceIdRegex,

    [Parameter(Mandatory = $false)]
    [string]$IncludeFriendlyNameRegex,

    [Parameter(Mandatory = $false)]
    [string]$ExcludeFriendlyNameRegex,

    [Parameter(Mandatory = $false)]
    [ValidateRange(0, 3650)]
    [int]$MinDaysSinceRemoval = 0,

    [Parameter(Mandatory = $false)]
    [switch]$AllowMissingRemovalDate,

    [Parameter(Mandatory = $false)]
    [switch]$Subtree,

    [Parameter(Mandatory = $false)]
    [switch]$Force,

    [Parameter(Mandatory = $false)]
    [switch]$AllowReboot,

    [Parameter(Mandatory = $false)]
    [switch]$ScanAfter,

    [Parameter(Mandatory = $false)]
    [switch]$ReportOnly,

    [Parameter(Mandatory = $false)]
    [ValidateNotNullOrEmpty()]
    [string]$LogRoot = "$env:ProgramData\WindowsOptimizer\Logs"
)

Set-StrictMode -Version 2.0
$ErrorActionPreference = 'Stop'

$script:LogFile = $null
$script:CommandOutputLog = $null
$script:TranscriptPath = $null
$script:ReportDirectory = $null
$script:CandidatesCsv = $null
$script:CandidatesJson = $null
$script:RemovalCsv = $null
$transcriptStarted = $false

function Test-IsAdministrator {
    $identity = [Security.Principal.WindowsIdentity]::GetCurrent()
    $principal = New-Object Security.Principal.WindowsPrincipal($identity)
    return $principal.IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)
}

function New-SafeDirectory {
    param([Parameter(Mandatory = $true)][string]$Path)

    if (-not (Test-Path -LiteralPath $Path)) {
        New-Item -Path $Path -ItemType Directory -Force | Out-Null
    }
}

function Write-Log {
    param(
        [Parameter(Mandatory = $true)][string]$Message,
        [Parameter(Mandatory = $false)][ValidateSet('INFO', 'WARN', 'ERROR', 'OK')][string]$Level = 'INFO'
    )

    $timestamp = Get-Date -Format 'yyyy-MM-dd HH:mm:ss'
    $line = "[$timestamp][$Level] $Message"

    switch ($Level) {
        'ERROR' { Write-Host $line -ForegroundColor Red }
        'WARN'  { Write-Host $line -ForegroundColor Yellow }
        'OK'    { Write-Host $line -ForegroundColor Green }
        default { Write-Host $line }
    }

    if ($script:LogFile) {
        Add-Content -LiteralPath $script:LogFile -Value $line -Encoding UTF8
    }
}

function ConvertTo-CommandLineArgument {
    param([Parameter(Mandatory = $true)][string]$Argument)

    if ($Argument -match '[\s"]') {
        return '"' + ($Argument -replace '"', '""') + '"'
    }

    return $Argument
}

function Invoke-NativeCommandLogged {
    param(
        [Parameter(Mandatory = $true)][string]$StepName,
        [Parameter(Mandatory = $true)][string]$FilePath,
        [Parameter(Mandatory = $false)][string[]]$Arguments = @(),
        [Parameter(Mandatory = $false)][switch]$TreatNonZeroAsWarning
    )

    $displayCommand = "$FilePath $($Arguments -join ' ')"
    Write-Log "Iniciando: $StepName"
    Write-Log "Comando: $displayCommand"

    $quotedArgs = $Arguments | ForEach-Object { ConvertTo-CommandLineArgument -Argument $_ }
    $cmdLine = '"' + $FilePath + '" ' + ($quotedArgs -join ' ')

    Add-Content -LiteralPath $script:CommandOutputLog -Value "" -Encoding UTF8
    Add-Content -LiteralPath $script:CommandOutputLog -Value "===== $StepName =====" -Encoding UTF8
    Add-Content -LiteralPath $script:CommandOutputLog -Value $cmdLine -Encoding UTF8

    try {
        $output = & "$env:ComSpec" /d /c $cmdLine 2>&1
        $exitCode = $LASTEXITCODE

        foreach ($line in $output) {
            $text = [string]$line
            Write-Host $text
            Add-Content -LiteralPath $script:CommandOutputLog -Value $text -Encoding UTF8
        }

        $success = $exitCode -eq 0
        if ($success) {
            Write-Log "$StepName concluído. Código: $exitCode" 'OK'
        }
        elseif ($TreatNonZeroAsWarning) {
            Write-Log "$StepName retornou código $exitCode, tratado como aviso." 'WARN'
            $success = $true
        }
        else {
            Write-Log "$StepName falhou. Código: $exitCode" 'ERROR'
        }

        return [PSCustomObject]@{
            StepName = $StepName
            Command = $displayCommand
            ExitCode = $exitCode
            Success = $success
            Output = @($output | ForEach-Object { [string]$_ })
        }
    }
    catch {
        Write-Log "$StepName falhou: $($_.Exception.Message)" 'ERROR'
        return [PSCustomObject]@{
            StepName = $StepName
            Command = $displayCommand
            ExitCode = -1
            Success = $false
            Output = @($_.Exception.Message)
        }
    }
}

function Get-PnPUtilPath {
    $path = Join-Path $env:SystemRoot 'System32\pnputil.exe'
    if (-not (Test-Path -LiteralPath $path)) {
        throw "pnputil.exe não encontrado em $path."
    }
    return $path
}

function Get-DevicePropertyValue {
    param(
        [Parameter(Mandatory = $true)][string]$InstanceId,
        [Parameter(Mandatory = $true)][string]$KeyName
    )

    if (-not (Get-Command Get-PnpDeviceProperty -ErrorAction SilentlyContinue)) {
        return $null
    }

    try {
        $prop = Get-PnpDeviceProperty -InstanceId $InstanceId -KeyName $KeyName -ErrorAction Stop
        if ($null -ne $prop -and $prop.PSObject.Properties.Name -contains 'Data') {
            return $prop.Data
        }
    }
    catch {
        return $null
    }

    return $null
}

function Test-RegexMatchOrSkip {
    param(
        [Parameter(Mandatory = $true)][string]$Value,
        [Parameter(Mandatory = $false)][string]$IncludeRegex,
        [Parameter(Mandatory = $false)][string]$ExcludeRegex
    )

    if ($IncludeRegex -and ($Value -notmatch $IncludeRegex)) {
        return $false
    }

    if ($ExcludeRegex -and ($Value -match $ExcludeRegex)) {
        return $false
    }

    return $true
}

function Get-DisconnectedDevices {
    Write-Log "Carregando dispositivos PnP conhecidos..."
    $allDevices = @(Get-PnpDevice -ErrorAction Stop)
    $presentDevices = @(Get-PnpDevice -PresentOnly -ErrorAction Stop)

    $presentMap = @{}
    foreach ($device in $presentDevices) {
        if ($device.InstanceId) {
            $presentMap[$device.InstanceId] = $true
        }
    }

    $disconnected = @($allDevices | Where-Object {
        $_.InstanceId -and -not $presentMap.ContainsKey($_.InstanceId)
    })

    Write-Log "Dispositivos conhecidos: $($allDevices.Count)"
    Write-Log "Dispositivos presentes: $($presentDevices.Count)"
    Write-Log "Dispositivos desconectados detectados: $($disconnected.Count)"

    return $disconnected
}

function Get-DeviceCandidateRows {
    $devices = @(Get-DisconnectedDevices)
    $rows = New-Object System.Collections.Generic.List[object]
    $cutoff = (Get-Date).AddDays(-$MinDaysSinceRemoval)

    foreach ($device in $devices) {
        $class = [string]$device.Class
        $friendlyName = [string]$device.FriendlyName
        $instanceId = [string]$device.InstanceId
        $status = [string]$device.Status

        $lastRemovalRaw = Get-DevicePropertyValue -InstanceId $instanceId -KeyName 'DEVPKEY_Device_LastRemovalDate'
        $lastArrivalRaw = Get-DevicePropertyValue -InstanceId $instanceId -KeyName 'DEVPKEY_Device_LastArrivalDate'
        $manufacturer = Get-DevicePropertyValue -InstanceId $instanceId -KeyName 'DEVPKEY_Device_Manufacturer'
        $service = Get-DevicePropertyValue -InstanceId $instanceId -KeyName 'DEVPKEY_Device_Service'

        $lastRemovalDate = $null
        if ($lastRemovalRaw -is [datetime]) {
            $lastRemovalDate = $lastRemovalRaw
        }
        elseif ($lastRemovalRaw) {
            try {
                $lastRemovalDate = [datetime]::Parse([string]$lastRemovalRaw)
            }
            catch {
                $lastRemovalDate = $null
            }
        }

        $reason = New-Object System.Collections.Generic.List[string]
        $eligible = $true

        if ($ExcludeClasses -contains $class) {
            $eligible = $false
            $reason.Add("ClassExcluded:$class")
        }

        if ($IncludeClasses.Count -gt 0 -and -not ($IncludeClasses -contains $class)) {
            $eligible = $false
            $reason.Add("ClassNotInIncludeList:$class")
        }

        if (-not (Test-RegexMatchOrSkip -Value $instanceId -IncludeRegex $IncludeInstanceIdRegex -ExcludeRegex $ExcludeInstanceIdRegex)) {
            $eligible = $false
            $reason.Add('InstanceIdRegexFiltered')
        }

        if (-not (Test-RegexMatchOrSkip -Value $friendlyName -IncludeRegex $IncludeFriendlyNameRegex -ExcludeRegex $ExcludeFriendlyNameRegex)) {
            $eligible = $false
            $reason.Add('FriendlyNameRegexFiltered')
        }

        if ($MinDaysSinceRemoval -gt 0) {
            if ($lastRemovalDate) {
                if ($lastRemovalDate -gt $cutoff) {
                    $eligible = $false
                    $reason.Add("LastRemovalTooRecent:$($lastRemovalDate.ToString('yyyy-MM-dd'))")
                }
            }
            elseif (-not $AllowMissingRemovalDate) {
                $eligible = $false
                $reason.Add('MissingLastRemovalDate')
            }
        }

        if ($eligible) {
            $reason.Add('Eligible')
        }

        $rows.Add([PSCustomObject]@{
            Timestamp = Get-Date -Format 'yyyy-MM-dd HH:mm:ss'
            EligibleForRemoval = $eligible
            Reason = ($reason -join ';')
            Class = $class
            Status = $status
            FriendlyName = $friendlyName
            InstanceId = $instanceId
            Manufacturer = [string]$manufacturer
            Service = [string]$service
            LastRemovalDate = if ($lastRemovalDate) { $lastRemovalDate.ToString('yyyy-MM-dd HH:mm:ss') } else { '' }
            LastArrivalDate = if ($lastArrivalRaw) { [string]$lastArrivalRaw } else { '' }
        })
    }

    return $rows
}

function Add-RemovalReportRow {
    param(
        [Parameter(Mandatory = $true)][object]$Candidate,
        [Parameter(Mandatory = $true)][string]$Action,
        [Parameter(Mandatory = $false)][string]$Message = '',
        [Parameter(Mandatory = $false)][int]$ExitCode = 0
    )

    [PSCustomObject]@{
        Timestamp = Get-Date -Format 'yyyy-MM-dd HH:mm:ss'
        Action = $Action
        ExitCode = $ExitCode
        Message = $Message
        Class = $Candidate.Class
        FriendlyName = $Candidate.FriendlyName
        InstanceId = $Candidate.InstanceId
        Reason = $Candidate.Reason
    } | Export-Csv -LiteralPath $script:RemovalCsv -NoTypeInformation -Encoding UTF8 -Append
}

function Remove-DeviceCandidate {
    param([Parameter(Mandatory = $true)][object]$Candidate)

    $pnputil = Get-PnPUtilPath
    $args = New-Object System.Collections.Generic.List[string]
    $args.Add('/remove-device')
    $args.Add([string]$Candidate.InstanceId)

    if ($Subtree) { $args.Add('/subtree') }
    if ($Force) { $args.Add('/force') }
    if ($AllowReboot) { $args.Add('/reboot') }

    if ($ReportOnly) {
        Write-Log "[ReportOnly] Removeria dispositivo: $($Candidate.FriendlyName) | $($Candidate.InstanceId)" 'WARN'
        Add-RemovalReportRow -Candidate $Candidate -Action 'WouldRemove' -Message 'ReportOnly'
        return
    }

    if ($PSCmdlet.ShouldProcess($Candidate.InstanceId, "pnputil /remove-device")) {
        $result = Invoke-NativeCommandLogged -StepName "Remover dispositivo: $($Candidate.FriendlyName)" -FilePath $pnputil -Arguments ([string[]]$args)
        if ($result.Success) {
            Add-RemovalReportRow -Candidate $Candidate -Action 'Removed' -Message 'pnputil returned success' -ExitCode $result.ExitCode
        }
        else {
            Add-RemovalReportRow -Candidate $Candidate -Action 'Failed' -Message (($result.Output -join ' ') -replace '\s+', ' ') -ExitCode $result.ExitCode
        }
    }
    else {
        Add-RemovalReportRow -Candidate $Candidate -Action 'SkippedByWhatIfOrConfirm' -Message 'ShouldProcess skipped'
    }
}

try {
    if ([Environment]::OSVersion.Platform -ne [PlatformID]::Win32NT) {
        throw "Este script deve ser executado no Windows."
    }

    try {
        New-SafeDirectory -Path $LogRoot
    }
    catch {
        $LogRoot = Join-Path $env:LOCALAPPDATA 'WindowsOptimizer\Logs'
        New-SafeDirectory -Path $LogRoot
    }

    $timestamp = Get-Date -Format 'yyyyMMdd-HHmmss'
    $script:ReportDirectory = Join-Path $LogRoot "17-Device-Cleanup-$timestamp"
    New-SafeDirectory -Path $script:ReportDirectory

    $script:LogFile = Join-Path $script:ReportDirectory '17-Device-Cleanup.log'
    $script:CommandOutputLog = Join-Path $script:ReportDirectory '17-Device-Cleanup-CommandOutput.log'
    $script:TranscriptPath = Join-Path $script:ReportDirectory '17-Device-Cleanup-Transcript.txt'
    $script:CandidatesCsv = Join-Path $script:ReportDirectory 'disconnected-device-candidates.csv'
    $script:CandidatesJson = Join-Path $script:ReportDirectory 'disconnected-device-candidates.json'
    $script:RemovalCsv = Join-Path $script:ReportDirectory 'device-removal-report.csv'

    New-Item -Path $script:LogFile -ItemType File -Force | Out-Null
    New-Item -Path $script:CommandOutputLog -ItemType File -Force | Out-Null
    'Timestamp,Action,ExitCode,Message,Class,FriendlyName,InstanceId,Reason' | Set-Content -LiteralPath $script:RemovalCsv -Encoding UTF8

    try {
        Start-Transcript -Path $script:TranscriptPath -Force | Out-Null
        $transcriptStarted = $true
    }
    catch {}

    Write-Log "=== 17-Device-Cleanup iniciado ==="
    Write-Log "Computador: $env:COMPUTERNAME"
    Write-Log "Usuário: $env:USERDOMAIN\$env:USERNAME"
    Write-Log "Windows: $([Environment]::OSVersion.VersionString)"
    Write-Log "PowerShell: $($PSVersionTable.PSVersion)"
    Write-Log "Administrador: $(Test-IsAdministrator)"
    Write-Log "RemoveDisconnected: $RemoveDisconnected"
    Write-Log "ReportOnly: $ReportOnly | WhatIfPreference: $WhatIfPreference"
    Write-Log "IncludeClasses: $($IncludeClasses -join ', ')"
    Write-Log "ExcludeClasses: $($ExcludeClasses -join ', ')"
    Write-Log "MinDaysSinceRemoval: $MinDaysSinceRemoval | AllowMissingRemovalDate: $AllowMissingRemovalDate"
    Write-Log "Subtree: $Subtree | Force: $Force | AllowReboot: $AllowReboot | ScanAfter: $ScanAfter"
    Write-Log "Pasta de relatórios: $script:ReportDirectory"

    if ($Force) {
        Write-Log "Force ativado: isso pode remover até dispositivo crítico se seus filtros forem ruins. Use com extrema cautela." 'ERROR'
    }

    if ($Subtree) {
        Write-Log "Subtree ativado: filhos do dispositivo também podem ser removidos." 'WARN'
    }

    if ($AllowReboot) {
        Write-Log "AllowReboot ativado: pnputil poderá reiniciar se necessário. Use só em janela de manutenção." 'WARN'
    }

    if (-not (Get-Command Get-PnpDevice -ErrorAction SilentlyContinue)) {
        throw "Get-PnpDevice não está disponível nesta sessão. Execute no Windows PowerShell/PowerShell com o módulo PnpDevice disponível."
    }

    if (-not (Get-Command Get-PnpDeviceProperty -ErrorAction SilentlyContinue)) {
        Write-Log "Get-PnpDeviceProperty não está disponível. O script continuará sem propriedades extras como LastRemovalDate/Manufacturer." 'WARN'
    }

    if ($RemoveDisconnected -and -not (Test-IsAdministrator)) {
        throw "Para remover dispositivos, execute como Administrador. Auditoria sem remoção pode rodar sem admin."
    }

    $candidates = @(Get-DeviceCandidateRows)
    $candidates | Sort-Object EligibleForRemoval, Class, FriendlyName | Export-Csv -LiteralPath $script:CandidatesCsv -NoTypeInformation -Encoding UTF8
    $candidates | ConvertTo-Json -Depth 5 | Set-Content -LiteralPath $script:CandidatesJson -Encoding UTF8

    $eligible = @($candidates | Where-Object { $_.EligibleForRemoval })
    $blocked = @($candidates | Where-Object { -not $_.EligibleForRemoval })

    Write-Log "Candidatos elegíveis: $($eligible.Count)"
    Write-Log "Candidatos bloqueados pelos filtros: $($blocked.Count)"
    Write-Log "CSV de candidatos: $script:CandidatesCsv"
    Write-Log "JSON de candidatos: $script:CandidatesJson"

    if (-not $RemoveDisconnected) {
        Write-Log "Modo auditoria: nada será removido. Para remover, rode com -RemoveDisconnected depois de revisar o CSV." 'WARN'
        exit 0
    }

    if ($eligible.Count -eq 0) {
        Write-Log "Nenhum candidato elegível para remoção." 'OK'
        exit 0
    }

    foreach ($candidate in $eligible) {
        Remove-DeviceCandidate -Candidate $candidate
    }

    if ($ScanAfter) {
        $pnputil = Get-PnPUtilPath
        if ($ReportOnly) {
            Write-Log "[ReportOnly] Executaria pnputil /scan-devices."
        }
        elseif ($PSCmdlet.ShouldProcess('Plug and Play manager', 'pnputil /scan-devices')) {
            Invoke-NativeCommandLogged -StepName 'Scan devices after cleanup' -FilePath $pnputil -Arguments @('/scan-devices') -TreatNonZeroAsWarning | Out-Null
        }
    }

    Write-Log "Relatório de remoção: $script:RemovalCsv"
    Write-Log "Device cleanup concluído. Se algo importante sumiu, reconectar o dispositivo geralmente força redetecção, mas driver/configuração personalizada pode precisar reinstalação." 'WARN'
    exit 0
}
catch {
    if (-not $script:LogFile) {
        try {
            $fallbackRoot = Join-Path $env:LOCALAPPDATA 'WindowsOptimizer\Logs'
            New-SafeDirectory -Path $fallbackRoot
            $fallbackDir = Join-Path $fallbackRoot ("17-Device-Cleanup-ERROR-{0}" -f (Get-Date -Format 'yyyyMMdd-HHmmss'))
            New-SafeDirectory -Path $fallbackDir
            $script:LogFile = Join-Path $fallbackDir '17-Device-Cleanup-ERROR.log'
            New-Item -Path $script:LogFile -ItemType File -Force | Out-Null
        }
        catch {}
    }

    Write-Log "Erro fatal: $($_.Exception.Message)" 'ERROR'
    exit 1
}
finally {
    try {
        if ($transcriptStarted) {
            Stop-Transcript | Out-Null
        }
    }
    catch {}
}
