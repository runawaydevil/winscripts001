<#
.SYNOPSIS
    11-Workstation-Profile.ps1

.DESCRIPTION
    Aplica um perfil conservador de produtividade no Windows, mantendo recursos essenciais.

    O que faz por padrão:
      - Define plano de energia Equilibrado usando powercfg.
      - Verifica e tenta iniciar o Windows Search se ele não estiver desativado.
      - Gera relatório de serviços essenciais, processos e programas de inicialização.
      - Não desativa OneDrive, Windows Search, impressão, Bluetooth, notificações, Defender ou Windows Update.
      - Cria backup JSON antes das alterações.

    O objetivo é produtividade estável, não "otimização" agressiva.

.PARAMETER PowerPlan
    Plano de energia desejado:
      Current         = não altera o plano atual
      Balanced        = plano Equilibrado
      HighPerformance = plano Alto desempenho

    Padrão: Balanced

.PARAMETER EnsureWindowsSearch
    Garante que o serviço Windows Search esteja em execução se ele existir e não estiver desativado.
    Padrão: $true

.PARAMETER EnsurePrintSpooler
    Garante que o Spooler de Impressão esteja em execução se existir e não estiver desativado.
    Padrão: $false

.PARAMETER EnsureBluetoothSupport
    Garante que o serviço Bluetooth Support esteja em execução se existir e não estiver desativado.
    Padrão: $false

.PARAMETER ExplorerProductivityTweaks
    Aplica ajustes leves no Explorer para produtividade:
      - Mostrar extensões de arquivo.
      - Abrir Explorer em "Este Computador".
    Padrão: $true

.PARAMETER SkipReports
    Pula relatórios de processos, startup e serviços.

.PARAMETER ReportOnly
    Apenas registra o que seria aplicado, sem alterar energia, serviços ou registro.

.PARAMETER RestoreFromBackupJson
    Restaura plano de energia e valores de registro a partir de backup JSON gerado por este script.

.PARAMETER LogRoot
    Pasta onde logs, relatórios e backups serão salvos.
    Padrão: C:\ProgramData\WindowsOptimizer\Logs

.EXAMPLE
    .\11-Workstation-Profile.ps1

.EXAMPLE
    .\11-Workstation-Profile.ps1 -ReportOnly

.EXAMPLE
    .\11-Workstation-Profile.ps1 -EnsurePrintSpooler

.EXAMPLE
    .\11-Workstation-Profile.ps1 -PowerPlan Current -ExplorerProductivityTweaks:$false

.EXAMPLE
    .\11-Workstation-Profile.ps1 -RestoreFromBackupJson "C:\ProgramData\WindowsOptimizer\Logs\11-Workstation-Profile-YYYYMMDD-HHMMSS\backup-before.json"

.NOTES
    Risco: Baixo
    Motivo: mudanças padrão são pequenas, reversíveis e preservam recursos essenciais.
#>

[CmdletBinding(SupportsShouldProcess = $true, ConfirmImpact = 'Low')]
param(
    [Parameter(Mandatory = $false)]
    [ValidateSet('Current', 'Balanced', 'HighPerformance')]
    [string]$PowerPlan = 'Balanced',

    [Parameter(Mandatory = $false)]
    [bool]$EnsureWindowsSearch = $true,

    [Parameter(Mandatory = $false)]
    [switch]$EnsurePrintSpooler,

    [Parameter(Mandatory = $false)]
    [switch]$EnsureBluetoothSupport,

    [Parameter(Mandatory = $false)]
    [bool]$ExplorerProductivityTweaks = $true,

    [Parameter(Mandatory = $false)]
    [switch]$SkipReports,

    [Parameter(Mandatory = $false)]
    [switch]$ReportOnly,

    [Parameter(Mandatory = $false)]
    [ValidateNotNullOrEmpty()]
    [string]$RestoreFromBackupJson,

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
$script:BackupJsonFile = $null
$transcriptStarted = $false

$script:PowerSchemes = @{
    Balanced        = '381b4222-f694-41f0-9685-ff5bb260df2e'
    HighPerformance = '8c5e7fda-e8bf-4a96-9a85-a6e23a8c635c'
}

$script:ExplorerRegistryValues = @(
    [PSCustomObject]@{
        Path = 'HKCU:\Software\Microsoft\Windows\CurrentVersion\Explorer\Advanced'
        Name = 'HideFileExt'
        Kind = 'DWord'
        DesiredValue = 0
        Description = 'Mostrar extensões de arquivos conhecidos'
    },
    [PSCustomObject]@{
        Path = 'HKCU:\Software\Microsoft\Windows\CurrentVersion\Explorer\Advanced'
        Name = 'LaunchTo'
        Kind = 'DWord'
        DesiredValue = 1
        Description = 'Abrir Explorer em Este Computador'
    }
)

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

        if ($exitCode -eq 0) {
            Write-Log "$StepName concluído. Código de saída: $exitCode" 'OK'
            return $true
        }

        if ($TreatNonZeroAsWarning) {
            Write-Log "$StepName retornou código $exitCode, tratado como aviso." 'WARN'
            return $true
        }

        Write-Log "$StepName falhou. Código de saída: $exitCode" 'ERROR'
        return $false
    }
    catch {
        Write-Log "$StepName falhou: $($_.Exception.Message)" 'ERROR'
        return $false
    }
}

function Get-PowerCfgPath {
    $powerCfg = Join-Path $env:SystemRoot 'System32\powercfg.exe'
    if (-not (Test-Path -LiteralPath $powerCfg)) {
        throw "powercfg.exe não encontrado."
    }
    return $powerCfg
}

function Get-ActivePowerSchemeGuid {
    $powerCfg = Get-PowerCfgPath
    $output = & $powerCfg '/getactivescheme' 2>&1
    $text = ($output | ForEach-Object { [string]$_ }) -join ' '

    if ($text -match '([a-fA-F0-9]{8}-[a-fA-F0-9]{4}-[a-fA-F0-9]{4}-[a-fA-F0-9]{4}-[a-fA-F0-9]{12})') {
        return $matches[1].ToLowerInvariant()
    }

    return $null
}

function Get-RegistryValueSnapshot {
    param([Parameter(Mandatory = $true)][array]$Entries)

    $snapshot = New-Object System.Collections.Generic.List[object]

    foreach ($entry in $Entries) {
        $exists = $false
        $value = $null
        $kind = $entry.Kind

        if (Test-Path -LiteralPath $entry.Path) {
            try {
                $key = Get-Item -LiteralPath $entry.Path -ErrorAction Stop
                $props = Get-ItemProperty -LiteralPath $entry.Path -ErrorAction Stop

                if ($props.PSObject.Properties.Name -contains $entry.Name) {
                    $exists = $true
                    $value = $props.PSObject.Properties[$entry.Name].Value
                    try { $kind = [string]$key.GetValueKind($entry.Name) } catch {}
                }
            }
            catch {
                Write-Log "Falha ao ler registro $($entry.Path)\$($entry.Name): $($_.Exception.Message)" 'WARN'
            }
        }

        $snapshot.Add([PSCustomObject]@{
            Path = $entry.Path
            Name = $entry.Name
            Exists = $exists
            Value = $value
            Kind = $kind
            Description = $entry.Description
        })
    }

    return $snapshot
}

function Save-Backup {
    $serviceNames = @('WSearch', 'Spooler', 'BthServ', 'Audiosrv', 'AudioEndpointBuilder', 'wuauserv', 'WinDefend')
    $serviceSnapshot = New-Object System.Collections.Generic.List[object]

    foreach ($name in $serviceNames) {
        $svc = Get-CimInstance -ClassName Win32_Service -Filter "Name='$name'" -ErrorAction SilentlyContinue
        if ($svc) {
            $serviceSnapshot.Add([PSCustomObject]@{
                Name = $svc.Name
                DisplayName = $svc.DisplayName
                State = $svc.State
                StartMode = $svc.StartMode
            })
        }
    }

    $backup = [PSCustomObject]@{
        CreatedAt = Get-Date -Format 'yyyy-MM-dd HH:mm:ss'
        ComputerName = $env:COMPUTERNAME
        User = "$env:USERDOMAIN\$env:USERNAME"
        ActivePowerSchemeGuid = Get-ActivePowerSchemeGuid
        Registry = @(Get-RegistryValueSnapshot -Entries $script:ExplorerRegistryValues)
        Services = @($serviceSnapshot)
        Notes = 'Backup criado antes de aplicar 11-Workstation-Profile.ps1'
    }

    $backup | ConvertTo-Json -Depth 6 | Set-Content -LiteralPath $script:BackupJsonFile -Encoding UTF8
    Write-Log "Backup salvo em: $script:BackupJsonFile" 'OK'
}

function Set-RegistryDword {
    param(
        [Parameter(Mandatory = $true)][string]$Path,
        [Parameter(Mandatory = $true)][string]$Name,
        [Parameter(Mandatory = $true)][int]$Value,
        [Parameter(Mandatory = $false)][string]$Description = ''
    )

    $target = "$Path\$Name"

    if ($ReportOnly) {
        Write-Log "[ReportOnly] Definiria $target = $Value | $Description"
        return
    }

    if ($PSCmdlet.ShouldProcess($target, "Set DWORD = $Value")) {
        if (-not (Test-Path -LiteralPath $Path)) {
            New-Item -Path $Path -Force | Out-Null
        }

        New-ItemProperty -LiteralPath $Path -Name $Name -PropertyType DWord -Value $Value -Force | Out-Null
        Write-Log "Registro definido: $target = $Value | $Description" 'OK'
    }
}

function Remove-RegistryValue {
    param(
        [Parameter(Mandatory = $true)][string]$Path,
        [Parameter(Mandatory = $true)][string]$Name
    )

    if (-not (Test-Path -LiteralPath $Path)) { return }

    $props = Get-ItemProperty -LiteralPath $Path -ErrorAction Stop
    if (-not ($props.PSObject.Properties.Name -contains $Name)) { return }

    $target = "$Path\$Name"

    if ($ReportOnly) {
        Write-Log "[ReportOnly] Removeria $target"
        return
    }

    if ($PSCmdlet.ShouldProcess($target, 'Remove registry value')) {
        Remove-ItemProperty -LiteralPath $Path -Name $Name -ErrorAction Stop
        Write-Log "Registro removido: $target" 'OK'
    }
}

function Restore-FromBackup {
    param([Parameter(Mandatory = $true)][string]$BackupPath)

    if (-not (Test-Path -LiteralPath $BackupPath)) {
        throw "Backup JSON não encontrado: $BackupPath"
    }

    $backup = Get-Content -LiteralPath $BackupPath -Raw -Encoding UTF8 | ConvertFrom-Json
    Write-Log "Restaurando backup: $BackupPath"

    if ($backup.ActivePowerSchemeGuid) {
        $guid = [string]$backup.ActivePowerSchemeGuid
        $powerCfg = Get-PowerCfgPath

        if ($ReportOnly) {
            Write-Log "[ReportOnly] Restauraria plano de energia: $guid"
        }
        elseif ($PSCmdlet.ShouldProcess("Power scheme $guid", "Restore active scheme")) {
            Invoke-NativeCommandLogged -StepName 'Restaurar plano de energia' -FilePath $powerCfg -Arguments @('/setactive', $guid) -TreatNonZeroAsWarning | Out-Null
        }
    }

    foreach ($item in $backup.Registry) {
        $path = [string]$item.Path
        $name = [string]$item.Name

        if ([bool]$item.Exists) {
            Set-RegistryDword -Path $path -Name $name -Value ([int]$item.Value) -Description 'Restaurado do backup'
        }
        else {
            Remove-RegistryValue -Path $path -Name $name
        }
    }

    Write-Log "Restauração concluída. Reinicie o Explorer ou saia/entre no usuário para refletir ajustes visuais." 'OK'
}

function Set-WorkstationPowerPlan {
    if ($PowerPlan -eq 'Current') {
        Write-Log "PowerPlan=Current: plano de energia não será alterado."
        return
    }

    $guid = $script:PowerSchemes[$PowerPlan]
    $powerCfg = Get-PowerCfgPath

    if ($ReportOnly) {
        Write-Log "[ReportOnly] Ativaria plano de energia $PowerPlan ($guid)."
        return
    }

    if ($PSCmdlet.ShouldProcess("Power scheme $guid", "powercfg /setactive")) {
        Invoke-NativeCommandLogged -StepName "Ativar plano de energia $PowerPlan" -FilePath $powerCfg -Arguments @('/setactive', $guid) -TreatNonZeroAsWarning | Out-Null
    }
}

function Ensure-ServiceRunningIfSafe {
    param(
        [Parameter(Mandatory = $true)][string]$Name,
        [Parameter(Mandatory = $true)][string]$FriendlyReason
    )

    $svc = Get-CimInstance -ClassName Win32_Service -Filter "Name='$Name'" -ErrorAction SilentlyContinue
    if (-not $svc) {
        Write-Log "Serviço não encontrado: $Name"
        return
    }

    Write-Log "Serviço $Name: Estado=$($svc.State), StartMode=$($svc.StartMode) | $FriendlyReason"

    if ($svc.StartMode -eq 'Disabled') {
        Write-Log "Serviço $Name está desativado. Não vou reativar automaticamente para manter baixo risco." 'WARN'
        return
    }

    if ($svc.State -eq 'Running') {
        return
    }

    if ($ReportOnly) {
        Write-Log "[ReportOnly] Iniciaria serviço $Name."
        return
    }

    if ($PSCmdlet.ShouldProcess("Service $Name", 'Start-Service')) {
        try {
            Start-Service -Name $Name -ErrorAction Stop
            Write-Log "Serviço iniciado: $Name" 'OK'
        }
        catch {
            Write-Log "Falha ao iniciar serviço $Name: $($_.Exception.Message)" 'WARN'
        }
    }
}

function Apply-ExplorerProductivityTweaks {
    if (-not $ExplorerProductivityTweaks) {
        Write-Log "ExplorerProductivityTweaks desativado por parâmetro."
        return
    }

    foreach ($entry in $script:ExplorerRegistryValues) {
        Set-RegistryDword -Path $entry.Path -Name $entry.Name -Value $entry.DesiredValue -Description $entry.Description
    }
}

function Export-Reports {
    if ($SkipReports) {
        Write-Log "SkipReports ativo: relatórios não serão gerados."
        return
    }

    $servicesReport = Join-Path $script:ReportDirectory 'essential-services-report.csv'
    $processReport = Join-Path $script:ReportDirectory 'top-processes-report.csv'
    $startupReport = Join-Path $script:ReportDirectory 'startup-items-report.csv'

    $serviceNames = @('WSearch', 'Spooler', 'BthServ', 'Audiosrv', 'AudioEndpointBuilder', 'wuauserv', 'WinDefend', 'OneSyncSvc')
    $serviceRows = foreach ($name in $serviceNames) {
        $svcs = @(Get-CimInstance -ClassName Win32_Service -ErrorAction SilentlyContinue | Where-Object { $_.Name -eq $name -or $_.Name -like "$name*" })
        foreach ($svc in $svcs) {
            [PSCustomObject]@{
                Name = $svc.Name
                DisplayName = $svc.DisplayName
                State = $svc.State
                StartMode = $svc.StartMode
                PathName = $svc.PathName
            }
        }
    }
    $serviceRows | Export-Csv -LiteralPath $servicesReport -NoTypeInformation -Encoding UTF8

    Get-Process |
        Sort-Object WorkingSet64 -Descending |
        Select-Object -First 40 Name, Id, CPU, @{Name='WorkingSetMB';Expression={[math]::Round($_.WorkingSet64 / 1MB, 2)}}, Path |
        Export-Csv -LiteralPath $processReport -NoTypeInformation -Encoding UTF8

    $startupRows = New-Object System.Collections.Generic.List[object]
    $startupPaths = @(
        'HKCU:\Software\Microsoft\Windows\CurrentVersion\Run',
        'HKLM:\Software\Microsoft\Windows\CurrentVersion\Run'
    )

    foreach ($path in $startupPaths) {
        if (Test-Path -LiteralPath $path) {
            $props = Get-ItemProperty -LiteralPath $path -ErrorAction SilentlyContinue
            foreach ($prop in $props.PSObject.Properties) {
                if ($prop.Name -notmatch '^PS') {
                    $startupRows.Add([PSCustomObject]@{
                        Source = $path
                        Name = $prop.Name
                        Command = [string]$prop.Value
                    })
                }
            }
        }
    }

    $startupFolderPaths = @(
        [Environment]::GetFolderPath('Startup'),
        "$env:ProgramData\Microsoft\Windows\Start Menu\Programs\StartUp"
    )

    foreach ($folder in $startupFolderPaths) {
        if (Test-Path -LiteralPath $folder) {
            Get-ChildItem -LiteralPath $folder -Force -ErrorAction SilentlyContinue | ForEach-Object {
                $startupRows.Add([PSCustomObject]@{
                    Source = $folder
                    Name = $_.Name
                    Command = $_.FullName
                })
            }
        }
    }

    $startupRows | Export-Csv -LiteralPath $startupReport -NoTypeInformation -Encoding UTF8

    Write-Log "Relatório de serviços: $servicesReport" 'OK'
    Write-Log "Relatório de processos: $processReport" 'OK'
    Write-Log "Relatório de inicialização: $startupReport" 'OK'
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
    $script:ReportDirectory = Join-Path $LogRoot "11-Workstation-Profile-$timestamp"
    New-SafeDirectory -Path $script:ReportDirectory

    $script:LogFile = Join-Path $script:ReportDirectory '11-Workstation-Profile.log'
    $script:CommandOutputLog = Join-Path $script:ReportDirectory '11-Workstation-Profile-CommandOutput.log'
    $script:TranscriptPath = Join-Path $script:ReportDirectory '11-Workstation-Profile-Transcript.txt'
    $script:BackupJsonFile = Join-Path $script:ReportDirectory 'backup-before.json'

    New-Item -Path $script:LogFile -ItemType File -Force | Out-Null
    New-Item -Path $script:CommandOutputLog -ItemType File -Force | Out-Null

    try {
        Start-Transcript -Path $script:TranscriptPath -Force | Out-Null
        $transcriptStarted = $true
    }
    catch {}

    Write-Log "=== 11-Workstation-Profile iniciado ==="
    Write-Log "Computador: $env:COMPUTERNAME"
    Write-Log "Usuário: $env:USERDOMAIN\$env:USERNAME"
    Write-Log "Windows: $([Environment]::OSVersion.VersionString)"
    Write-Log "PowerShell: $($PSVersionTable.PSVersion)"
    Write-Log "Administrador: $(Test-IsAdministrator)"
    Write-Log "PowerPlan: $PowerPlan"
    Write-Log "EnsureWindowsSearch: $EnsureWindowsSearch | EnsurePrintSpooler: $EnsurePrintSpooler | EnsureBluetoothSupport: $EnsureBluetoothSupport"
    Write-Log "ExplorerProductivityTweaks: $ExplorerProductivityTweaks"
    Write-Log "ReportOnly: $ReportOnly | WhatIfPreference: $WhatIfPreference"
    Write-Log "Pasta de relatórios: $script:ReportDirectory"

    if ($RestoreFromBackupJson) {
        Restore-FromBackup -BackupPath $RestoreFromBackupJson
        exit 0
    }

    Save-Backup

    Write-Log "Plano de energia ativo antes: $(Get-ActivePowerSchemeGuid)"
    Set-WorkstationPowerPlan
    Write-Log "Plano de energia ativo depois: $(Get-ActivePowerSchemeGuid)"

    if ($EnsureWindowsSearch) {
        Ensure-ServiceRunningIfSafe -Name 'WSearch' -FriendlyReason 'Pesquisa local e indexação para produtividade'
    }

    if ($EnsurePrintSpooler) {
        Ensure-ServiceRunningIfSafe -Name 'Spooler' -FriendlyReason 'Impressoras e geração de PDF por alguns apps'
    }

    if ($EnsureBluetoothSupport) {
        Ensure-ServiceRunningIfSafe -Name 'BthServ' -FriendlyReason 'Periféricos Bluetooth'
    }

    Apply-ExplorerProductivityTweaks
    Export-Reports

    Write-Log "Backup para desfazer: $script:BackupJsonFile"
    Write-Log "Perfil workstation concluído. Se os ajustes do Explorer não aparecerem, reinicie o Explorer ou saia/entre no usuário." 'OK'
    exit 0
}
catch {
    if (-not $script:LogFile) {
        try {
            $fallbackRoot = Join-Path $env:LOCALAPPDATA 'WindowsOptimizer\Logs'
            New-SafeDirectory -Path $fallbackRoot
            $fallbackDir = Join-Path $fallbackRoot ("11-Workstation-Profile-ERROR-{0}" -f (Get-Date -Format 'yyyyMMdd-HHmmss'))
            New-SafeDirectory -Path $fallbackDir
            $script:LogFile = Join-Path $fallbackDir '11-Workstation-Profile-ERROR.log'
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
