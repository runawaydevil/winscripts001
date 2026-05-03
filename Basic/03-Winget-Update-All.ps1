<#
.SYNOPSIS
    04-Winget-Update-All.ps1

.DESCRIPTION
    Atualiza aplicativos instalados usando Windows Package Manager (winget).

    Fluxo conservador:
      1. Verifica se o winget está disponível.
      2. Registra versão do winget e fontes configuradas.
      3. Exporta inventário dos apps detectados pelo winget.
      4. Mostra/salva prévia das atualizações disponíveis com "winget upgrade".
      5. Opcionalmente atualiza fontes com "winget source update".
      6. Executa "winget upgrade --all" com opções seguras.
      7. Salva nova prévia pós-atualização.

    O script não força reinicialização por padrão.
    O script não inclui pacotes com versão desconhecida por padrão.
    O script não atualiza pacotes pinned por padrão.
    O script não usa modo silent por padrão.

.PARAMETER ReportOnly
    Apenas gera relatório de fontes, inventário e atualizações disponíveis.
    Não executa "winget source update" nem "winget upgrade --all".

.PARAMETER IncludeUnknown
    Inclui pacotes cuja versão instalada não pode ser determinada pelo winget.
    Corresponde a --include-unknown.

.PARAMETER IncludePinned
    Inclui pacotes com pin não bloqueante.
    Corresponde a --include-pinned.
    Pacotes com pin bloqueante continuam bloqueados pelo comportamento do winget.

.PARAMETER Silent
    Executa instaladores em modo silencioso quando suportado.
    Corresponde a --silent.
    Pode fazer alguns updates falharem se o instalador não suportar modo silencioso.

.PARAMETER AllowReboot
    Permite reinicialização se aplicável.
    Corresponde a --allow-reboot.
    Não recomendado para execução manual sem planejamento.

.PARAMETER AcceptAgreements
    Aceita acordos de fonte e pacote para evitar prompts.
    Ativado por padrão.

.PARAMETER DisableInteractivity
    Desativa prompts interativos do winget.
    Ativado por padrão.

.PARAMETER SkipSourceUpdate
    Não executa "winget source update" antes da atualização.

.PARAMETER Source
    Restringe a atualização a uma fonte específica.
    Exemplos: winget, msstore.

.PARAMETER Scope
    Filtra o escopo dos pacotes instalados.
    Valores aceitos pelo winget: user ou machine.

.PARAMETER LogRoot
    Pasta onde logs, relatórios e exportações serão salvos.
    Padrão: C:\ProgramData\WindowsOptimizer\Logs

.EXAMPLE
    .\04-Winget-Update-All.ps1 -ReportOnly

.EXAMPLE
    .\04-Winget-Update-All.ps1

.EXAMPLE
    .\04-Winget-Update-All.ps1 -Silent

.EXAMPLE
    .\04-Winget-Update-All.ps1 -IncludeUnknown -IncludePinned

.EXAMPLE
    .\04-Winget-Update-All.ps1 -Source winget -Scope machine

.NOTES
    Risco: Baixo
    Observação honesta: o risco do script é baixo, mas cada instalador chamado pelo winget
    pode ter seu próprio comportamento. Por isso o script registra logs e não permite reboot
    por padrão.
#>

[CmdletBinding(SupportsShouldProcess = $true, ConfirmImpact = 'Low')]
param(
    [Parameter(Mandatory = $false)]
    [switch]$ReportOnly,

    [Parameter(Mandatory = $false)]
    [switch]$IncludeUnknown,

    [Parameter(Mandatory = $false)]
    [switch]$IncludePinned,

    [Parameter(Mandatory = $false)]
    [switch]$Silent,

    [Parameter(Mandatory = $false)]
    [switch]$AllowReboot,

    [Parameter(Mandatory = $false)]
    [bool]$AcceptAgreements = $true,

    [Parameter(Mandatory = $false)]
    [bool]$DisableInteractivity = $true,

    [Parameter(Mandatory = $false)]
    [switch]$SkipSourceUpdate,

    [Parameter(Mandatory = $false)]
    [ValidateNotNullOrEmpty()]
    [string]$Source,

    [Parameter(Mandatory = $false)]
    [ValidateSet('user', 'machine')]
    [string]$Scope,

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
$transcriptStarted = $false

function Test-IsAdministrator {
    $identity = [Security.Principal.WindowsIdentity]::GetCurrent()
    $principal = New-Object Security.Principal.WindowsPrincipal($identity)
    return $principal.IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)
}

function New-SafeDirectory {
    param(
        [Parameter(Mandatory = $true)]
        [string]$Path
    )

    if (-not (Test-Path -LiteralPath $Path)) {
        New-Item -Path $Path -ItemType Directory -Force | Out-Null
    }
}

function Write-Log {
    param(
        [Parameter(Mandatory = $true)]
        [string]$Message,

        [Parameter(Mandatory = $false)]
        [ValidateSet('INFO', 'WARN', 'ERROR', 'OK')]
        [string]$Level = 'INFO'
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
    param(
        [Parameter(Mandatory = $true)]
        [string]$Argument
    )

    if ($Argument -match '[\s"]') {
        return '"' + ($Argument -replace '"', '""') + '"'
    }

    return $Argument
}

function Find-WingetExecutable {
    $command = Get-Command winget.exe -ErrorAction SilentlyContinue

    if ($null -ne $command -and (Test-Path -LiteralPath $command.Source)) {
        return $command.Source
    }

    $windowsApps = Join-Path $env:LOCALAPPDATA 'Microsoft\WindowsApps\winget.exe'
    if (Test-Path -LiteralPath $windowsApps) {
        return $windowsApps
    }

    $systemContextCandidates = @(Get-ChildItem -LiteralPath "$env:ProgramFiles\WindowsApps" -Filter 'winget.exe' -Recurse -ErrorAction SilentlyContinue |
        Sort-Object LastWriteTime -Descending)

    if ($systemContextCandidates.Count -gt 0) {
        return $systemContextCandidates[0].FullName
    }

    return $null
}

function Invoke-NativeCommandLogged {
    param(
        [Parameter(Mandatory = $true)]
        [string]$StepName,

        [Parameter(Mandatory = $true)]
        [string]$FilePath,

        [Parameter(Mandatory = $false)]
        [string[]]$Arguments = @(),

        [Parameter(Mandatory = $false)]
        [string]$OutputFile,

        [Parameter(Mandatory = $false)]
        [switch]$TreatNonZeroAsWarning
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

        if ($OutputFile) {
            $output | ForEach-Object { [string]$_ } | Set-Content -LiteralPath $OutputFile -Encoding UTF8
        }

        foreach ($line in $output) {
            $text = [string]$line
            Write-Host $text
            Add-Content -LiteralPath $script:CommandOutputLog -Value $text -Encoding UTF8
        }

        if ($exitCode -eq 0) {
            Write-Log "$StepName concluído. Código de saída: $exitCode" 'OK'
            $success = $true
        }
        elseif ($TreatNonZeroAsWarning) {
            Write-Log "$StepName terminou com código não-zero, tratado como aviso. Código: $exitCode" 'WARN'
            $success = $true
        }
        else {
            Write-Log "$StepName falhou ou terminou com erro. Código de saída: $exitCode" 'ERROR'
            $success = $false
        }

        return [PSCustomObject]@{
            StepName = $StepName
            Command  = $displayCommand
            ExitCode = $exitCode
            Success  = $success
            OutputFile = $OutputFile
        }
    }
    catch {
        Write-Log "$StepName falhou: $($_.Exception.Message)" 'ERROR'
        return [PSCustomObject]@{
            StepName = $StepName
            Command  = $displayCommand
            ExitCode = -1
            Success  = $false
            OutputFile = $OutputFile
        }
    }
}

function New-CommonWingetArgs {
    $args = New-Object System.Collections.Generic.List[string]

    if ($AcceptAgreements) {
        $args.Add('--accept-source-agreements')
        $args.Add('--accept-package-agreements')
    }

    if ($DisableInteractivity) {
        $args.Add('--disable-interactivity')
    }

    if ($Source) {
        $args.Add('--source')
        $args.Add($Source)
    }

    if ($Scope) {
        $args.Add('--scope')
        $args.Add($Scope)
    }

    return [string[]]$args
}

function New-UpgradeAllArgs {
    $args = New-Object System.Collections.Generic.List[string]
    $args.Add('upgrade')
    $args.Add('--all')

    foreach ($arg in (New-CommonWingetArgs)) {
        $args.Add($arg)
    }

    if ($IncludeUnknown) {
        $args.Add('--include-unknown')
    }

    if ($IncludePinned) {
        $args.Add('--include-pinned')
    }

    if ($Silent) {
        $args.Add('--silent')
    }

    if ($AllowReboot) {
        $args.Add('--allow-reboot')
    }

    $wingetRunLog = Join-Path $script:ReportDirectory 'winget-upgrade-all.log'
    $args.Add('--log')
    $args.Add($wingetRunLog)

    return [string[]]$args
}

function New-UpgradePreviewArgs {
    $args = New-Object System.Collections.Generic.List[string]
    $args.Add('upgrade')

    foreach ($arg in (New-CommonWingetArgs)) {
        $args.Add($arg)
    }

    if ($IncludeUnknown) {
        $args.Add('--include-unknown')
    }

    if ($IncludePinned) {
        $args.Add('--include-pinned')
    }

    return [string[]]$args
}

function Export-WingetInventory {
    param(
        [Parameter(Mandatory = $true)]
        [string]$WingetPath,

        [Parameter(Mandatory = $true)]
        [string]$OutputPath,

        [Parameter(Mandatory = $true)]
        [string]$StepName
    )

    $args = New-Object System.Collections.Generic.List[string]
    $args.Add('export')
    $args.Add('--output')
    $args.Add($OutputPath)

    if ($AcceptAgreements) {
        $args.Add('--accept-source-agreements')
    }

    if ($DisableInteractivity) {
        $args.Add('--disable-interactivity')
    }

    if ($Source) {
        $args.Add('--source')
        $args.Add($Source)
    }

    $args.Add('--include-versions')

    # O export pode retornar aviso quando apps instalados não têm correspondência em fonte conhecida.
    # Isso é útil para relatório, não necessariamente uma falha do fluxo de update.
    return Invoke-NativeCommandLogged -StepName $StepName -FilePath $WingetPath -Arguments ([string[]]$args) -TreatNonZeroAsWarning
}

try {
    if ([Environment]::OSVersion.Platform -ne [PlatformID]::Win32NT) {
        throw "Este script deve ser executado no Windows."
    }

    New-SafeDirectory -Path $LogRoot

    $timestamp = Get-Date -Format 'yyyyMMdd-HHmmss'
    $script:ReportDirectory = Join-Path $LogRoot "04-Winget-Update-All-$timestamp"
    New-SafeDirectory -Path $script:ReportDirectory

    $script:LogFile = Join-Path $script:ReportDirectory "04-Winget-Update-All.log"
    $script:CommandOutputLog = Join-Path $script:ReportDirectory "04-Winget-Update-All-CommandOutput.log"
    $script:TranscriptPath = Join-Path $script:ReportDirectory "04-Winget-Update-All-Transcript.txt"

    New-Item -Path $script:LogFile -ItemType File -Force | Out-Null
    New-Item -Path $script:CommandOutputLog -ItemType File -Force | Out-Null

    try {
        Start-Transcript -Path $script:TranscriptPath -Force | Out-Null
        $transcriptStarted = $true
    }
    catch {
        # O log próprio continua funcionando mesmo se o transcript falhar.
    }

    Write-Log "=== 04-Winget-Update-All iniciado ==="
    Write-Log "Computador: $env:COMPUTERNAME"
    Write-Log "Usuário: $env:USERDOMAIN\$env:USERNAME"
    Write-Log "Windows: $([Environment]::OSVersion.VersionString)"
    Write-Log "PowerShell: $($PSVersionTable.PSVersion)"
    Write-Log "Administrador: $(Test-IsAdministrator)"
    Write-Log "ReportOnly: $ReportOnly"
    Write-Log "IncludeUnknown: $IncludeUnknown | IncludePinned: $IncludePinned | Silent: $Silent | AllowReboot: $AllowReboot"
    Write-Log "AcceptAgreements: $AcceptAgreements | DisableInteractivity: $DisableInteractivity"
    Write-Log "SkipSourceUpdate: $SkipSourceUpdate | Source: $Source | Scope: $Scope"
    Write-Log "Pasta de relatórios: $script:ReportDirectory"

    if ($AllowReboot) {
        Write-Log "AllowReboot ativado: o winget poderá permitir reinicialização se o instalador solicitar. Use só com janela de manutenção." 'WARN'
    }

    if ($IncludeUnknown) {
        Write-Log "IncludeUnknown ativado: pacotes sem versão detectável poderão ser atualizados. Isso é menos previsível." 'WARN'
    }

    if ($IncludePinned) {
        Write-Log "IncludePinned ativado: pacotes com pin não bloqueante poderão ser atualizados." 'WARN'
    }

    if ($Silent) {
        Write-Log "Silent ativado: instaladores serão executados em modo silencioso quando suportado. Alguns instaladores podem falhar se não suportarem." 'WARN'
    }

    $wingetPath = Find-WingetExecutable
    if (-not $wingetPath) {
        throw "winget.exe não foi encontrado. Instale/atualize o App Installer pela Microsoft Store ou registre o App Installer para este usuário."
    }

    Write-Log "winget encontrado em: $wingetPath" 'OK'

    $results = New-Object System.Collections.Generic.List[object]

    $versionFile = Join-Path $script:ReportDirectory 'winget-version.txt'
    $results.Add((Invoke-NativeCommandLogged -StepName 'WinGet version' -FilePath $wingetPath -Arguments @('--version') -OutputFile $versionFile))

    $sourceListFile = Join-Path $script:ReportDirectory 'winget-source-list-before.txt'
    $results.Add((Invoke-NativeCommandLogged -StepName 'WinGet source list' -FilePath $wingetPath -Arguments @('source', 'list') -OutputFile $sourceListFile -TreatNonZeroAsWarning))

    $inventoryBefore = Join-Path $script:ReportDirectory 'winget-inventory-before.json'
    $results.Add((Export-WingetInventory -WingetPath $wingetPath -OutputPath $inventoryBefore -StepName 'WinGet export inventory before'))

    $previewBefore = Join-Path $script:ReportDirectory 'winget-upgrades-before.txt'
    $results.Add((Invoke-NativeCommandLogged -StepName 'WinGet upgrade preview before' -FilePath $wingetPath -Arguments (New-UpgradePreviewArgs) -OutputFile $previewBefore -TreatNonZeroAsWarning))

    if ($ReportOnly) {
        Write-Log "ReportOnly ativo: não será executado source update nem upgrade --all." 'WARN'
    }
    else {
        if (-not $SkipSourceUpdate) {
            if ($PSCmdlet.ShouldProcess('WinGet sources', 'winget source update')) {
                $sourceUpdateArgs = @('source', 'update')
                if ($AcceptAgreements) {
                    $sourceUpdateArgs += '--accept-source-agreements'
                }
                if ($DisableInteractivity) {
                    $sourceUpdateArgs += '--disable-interactivity'
                }

                $results.Add((Invoke-NativeCommandLogged -StepName 'WinGet source update' -FilePath $wingetPath -Arguments $sourceUpdateArgs -TreatNonZeroAsWarning))
            }
        }
        else {
            Write-Log "Source update pulado por parâmetro -SkipSourceUpdate." 'WARN'
        }

        $upgradeArgs = New-UpgradeAllArgs

        if ($PSCmdlet.ShouldProcess('Installed WinGet packages', 'winget upgrade --all')) {
            $results.Add((Invoke-NativeCommandLogged -StepName 'WinGet upgrade all' -FilePath $wingetPath -Arguments $upgradeArgs))
        }

        $previewAfter = Join-Path $script:ReportDirectory 'winget-upgrades-after.txt'
        $results.Add((Invoke-NativeCommandLogged -StepName 'WinGet upgrade preview after' -FilePath $wingetPath -Arguments (New-UpgradePreviewArgs) -OutputFile $previewAfter -TreatNonZeroAsWarning))

        $inventoryAfter = Join-Path $script:ReportDirectory 'winget-inventory-after.json'
        $results.Add((Export-WingetInventory -WingetPath $wingetPath -OutputPath $inventoryAfter -StepName 'WinGet export inventory after'))
    }

    Write-Log "=== Resumo ==="
    foreach ($result in $results) {
        $status = if ($result.Success) { 'OK' } else { 'FALHOU' }
        Write-Log (" - {0}: {1} | ExitCode={2}" -f $result.StepName, $status, $result.ExitCode)
        if ($result.OutputFile) {
            Write-Log ("   Arquivo: {0}" -f $result.OutputFile)
        }
    }

    $failed = @($results | Where-Object { -not $_.Success })
    if ($failed.Count -gt 0) {
        Write-Log "Concluído com falhas. Veja a pasta de relatórios e os logs do winget." 'ERROR'
        Write-Log "Pasta de relatórios: $script:ReportDirectory"
        exit 1
    }

    if ($ReportOnly) {
        Write-Log "Relatório concluído. Nenhuma atualização foi aplicada." 'OK'
    }
    else {
        Write-Log "Atualização concluída. Verifique 'winget-upgrades-after.txt' para pendências restantes." 'OK'
    }

    Write-Log "Pasta de relatórios: $script:ReportDirectory"
    exit 0
}
catch {
    if (-not $script:LogFile) {
        try {
            $fallbackRoot = "$env:ProgramData\WindowsOptimizer\Logs"
            New-SafeDirectory -Path $fallbackRoot
            $fallbackDir = Join-Path $fallbackRoot ("04-Winget-Update-All-ERROR-{0}" -f (Get-Date -Format 'yyyyMMdd-HHmmss'))
            New-SafeDirectory -Path $fallbackDir
            $script:LogFile = Join-Path $fallbackDir '04-Winget-Update-All-ERROR.log'
            New-Item -Path $script:LogFile -ItemType File -Force | Out-Null
        }
        catch {
            # Sem log possível.
        }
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
    catch {
        # Ignorar erro ao finalizar transcript.
    }
}
