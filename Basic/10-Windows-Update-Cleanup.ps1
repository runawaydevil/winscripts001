<#
.SYNOPSIS
    22-Windows-Update-Cleanup.ps1

.DESCRIPTION
    Limpa cache problemático do Windows Update quando há erro de download/instalação.

    Estratégia conservadora:
      - Exige Administrador.
      - Para serviços relacionados a Windows Update.
      - Renomeia caches para backup com timestamp em vez de apagar diretamente.
      - Reinicia serviços no final.
      - Gera logs detalhados.
      - Não redefine ACLs de serviço por padrão.
      - Não força reboot.

    Modos:
      DownloadOnly:
        Renomeia C:\Windows\SoftwareDistribution\Download.
      ResetSoftwareDistribution:
        Renomeia Download e DataStore.
      ResetUpdateStores:
        Renomeia Download, DataStore e C:\Windows\System32\catroot2.

.PARAMETER Mode
    DownloadOnly, ResetSoftwareDistribution ou ResetUpdateStores.
    Padrão: DownloadOnly.

.PARAMETER DeleteOldBackupsOlderThanDays
    Remove backups antigos criados pelo script se forem mais velhos que N dias.
    Padrão: 0, não remove backups.

.PARAMETER StopUsoSvc
    Também tenta parar UsoSvc. Pode falhar em algumas builds, e isso é normal.

.PARAMETER DoNotRestartServices
    Não reinicia serviços no final.
    Não recomendado.

.PARAMETER ReportOnly
    Simula o fluxo sem parar serviços nem renomear pastas.

.PARAMETER LogRoot
    Pasta onde logs e relatórios serão salvos.
    Padrão: C:\ProgramData\WindowsOptimizer\Logs

.EXAMPLE
    .\22-Windows-Update-Cleanup.ps1

.EXAMPLE
    .\22-Windows-Update-Cleanup.ps1 -Mode ResetSoftwareDistribution

.EXAMPLE
    .\22-Windows-Update-Cleanup.ps1 -Mode ResetUpdateStores

.EXAMPLE
    .\22-Windows-Update-Cleanup.ps1 -ReportOnly

.NOTES
    Risco: Médio.
    Depois de limpar cache, o Windows Update pode demorar mais na próxima verificação,
    porque vai recriar cache e baixar novamente o que precisar.
#>

[CmdletBinding(SupportsShouldProcess = $true, ConfirmImpact = 'Medium')]
param(
    [Parameter(Mandatory = $false)]
    [ValidateSet('DownloadOnly', 'ResetSoftwareDistribution', 'ResetUpdateStores')]
    [string]$Mode = 'DownloadOnly',

    [Parameter(Mandatory = $false)]
    [ValidateRange(0, 3650)]
    [int]$DeleteOldBackupsOlderThanDays = 0,

    [Parameter(Mandatory = $false)]
    [switch]$StopUsoSvc,

    [Parameter(Mandatory = $false)]
    [switch]$DoNotRestartServices,

    [Parameter(Mandatory = $false)]
    [switch]$ReportOnly,

    [Parameter(Mandatory = $false)]
    [ValidateNotNullOrEmpty()]
    [string]$LogRoot = "$env:ProgramData\WindowsOptimizer\Logs"
)

Set-StrictMode -Version 2.0
$ErrorActionPreference = 'Stop'

$script:LogFile = $null
$script:TranscriptPath = $null
$script:ReportDirectory = $null
$script:ActionCsv = $null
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

function Add-ActionRow {
    param(
        [Parameter(Mandatory = $true)][string]$Action,
        [Parameter(Mandatory = $true)][string]$Target,
        [Parameter(Mandatory = $false)][string]$Status = '',
        [Parameter(Mandatory = $false)][string]$Message = ''
    )

    [PSCustomObject]@{
        Timestamp = Get-Date -Format 'yyyy-MM-dd HH:mm:ss'
        Action = $Action
        Target = $Target
        Status = $Status
        Message = $Message
    } | Export-Csv -LiteralPath $script:ActionCsv -NoTypeInformation -Encoding UTF8 -Append
}

function Test-PendingReboot {
    $paths = @(
        'HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Component Based Servicing\RebootPending',
        'HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\WindowsUpdate\Auto Update\RebootRequired'
    )

    foreach ($path in $paths) {
        if (Test-Path -LiteralPath $path) {
            return $true
        }
    }

    try {
        $pending = Get-ItemProperty -LiteralPath 'HKLM:\SYSTEM\CurrentControlSet\Control\Session Manager' -Name PendingFileRenameOperations -ErrorAction SilentlyContinue
        if ($pending.PendingFileRenameOperations) {
            return $true
        }
    }
    catch {}

    return $false
}

function Stop-ServiceSafe {
    param([Parameter(Mandatory = $true)][string]$Name)

    $svc = Get-Service -Name $Name -ErrorAction SilentlyContinue
    if (-not $svc) {
        Write-Log "Serviço não encontrado: $Name" 'WARN'
        Add-ActionRow -Action 'StopService' -Target $Name -Status 'NotFound'
        return
    }

    if ($svc.Status -eq 'Stopped') {
        Write-Log "Serviço já parado: $Name"
        Add-ActionRow -Action 'StopService' -Target $Name -Status 'AlreadyStopped'
        return
    }

    if ($ReportOnly) {
        Write-Log "[ReportOnly] Pararia serviço: $Name"
        Add-ActionRow -Action 'StopService' -Target $Name -Status 'WouldStop'
        return
    }

    if ($PSCmdlet.ShouldProcess("Service $Name", 'Stop-Service')) {
        try {
            Stop-Service -Name $Name -Force -ErrorAction Stop
            $svc.WaitForStatus('Stopped', '00:00:30')
            Write-Log "Serviço parado: $Name" 'OK'
            Add-ActionRow -Action 'StopService' -Target $Name -Status 'Stopped'
        }
        catch {
            Write-Log "Falha ao parar serviço $Name: $($_.Exception.Message)" 'WARN'
            Add-ActionRow -Action 'StopService' -Target $Name -Status 'Failed' -Message $_.Exception.Message
        }
    }
}

function Start-ServiceSafe {
    param([Parameter(Mandatory = $true)][string]$Name)

    $svc = Get-Service -Name $Name -ErrorAction SilentlyContinue
    if (-not $svc) {
        Add-ActionRow -Action 'StartService' -Target $Name -Status 'NotFound'
        return
    }

    if ($svc.Status -eq 'Running') {
        Add-ActionRow -Action 'StartService' -Target $Name -Status 'AlreadyRunning'
        return
    }

    if ($ReportOnly) {
        Write-Log "[ReportOnly] Iniciaria serviço: $Name"
        Add-ActionRow -Action 'StartService' -Target $Name -Status 'WouldStart'
        return
    }

    if ($PSCmdlet.ShouldProcess("Service $Name", 'Start-Service')) {
        try {
            Start-Service -Name $Name -ErrorAction Stop
            Write-Log "Serviço iniciado: $Name" 'OK'
            Add-ActionRow -Action 'StartService' -Target $Name -Status 'Started'
        }
        catch {
            Write-Log "Falha ao iniciar serviço $Name: $($_.Exception.Message)" 'WARN'
            Add-ActionRow -Action 'StartService' -Target $Name -Status 'Failed' -Message $_.Exception.Message
        }
    }
}

function Rename-CacheFolder {
    param(
        [Parameter(Mandatory = $true)][string]$Path,
        [Parameter(Mandatory = $true)][string]$Label
    )

    if (-not (Test-Path -LiteralPath $Path)) {
        Write-Log "Cache não encontrado: $Path" 'WARN'
        Add-ActionRow -Action 'RenameCache' -Target $Path -Status 'NotFound'
        return
    }

    $parent = Split-Path -Path $Path -Parent
    $leaf = Split-Path -Path $Path -Leaf
    $backupPath = Join-Path $parent ("{0}.WindowsOptimizerBackup.{1}" -f $leaf, (Get-Date -Format 'yyyyMMdd-HHmmss'))

    if ($ReportOnly) {
        Write-Log "[ReportOnly] Renomearia $Path para $backupPath"
        Add-ActionRow -Action 'RenameCache' -Target $Path -Status 'WouldRename' -Message $backupPath
        return
    }

    if ($PSCmdlet.ShouldProcess($Path, "Rename to $backupPath")) {
        try {
            Move-Item -LiteralPath $Path -Destination $backupPath -ErrorAction Stop
            Write-Log "Cache renomeado: $Path -> $backupPath" 'OK'
            Add-ActionRow -Action 'RenameCache' -Target $Path -Status 'Renamed' -Message $backupPath
        }
        catch {
            Write-Log "Falha ao renomear $Path: $($_.Exception.Message)" 'ERROR'
            Add-ActionRow -Action 'RenameCache' -Target $Path -Status 'Failed' -Message $_.Exception.Message
        }
    }
}

function Remove-OldBackups {
    if ($DeleteOldBackupsOlderThanDays -le 0) {
        return
    }

    $cutoff = (Get-Date).AddDays(-$DeleteOldBackupsOlderThanDays)
    $roots = @(
        Join-Path $env:SystemRoot 'SoftwareDistribution',
        Join-Path $env:SystemRoot 'System32'
    )

    foreach ($root in $roots) {
        if (-not (Test-Path -LiteralPath $root)) {
            continue
        }

        $items = @(Get-ChildItem -LiteralPath $root -Force -ErrorAction SilentlyContinue | Where-Object {
            $_.Name -like '*.WindowsOptimizerBackup.*' -and $_.LastWriteTime -lt $cutoff
        })

        foreach ($item in $items) {
            if ($ReportOnly) {
                Write-Log "[ReportOnly] Removeria backup antigo: $($item.FullName)"
                Add-ActionRow -Action 'DeleteOldBackup' -Target $item.FullName -Status 'WouldDelete'
                continue
            }

            if ($PSCmdlet.ShouldProcess($item.FullName, 'Remove old WindowsOptimizer backup')) {
                try {
                    Remove-Item -LiteralPath $item.FullName -Recurse -Force -ErrorAction Stop
                    Write-Log "Backup antigo removido: $($item.FullName)" 'OK'
                    Add-ActionRow -Action 'DeleteOldBackup' -Target $item.FullName -Status 'Deleted'
                }
                catch {
                    Write-Log "Falha ao remover backup antigo $($item.FullName): $($_.Exception.Message)" 'WARN'
                    Add-ActionRow -Action 'DeleteOldBackup' -Target $item.FullName -Status 'Failed' -Message $_.Exception.Message
                }
            }
        }
    }
}

try {
    if ([Environment]::OSVersion.Platform -ne [PlatformID]::Win32NT) {
        throw "Este script deve ser executado no Windows."
    }

    if (-not (Test-IsAdministrator)) {
        throw "Execute este script como Administrador."
    }

    New-SafeDirectory -Path $LogRoot

    $timestamp = Get-Date -Format 'yyyyMMdd-HHmmss'
    $script:ReportDirectory = Join-Path $LogRoot "22-Windows-Update-Cleanup-$timestamp"
    New-SafeDirectory -Path $script:ReportDirectory

    $script:LogFile = Join-Path $script:ReportDirectory '22-Windows-Update-Cleanup.log'
    $script:TranscriptPath = Join-Path $script:ReportDirectory '22-Windows-Update-Cleanup-Transcript.txt'
    $script:ActionCsv = Join-Path $script:ReportDirectory 'windows-update-cleanup-actions.csv'

    New-Item -Path $script:LogFile -ItemType File -Force | Out-Null
    'Timestamp,Action,Target,Status,Message' | Set-Content -LiteralPath $script:ActionCsv -Encoding UTF8

    try {
        Start-Transcript -Path $script:TranscriptPath -Force | Out-Null
        $transcriptStarted = $true
    }
    catch {}

    Write-Log "=== 22-Windows-Update-Cleanup iniciado ==="
    Write-Log "Mode: $Mode | ReportOnly: $ReportOnly | WhatIfPreference: $WhatIfPreference"
    Write-Log "StopUsoSvc: $StopUsoSvc | DoNotRestartServices: $DoNotRestartServices"
    Write-Log "DeleteOldBackupsOlderThanDays: $DeleteOldBackupsOlderThanDays"
    Write-Log "Pasta de relatórios: $script:ReportDirectory"

    if (Test-PendingReboot) {
        Write-Log "Há sinais de reinicialização pendente. O ideal é reiniciar antes/depois de mexer em Windows Update." 'WARN'
    }

    $services = New-Object System.Collections.Generic.List[string]
    $services.Add('bits')
    $services.Add('wuauserv')
    $services.Add('cryptsvc')
    if ($StopUsoSvc) { $services.Add('usosvc') }

    foreach ($svc in $services) {
        Stop-ServiceSafe -Name $svc
    }

    $softwareDistribution = Join-Path $env:SystemRoot 'SoftwareDistribution'
    $download = Join-Path $softwareDistribution 'Download'
    $dataStore = Join-Path $softwareDistribution 'DataStore'
    $catroot2 = Join-Path $env:SystemRoot 'System32\catroot2'

    switch ($Mode) {
        'DownloadOnly' {
            Rename-CacheFolder -Path $download -Label 'SoftwareDistribution Download'
        }
        'ResetSoftwareDistribution' {
            Rename-CacheFolder -Path $download -Label 'SoftwareDistribution Download'
            Rename-CacheFolder -Path $dataStore -Label 'SoftwareDistribution DataStore'
        }
        'ResetUpdateStores' {
            Rename-CacheFolder -Path $download -Label 'SoftwareDistribution Download'
            Rename-CacheFolder -Path $dataStore -Label 'SoftwareDistribution DataStore'
            Rename-CacheFolder -Path $catroot2 -Label 'catroot2'
        }
    }

    Remove-OldBackups

    if (-not $DoNotRestartServices) {
        # cryptsvc antes ajuda catroot2 a ser recriado quando necessário.
        foreach ($svc in @('cryptsvc', 'bits', 'wuauserv')) {
            Start-ServiceSafe -Name $svc
        }

        if ($StopUsoSvc) {
            Start-ServiceSafe -Name 'usosvc'
        }
    }
    else {
        Write-Log "DoNotRestartServices ativo: serviços não foram reiniciados. Não deixe isso assim sem motivo." 'WARN'
    }

    Write-Log "Ações: $script:ActionCsv"
    Write-Log "Concluído. Abra Configurações > Windows Update e verifique atualizações. A próxima verificação pode demorar mais." 'OK'
    exit 0
}
catch {
    if (-not $script:LogFile) {
        try {
            $fallbackRoot = Join-Path $env:LOCALAPPDATA 'WindowsOptimizer\Logs'
            New-SafeDirectory -Path $fallbackRoot
            $fallbackDir = Join-Path $fallbackRoot ("22-Windows-Update-Cleanup-ERROR-{0}" -f (Get-Date -Format 'yyyyMMdd-HHmmss'))
            New-SafeDirectory -Path $fallbackDir
            $script:LogFile = Join-Path $fallbackDir '22-Windows-Update-Cleanup-ERROR.log'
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
