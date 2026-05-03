<#
.SYNOPSIS
    23-ContextMenu-Cleanup.ps1

.DESCRIPTION
    Audita e, opcionalmente, remove/desativa entradas inúteis ou quebradas do menu de contexto.

    Por padrão, este script é AUDIT-ONLY:
      - Lista verbos estáticos e handlers shellex comuns.
      - Detecta comandos apontando para executáveis ausentes.
      - Detecta handlers COM/CLSID ausentes ou com DLL inexistente.
      - Gera CSV/JSON.
      - NÃO remove nada sem -RemoveEntries.

    Remoção:
      - Exporta backup .reg de cada chave antes.
      - Por padrão, desativa renomeando a chave para DisabledByWindowsOptimizer_...
      - Se -DeleteInsteadOfDisable for usado, apaga a chave após backup.
      - Pergunta manualmente por cada entrada, exceto com -AutoApprove -IUnderstandRisk.

.PARAMETER RemoveEntries
    Permite desativar/remover entradas filtradas. Sem isso, apenas audita.

.PARAMETER BrokenOnly
    Só considera entradas quebradas como candidatas para remoção.

.PARAMETER NameRegex
    Regex para filtrar por nome da entrada.

.PARAMETER PathRegex
    Regex para filtrar pelo caminho de Registro.

.PARAMETER IncludeProtected
    Inclui entradas protegidas/sistema como candidatas.
    Não recomendado.

.PARAMETER DeleteInsteadOfDisable
    Deleta a chave em vez de renomear/desativar.
    Mais arriscado. Backup .reg ainda é criado.

.PARAMETER IncludeHKCU
    Audita HKCU:\Software\Classes.
    Padrão: $true

.PARAMETER IncludeHKLM
    Audita HKLM:\Software\Classes.
    Padrão: $true

.PARAMETER AutoApprove
    Não pergunta entrada por entrada. Requer -IUnderstandRisk.

.PARAMETER IUnderstandRisk
    Confirmação explícita para permitir -AutoApprove.

.PARAMETER ReportOnly
    Simula o fluxo sem alterar o Registro.

.PARAMETER LogRoot
    Pasta onde logs, relatórios e backups serão salvos.
    Padrão: C:\ProgramData\WindowsOptimizer\Logs

.EXAMPLE
    .\23-ContextMenu-Cleanup.ps1

.EXAMPLE
    .\23-ContextMenu-Cleanup.ps1 -BrokenOnly

.EXAMPLE
    .\23-ContextMenu-Cleanup.ps1 -RemoveEntries -BrokenOnly

.EXAMPLE
    .\23-ContextMenu-Cleanup.ps1 -RemoveEntries -NameRegex '7-Zip|WinRAR|Dropbox'

.EXAMPLE
    .\23-ContextMenu-Cleanup.ps1 -RemoveEntries -BrokenOnly -WhatIf

.NOTES
    Risco: Alto.
    Context menu handlers podem carregar dentro do Explorer. Handler quebrado pode travar menu;
    remoção errada pode tirar comandos úteis do Windows ou de apps.
#>

[CmdletBinding(SupportsShouldProcess = $true, ConfirmImpact = 'High')]
param(
    [Parameter(Mandatory = $false)]
    [switch]$RemoveEntries,

    [Parameter(Mandatory = $false)]
    [switch]$BrokenOnly,

    [Parameter(Mandatory = $false)]
    [string]$NameRegex,

    [Parameter(Mandatory = $false)]
    [string]$PathRegex,

    [Parameter(Mandatory = $false)]
    [switch]$IncludeProtected,

    [Parameter(Mandatory = $false)]
    [switch]$DeleteInsteadOfDisable,

    [Parameter(Mandatory = $false)]
    [bool]$IncludeHKCU = $true,

    [Parameter(Mandatory = $false)]
    [bool]$IncludeHKLM = $true,

    [Parameter(Mandatory = $false)]
    [switch]$AutoApprove,

    [Parameter(Mandatory = $false)]
    [switch]$IUnderstandRisk,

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
$script:AuditCsv = $null
$script:AuditJson = $null
$script:ActionCsv = $null
$script:BackupDirectory = $null
$transcriptStarted = $false

$script:TargetRelativePaths = @(
    '*',
    'AllFilesystemObjects',
    'Directory',
    'Directory\Background',
    'Folder',
    'Drive',
    'DesktopBackground'
)

$script:ProtectedNamePatterns = @(
    '^(open|opennewwindow|opennewprocess|explore|find|print|printto|runas|runasuser|openas|openwith|properties)$',
    '^(New|Sharing|PreviousVersions|Offline Files|Library Location|Windows\.)',
    '^(PinToStartScreen|pintohome|pintostartscreen|Windows\.ModernShare)$'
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

function Convert-RegistryPathToDrivePath {
    param([Parameter(Mandatory = $true)][string]$Path)

    if ($Path -like 'HKLM:\*' -or $Path -like 'HKCU:\*') {
        return $Path
    }

    if ($Path -like 'Microsoft.PowerShell.Core\Registry::HKEY_LOCAL_MACHINE\*') {
        return 'HKLM:\' + $Path.Substring('Microsoft.PowerShell.Core\Registry::HKEY_LOCAL_MACHINE\'.Length)
    }

    if ($Path -like 'Microsoft.PowerShell.Core\Registry::HKEY_CURRENT_USER\*') {
        return 'HKCU:\' + $Path.Substring('Microsoft.PowerShell.Core\Registry::HKEY_CURRENT_USER\'.Length)
    }

    if ($Path -like 'Registry::HKEY_LOCAL_MACHINE\*') {
        return 'HKLM:\' + $Path.Substring('Registry::HKEY_LOCAL_MACHINE\'.Length)
    }

    if ($Path -like 'Registry::HKEY_CURRENT_USER\*') {
        return 'HKCU:\' + $Path.Substring('Registry::HKEY_CURRENT_USER\'.Length)
    }

    return $Path
}

function Convert-PSRegistryPathToRegExePath {
    param([Parameter(Mandatory = $true)][string]$Path)

    $drivePath = Convert-RegistryPathToDrivePath -Path $Path

    if ($drivePath -like 'HKLM:\*') {
        return 'HKLM\' + $drivePath.Substring(6)
    }

    if ($drivePath -like 'HKCU:\*') {
        return 'HKCU\' + $drivePath.Substring(6)
    }

    throw "Caminho de Registro não suportado: $Path"
}

function Get-DefaultRegistryValue {
    param([Parameter(Mandatory = $true)][string]$Path)

    try {
        $key = Get-Item -LiteralPath $Path -ErrorAction Stop
        return [string]$key.GetValue('')
    }
    catch {
        return ''
    }
}

function Get-ExecutableFromCommand {
    param([Parameter(Mandatory = $true)][string]$Command)

    if (-not $Command -or $Command.Trim().Length -eq 0) {
        return ''
    }

    $expanded = [Environment]::ExpandEnvironmentVariables($Command.Trim())

    if ($expanded.StartsWith('"')) {
        $end = $expanded.IndexOf('"', 1)
        if ($end -gt 1) {
            return $expanded.Substring(1, $end - 1)
        }
    }

    $parts = $expanded -split '\s+', 2
    if ($parts.Count -gt 0) {
        return $parts[0]
    }

    return ''
}

function Test-CommandTargetExists {
    param([Parameter(Mandatory = $true)][string]$Command)

    $exe = Get-ExecutableFromCommand -Command $Command
    if (-not $exe) {
        return [PSCustomObject]@{ Exists = $false; Target = ''; Reason = 'EmptyCommand' }
    }

    if ($exe -match '^(cmd|powershell|pwsh|explorer|rundll32|regsvr32|msiexec|wscript|cscript)(\.exe)?$') {
        return [PSCustomObject]@{ Exists = $true; Target = $exe; Reason = 'SystemCommand' }
    }

    if ([System.IO.Path]::IsPathRooted($exe)) {
        if (Test-Path -LiteralPath $exe) {
            return [PSCustomObject]@{ Exists = $true; Target = $exe; Reason = 'PathExists' }
        }

        return [PSCustomObject]@{ Exists = $false; Target = $exe; Reason = 'ExecutableMissing' }
    }

    $cmd = Get-Command $exe -ErrorAction SilentlyContinue
    if ($cmd) {
        return [PSCustomObject]@{ Exists = $true; Target = $exe; Reason = 'FoundInPath' }
    }

    return [PSCustomObject]@{ Exists = $false; Target = $exe; Reason = 'CommandNotFound' }
}

function Get-CLSIDServerInfo {
    param([Parameter(Mandatory = $true)][string]$CLSID)

    $guid = ''
    if ($CLSID -match '(\{[a-fA-F0-9-]{36}\})') {
        $guid = $matches[1]
    }
    elseif ($CLSID -match '^([a-fA-F0-9-]{36})$') {
        $guid = '{' + $matches[1] + '}'
    }

    if (-not $guid) {
        return [PSCustomObject]@{
            CLSID = $CLSID
            Exists = $false
            ServerPath = ''
            Reason = 'InvalidCLSID'
        }
    }

    $paths = @(
        "HKCU:\Software\Classes\CLSID\$guid\InprocServer32",
        "HKLM:\Software\Classes\CLSID\$guid\InprocServer32",
        "HKLM:\Software\Classes\Wow6432Node\CLSID\$guid\InprocServer32"
    )

    foreach ($path in $paths) {
        if (Test-Path -LiteralPath $path) {
            $server = Get-DefaultRegistryValue -Path $path
            $expanded = [Environment]::ExpandEnvironmentVariables($server)
            if ($expanded -and (Test-Path -LiteralPath $expanded)) {
                return [PSCustomObject]@{
                    CLSID = $guid
                    Exists = $true
                    ServerPath = $expanded
                    Reason = 'ServerExists'
                }
            }

            if ($expanded) {
                return [PSCustomObject]@{
                    CLSID = $guid
                    Exists = $false
                    ServerPath = $expanded
                    Reason = 'ServerMissing'
                }
            }

            return [PSCustomObject]@{
                CLSID = $guid
                Exists = $false
                ServerPath = ''
                Reason = 'EmptyInprocServer32'
            }
        }
    }

    return [PSCustomObject]@{
        CLSID = $guid
        Exists = $false
        ServerPath = ''
        Reason = 'CLSIDNotRegistered'
    }
}

function Test-ProtectedEntry {
    param(
        [Parameter(Mandatory = $true)][string]$Name,
        [Parameter(Mandatory = $false)][string]$Command = '',
        [Parameter(Mandatory = $false)][string]$ServerPath = ''
    )

    foreach ($pattern in $script:ProtectedNamePatterns) {
        if ($Name -match $pattern) {
            return $true
        }
    }

    $combined = "$Command $ServerPath"
    if ($combined -match '\\Windows\\System32\\|\\Windows\\SysWOW64\\|Microsoft\\Windows') {
        return $true
    }

    return $false
}

function New-ContextMenuRow {
    param(
        [Parameter(Mandatory = $true)][string]$Scope,
        [Parameter(Mandatory = $true)][string]$TargetClass,
        [Parameter(Mandatory = $true)][string]$HandlerType,
        [Parameter(Mandatory = $true)][string]$RegistryPath,
        [Parameter(Mandatory = $true)][string]$Name,
        [Parameter(Mandatory = $false)][string]$Command = '',
        [Parameter(Mandatory = $false)][string]$CLSID = '',
        [Parameter(Mandatory = $false)][string]$ServerPath = '',
        [Parameter(Mandatory = $false)][bool]$IsBroken = $false,
        [Parameter(Mandatory = $false)][string]$BrokenReason = ''
    )

    $protected = Test-ProtectedEntry -Name $Name -Command $Command -ServerPath $ServerPath
    $candidate = $true

    if ($BrokenOnly -and -not $IsBroken) { $candidate = $false }
    if ($NameRegex -and $Name -notmatch $NameRegex) { $candidate = $false }
    if ($PathRegex -and $RegistryPath -notmatch $PathRegex) { $candidate = $false }
    if ($protected -and -not $IncludeProtected) { $candidate = $false }

    [PSCustomObject]@{
        Timestamp = Get-Date -Format 'yyyy-MM-dd HH:mm:ss'
        Candidate = $candidate
        Protected = $protected
        IsBroken = $IsBroken
        BrokenReason = $BrokenReason
        Scope = $Scope
        TargetClass = $TargetClass
        HandlerType = $HandlerType
        Name = $Name
        RegistryPath = $RegistryPath
        Command = $Command
        CLSID = $CLSID
        ServerPath = $ServerPath
    }
}

function Get-ContextMenuEntries {
    $entries = New-Object System.Collections.Generic.List[object]
    $roots = New-Object System.Collections.Generic.List[object]

    if ($IncludeHKCU) {
        $roots.Add([PSCustomObject]@{ Scope = 'HKCU'; Base = 'HKCU:\Software\Classes' })
    }

    if ($IncludeHKLM) {
        $roots.Add([PSCustomObject]@{ Scope = 'HKLM'; Base = 'HKLM:\Software\Classes' })
    }

    foreach ($root in $roots) {
        foreach ($rel in $script:TargetRelativePaths) {
            $shellPath = Join-Path $root.Base "$rel\shell"
            if (Test-Path -LiteralPath $shellPath) {
                $verbs = @(Get-ChildItem -LiteralPath $shellPath -ErrorAction SilentlyContinue)
                foreach ($verb in $verbs) {
                    if ($verb.PSChildName -like 'DisabledByWindowsOptimizer_*') {
                        continue
                    }

                    $verbPath = Convert-RegistryPathToDrivePath -Path $verb.PSPath
                    $commandPath = Join-Path $verbPath 'command'
                    $command = ''
                    $isBroken = $false
                    $reason = ''

                    if (Test-Path -LiteralPath $commandPath) {
                        $command = Get-DefaultRegistryValue -Path $commandPath
                        $target = Test-CommandTargetExists -Command $command
                        if (-not $target.Exists) {
                            $isBroken = $true
                            $reason = $target.Reason
                        }
                    }
                    else {
                        $reason = 'NoCommandSubkey'
                    }

                    $entries.Add((New-ContextMenuRow -Scope $root.Scope -TargetClass $rel -HandlerType 'StaticVerb' -RegistryPath $verbPath -Name $verb.PSChildName -Command $command -IsBroken $isBroken -BrokenReason $reason))
                }
            }

            $handlerPath = Join-Path $root.Base "$rel\shellex\ContextMenuHandlers"
            if (Test-Path -LiteralPath $handlerPath) {
                $handlers = @(Get-ChildItem -LiteralPath $handlerPath -ErrorAction SilentlyContinue)
                foreach ($handler in $handlers) {
                    if ($handler.PSChildName -like 'DisabledByWindowsOptimizer_*') {
                        continue
                    }

                    $handlerPathDrive = Convert-RegistryPathToDrivePath -Path $handler.PSPath
                    $clsidValue = Get-DefaultRegistryValue -Path $handlerPathDrive
                    if (-not $clsidValue -and $handler.PSChildName -match '^\{[a-fA-F0-9-]{36}\}$') {
                        $clsidValue = $handler.PSChildName
                    }

                    $server = Get-CLSIDServerInfo -CLSID $clsidValue
                    $isBroken = -not $server.Exists
                    $entries.Add((New-ContextMenuRow -Scope $root.Scope -TargetClass $rel -HandlerType 'ShellExHandler' -RegistryPath $handlerPathDrive -Name $handler.PSChildName -CLSID $server.CLSID -ServerPath $server.ServerPath -IsBroken $isBroken -BrokenReason $server.Reason))
                }
            }
        }
    }

    return @($entries | Sort-Object Candidate, IsBroken, Scope, TargetClass, HandlerType, Name -Descending)
}

function Export-RegistryKeyBackup {
    param([Parameter(Mandatory = $true)][string]$RegistryPath)

    $regExe = Join-Path $env:SystemRoot 'System32\reg.exe'
    if (-not (Test-Path -LiteralPath $regExe)) {
        throw "reg.exe não encontrado."
    }

    $safeName = ($RegistryPath -replace '[\\/:*?"<>|{} ]', '_')
    if ($safeName.Length -gt 120) {
        $safeName = $safeName.Substring($safeName.Length - 120)
    }

    $backupPath = Join-Path $script:BackupDirectory ("{0}_{1}.reg" -f (Get-Date -Format 'yyyyMMdd-HHmmss'), $safeName)
    $regPath = Convert-PSRegistryPathToRegExePath -Path $RegistryPath

    $output = & $regExe export $regPath $backupPath /y 2>&1
    $exitCode = $LASTEXITCODE

    if ($exitCode -eq 0) {
        Write-Log "Backup REG: $backupPath" 'OK'
        return $backupPath
    }

    throw "Falha ao exportar $regPath: $($output -join ' ')"
}

function Add-ActionRow {
    param(
        [Parameter(Mandatory = $true)][object]$Entry,
        [Parameter(Mandatory = $true)][string]$Action,
        [Parameter(Mandatory = $false)][string]$Message = '',
        [Parameter(Mandatory = $false)][string]$BackupPath = ''
    )

    [PSCustomObject]@{
        Timestamp = Get-Date -Format 'yyyy-MM-dd HH:mm:ss'
        Action = $Action
        Name = $Entry.Name
        HandlerType = $Entry.HandlerType
        RegistryPath = $Entry.RegistryPath
        BackupPath = $BackupPath
        Message = $Message
    } | Export-Csv -LiteralPath $script:ActionCsv -NoTypeInformation -Encoding UTF8 -Append
}

function Confirm-Entry {
    param([Parameter(Mandatory = $true)][object]$Entry)

    if ($AutoApprove) {
        return $true
    }

    Write-Host ""
    Write-Host ("Entrada: {0}" -f $Entry.Name) -ForegroundColor Yellow
    Write-Host ("Tipo: {0} | Classe: {1} | Escopo: {2}" -f $Entry.HandlerType, $Entry.TargetClass, $Entry.Scope)
    Write-Host ("Caminho: {0}" -f $Entry.RegistryPath)
    Write-Host ("Quebrado: {0} | Motivo: {1}" -f $Entry.IsBroken, $Entry.BrokenReason)
    if ($Entry.Command) { Write-Host ("Comando: {0}" -f $Entry.Command) }
    if ($Entry.CLSID) { Write-Host ("CLSID: {0}" -f $Entry.CLSID) }
    if ($Entry.ServerPath) { Write-Host ("Servidor: {0}" -f $Entry.ServerPath) }
    Write-Host "Digite S para aplicar ação nesta entrada, ou qualquer outra coisa para pular." -ForegroundColor Cyan
    $answer = Read-Host "Aplicar ação em $($Entry.Name)?"
    return ($answer -eq 'S' -or $answer -eq 's')
}

function Disable-Or-DeleteEntry {
    param([Parameter(Mandatory = $true)][object]$Entry)

    if ($ReportOnly) {
        Write-Log "[ReportOnly] Aplicaria ação em: $($Entry.RegistryPath)"
        Add-ActionRow -Entry $Entry -Action 'WouldChange' -Message 'ReportOnly'
        return
    }

    if (-not (Test-Path -LiteralPath $Entry.RegistryPath)) {
        Add-ActionRow -Entry $Entry -Action 'NotFound' -Message 'Registry path not found'
        return
    }

    if ($PSCmdlet.ShouldProcess($Entry.RegistryPath, $(if ($DeleteInsteadOfDisable) { 'Delete context menu entry' } else { 'Disable context menu entry by renaming key' }))) {
        try {
            $backup = Export-RegistryKeyBackup -RegistryPath $Entry.RegistryPath

            if ($DeleteInsteadOfDisable) {
                Remove-Item -LiteralPath $Entry.RegistryPath -Recurse -Force -ErrorAction Stop
                Write-Log "Entrada removida: $($Entry.RegistryPath)" 'OK'
                Add-ActionRow -Entry $Entry -Action 'Deleted' -BackupPath $backup
            }
            else {
                $leaf = Split-Path -Path $Entry.RegistryPath -Leaf
                $safeLeaf = ($leaf -replace '[\\/:*?"<>|{} ]', '_')
                $newName = "DisabledByWindowsOptimizer_{0}_{1}" -f (Get-Date -Format 'yyyyMMddHHmmss'), $safeLeaf
                Rename-Item -LiteralPath $Entry.RegistryPath -NewName $newName -ErrorAction Stop
                Write-Log "Entrada desativada por rename: $($Entry.RegistryPath) -> $newName" 'OK'
                Add-ActionRow -Entry $Entry -Action 'DisabledByRename' -BackupPath $backup -Message $newName
            }
        }
        catch {
            Write-Log "Falha ao alterar $($Entry.RegistryPath): $($_.Exception.Message)" 'ERROR'
            Add-ActionRow -Entry $Entry -Action 'Failed' -Message $_.Exception.Message
        }
    }
    else {
        Add-ActionRow -Entry $Entry -Action 'SkippedByWhatIfOrConfirm'
    }
}

try {
    if ([Environment]::OSVersion.Platform -ne [PlatformID]::Win32NT) {
        throw "Este script deve ser executado no Windows."
    }

    if ($AutoApprove -and -not $IUnderstandRisk) {
        throw "Para usar -AutoApprove, informe também -IUnderstandRisk."
    }

    if ($IncludeHKLM -and $RemoveEntries -and -not (Test-IsAdministrator)) {
        throw "Para alterar HKLM, execute como Administrador ou use -IncludeHKLM:`$false."
    }

    try {
        New-SafeDirectory -Path $LogRoot
    }
    catch {
        $LogRoot = Join-Path $env:LOCALAPPDATA 'WindowsOptimizer\Logs'
        New-SafeDirectory -Path $LogRoot
    }

    $timestamp = Get-Date -Format 'yyyyMMdd-HHmmss'
    $script:ReportDirectory = Join-Path $LogRoot "23-ContextMenu-Cleanup-$timestamp"
    New-SafeDirectory -Path $script:ReportDirectory

    $script:BackupDirectory = Join-Path $script:ReportDirectory 'registry-backups'
    New-SafeDirectory -Path $script:BackupDirectory

    $script:LogFile = Join-Path $script:ReportDirectory '23-ContextMenu-Cleanup.log'
    $script:TranscriptPath = Join-Path $script:ReportDirectory '23-ContextMenu-Cleanup-Transcript.txt'
    $script:AuditCsv = Join-Path $script:ReportDirectory 'context-menu-audit.csv'
    $script:AuditJson = Join-Path $script:ReportDirectory 'context-menu-audit.json'
    $script:ActionCsv = Join-Path $script:ReportDirectory 'context-menu-actions.csv'

    New-Item -Path $script:LogFile -ItemType File -Force | Out-Null
    'Timestamp,Action,Name,HandlerType,RegistryPath,BackupPath,Message' | Set-Content -LiteralPath $script:ActionCsv -Encoding UTF8

    try {
        Start-Transcript -Path $script:TranscriptPath -Force | Out-Null
        $transcriptStarted = $true
    }
    catch {}

    Write-Log "=== 23-ContextMenu-Cleanup iniciado ==="
    Write-Log "RemoveEntries: $RemoveEntries | BrokenOnly: $BrokenOnly | IncludeProtected: $IncludeProtected"
    Write-Log "DeleteInsteadOfDisable: $DeleteInsteadOfDisable | ReportOnly: $ReportOnly | WhatIfPreference: $WhatIfPreference"
    Write-Log "NameRegex: $NameRegex | PathRegex: $PathRegex"
    Write-Log "IncludeHKCU: $IncludeHKCU | IncludeHKLM: $IncludeHKLM"
    Write-Log "Pasta de relatórios: $script:ReportDirectory"

    $entries = @(Get-ContextMenuEntries)
    $entries | Export-Csv -LiteralPath $script:AuditCsv -NoTypeInformation -Encoding UTF8
    $entries | ConvertTo-Json -Depth 5 | Set-Content -LiteralPath $script:AuditJson -Encoding UTF8

    $candidates = @($entries | Where-Object { $_.Candidate })
    $broken = @($entries | Where-Object { $_.IsBroken })

    Write-Log "Entradas auditadas: $($entries.Count)"
    Write-Log "Entradas quebradas: $($broken.Count)"
    Write-Log "Candidatas pelos filtros: $($candidates.Count)"
    Write-Log "CSV: $script:AuditCsv"
    Write-Log "JSON: $script:AuditJson"

    if (-not $RemoveEntries) {
        Write-Log "Modo auditoria: nada foi alterado. Use -RemoveEntries depois de revisar o CSV." 'WARN'
        exit 0
    }

    if ($candidates.Count -eq 0) {
        Write-Log "Nenhuma entrada candidata para alteração." 'OK'
        exit 0
    }

    foreach ($entry in $candidates) {
        if (Confirm-Entry -Entry $entry) {
            Disable-Or-DeleteEntry -Entry $entry
        }
        else {
            Add-ActionRow -Entry $entry -Action 'SkippedByUser' -Message 'Manual prompt declined'
        }
    }

    Write-Log "Ações: $script:ActionCsv"
    Write-Log "Backups .reg: $script:BackupDirectory"
    Write-Log "Concluído. Reinicie o Explorer para refletir mudanças no menu de contexto." 'WARN'
    exit 0
}
catch {
    if (-not $script:LogFile) {
        try {
            $fallbackRoot = Join-Path $env:LOCALAPPDATA 'WindowsOptimizer\Logs'
            New-SafeDirectory -Path $fallbackRoot
            $fallbackDir = Join-Path $fallbackRoot ("23-ContextMenu-Cleanup-ERROR-{0}" -f (Get-Date -Format 'yyyyMMdd-HHmmss'))
            New-SafeDirectory -Path $fallbackDir
            $script:LogFile = Join-Path $fallbackDir '23-ContextMenu-Cleanup-ERROR.log'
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
