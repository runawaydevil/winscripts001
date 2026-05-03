<#
.SYNOPSIS
    02-Temp-Cleanup.ps1

.DESCRIPTION
    Limpeza conservadora de arquivos temporários, caches seguros, logs antigos e,
    opcionalmente, Lixeira.

    O script foi desenhado para baixo risco:
      - Não limpa Downloads, Documentos, Área de Trabalho ou pasta de usuário inteira.
      - Não remove cookies, senhas, sessões, Local Storage ou perfis de navegador.
      - Não limpa cache do Windows Update.
      - Não apaga CBS.log nem DISM.log ativos.
      - Pula arquivos em uso/bloqueados e registra falhas.
      - Suporta -WhatIf e -ReportOnly.

.PARAMETER TempDaysOld
    Remove arquivos temporários mais antigos que este número de dias.
    Padrão: 1. Use 0 apenas se quiser tentar limpar tudo, inclusive arquivos criados hoje.

.PARAMETER CacheDaysOld
    Remove arquivos de cache de navegador mais antigos que este número de dias.
    Padrão: 7.

.PARAMETER LogDaysOld
    Remove logs, relatórios WER e crash dumps mais antigos que este número de dias.
    Padrão: 30.

.PARAMETER IncludeWindowsTemp
    Inclui C:\Windows\Temp na limpeza.
    Recomendado executar como Administrador para melhor resultado.

.PARAMETER IncludeBrowserCache
    Inclui caches seguros de navegadores Chromium/Firefox.
    Não remove cookies, senhas, sessões nem Local Storage.

.PARAMETER IncludeOldWindowsLogs
    Remove apenas logs arquivados/rotacionados antigos em C:\Windows\Logs.
    Não remove CBS.log nem DISM\dism.log ativos.
    Recomendado executar como Administrador.

.PARAMETER EmptyRecycleBin
    Esvazia a Lixeira usando Clear-RecycleBin -Force.
    Não é ativado por padrão porque a remoção é permanente.

.PARAMETER ReportOnly
    Apenas calcula e registra o que seria limpo. Não remove nada.

.PARAMETER LogRoot
    Pasta onde os logs serão gravados.
    Padrão: C:\ProgramData\WindowsOptimizer\Logs

.EXAMPLE
    .\02-Temp-Cleanup.ps1

.EXAMPLE
    .\02-Temp-Cleanup.ps1 -IncludeBrowserCache -EmptyRecycleBin

.EXAMPLE
    .\02-Temp-Cleanup.ps1 -IncludeWindowsTemp -IncludeOldWindowsLogs -EmptyRecycleBin

.EXAMPLE
    .\02-Temp-Cleanup.ps1 -ReportOnly

.EXAMPLE
    .\02-Temp-Cleanup.ps1 -WhatIf

.NOTES
    Risco: Baixo
    Ainda assim, limpeza de arquivos é destrutiva. Use -ReportOnly antes em máquinas críticas.
#>

[CmdletBinding(SupportsShouldProcess = $true, ConfirmImpact = 'Low')]
param(
    [Parameter(Mandatory = $false)]
    [ValidateRange(0, 3650)]
    [int]$TempDaysOld = 1,

    [Parameter(Mandatory = $false)]
    [ValidateRange(0, 3650)]
    [int]$CacheDaysOld = 7,

    [Parameter(Mandatory = $false)]
    [ValidateRange(0, 3650)]
    [int]$LogDaysOld = 30,

    [Parameter(Mandatory = $false)]
    [switch]$IncludeWindowsTemp,

    [Parameter(Mandatory = $false)]
    [switch]$IncludeBrowserCache,

    [Parameter(Mandatory = $false)]
    [switch]$IncludeOldWindowsLogs,

    [Parameter(Mandatory = $false)]
    [switch]$EmptyRecycleBin,

    [Parameter(Mandatory = $false)]
    [switch]$ReportOnly,

    [Parameter(Mandatory = $false)]
    [ValidateNotNullOrEmpty()]
    [string]$LogRoot = "$env:ProgramData\WindowsOptimizer\Logs"
)

Set-StrictMode -Version 2.0
$ErrorActionPreference = 'Stop'

$script:LogFile = $null
$script:SummaryCsv = $null
$script:TranscriptPath = $null
$transcriptStarted = $false
$script:Stats = [ordered]@{
    FilesScanned     = 0
    FilesDeleted     = 0
    DirectoriesScanned = 0
    DirectoriesDeleted = 0
    BytesCandidate   = [int64]0
    BytesFreed       = [int64]0
    Failures         = 0
    Skipped          = 0
}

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

function Format-ByteSize {
    param(
        [Parameter(Mandatory = $true)]
        [int64]$Bytes
    )

    if ($Bytes -ge 1TB) { return '{0:N2} TB' -f ($Bytes / 1TB) }
    if ($Bytes -ge 1GB) { return '{0:N2} GB' -f ($Bytes / 1GB) }
    if ($Bytes -ge 1MB) { return '{0:N2} MB' -f ($Bytes / 1MB) }
    if ($Bytes -ge 1KB) { return '{0:N2} KB' -f ($Bytes / 1KB) }
    return "$Bytes B"
}

function Add-CsvRow {
    param(
        [Parameter(Mandatory = $true)]
        [string]$Category,

        [Parameter(Mandatory = $true)]
        [string]$Path,

        [Parameter(Mandatory = $true)]
        [string]$ItemType,

        [Parameter(Mandatory = $true)]
        [string]$Action,

        [Parameter(Mandatory = $false)]
        [int64]$Bytes = 0,

        [Parameter(Mandatory = $false)]
        [string]$Message = ''
    )

    $row = [PSCustomObject]@{
        Timestamp = Get-Date -Format 'yyyy-MM-dd HH:mm:ss'
        Category  = $Category
        Path      = $Path
        ItemType  = $ItemType
        Action    = $Action
        Bytes     = $Bytes
        Message   = $Message
    }

    $row | Export-Csv -LiteralPath $script:SummaryCsv -NoTypeInformation -Encoding UTF8 -Append
}

function Test-IsReparsePoint {
    param(
        [Parameter(Mandatory = $true)]
        [System.IO.FileSystemInfo]$Item
    )

    return (($Item.Attributes -band [System.IO.FileAttributes]::ReparsePoint) -ne 0)
}

function Get-SafeChildItems {
    param(
        [Parameter(Mandatory = $true)]
        [string]$Path
    )

    try {
        if (-not (Test-Path -LiteralPath $Path)) {
            Write-Log "Caminho não existe, pulando: $Path" 'WARN'
            return @()
        }

        return @(Get-ChildItem -LiteralPath $Path -Force -Recurse -ErrorAction SilentlyContinue |
            Where-Object { -not (Test-IsReparsePoint -Item $_) })
    }
    catch {
        Write-Log "Falha ao enumerar '$Path': $($_.Exception.Message)" 'ERROR'
        $script:Stats.Failures++
        return @()
    }
}

function Remove-CandidateItem {
    param(
        [Parameter(Mandatory = $true)]
        [System.IO.FileSystemInfo]$Item,

        [Parameter(Mandatory = $true)]
        [string]$Category
    )

    $itemType = if ($Item.PSIsContainer) { 'Directory' } else { 'File' }
    $bytes = 0

    if (-not $Item.PSIsContainer) {
        try {
            $bytes = [int64]$Item.Length
        }
        catch {
            $bytes = 0
        }
    }

    if ($Item.PSIsContainer) {
        $script:Stats.DirectoriesScanned++
    }
    else {
        $script:Stats.FilesScanned++
        $script:Stats.BytesCandidate += $bytes
    }

    if ($ReportOnly) {
        Add-CsvRow -Category $Category -Path $Item.FullName -ItemType $itemType -Action 'WouldDelete' -Bytes $bytes
        return
    }

    if ($PSCmdlet.ShouldProcess($Item.FullName, "Remove $itemType")) {
        try {
            Remove-Item -LiteralPath $Item.FullName -Force -Recurse:$Item.PSIsContainer -ErrorAction Stop

            if ($Item.PSIsContainer) {
                $script:Stats.DirectoriesDeleted++
            }
            else {
                $script:Stats.FilesDeleted++
                $script:Stats.BytesFreed += $bytes
            }

            Add-CsvRow -Category $Category -Path $Item.FullName -ItemType $itemType -Action 'Deleted' -Bytes $bytes
        }
        catch {
            $script:Stats.Failures++
            Add-CsvRow -Category $Category -Path $Item.FullName -ItemType $itemType -Action 'Failed' -Bytes $bytes -Message $_.Exception.Message
        }
    }
    else {
        $script:Stats.Skipped++
        Add-CsvRow -Category $Category -Path $Item.FullName -ItemType $itemType -Action 'SkippedByWhatIfOrConfirm' -Bytes $bytes
    }
}

function Invoke-CleanupPath {
    param(
        [Parameter(Mandatory = $true)]
        [string]$Category,

        [Parameter(Mandatory = $true)]
        [string]$Path,

        [Parameter(Mandatory = $true)]
        [datetime]$OlderThan,

        [Parameter(Mandatory = $false)]
        [string[]]$FileNameInclude = @('*'),

        [Parameter(Mandatory = $false)]
        [switch]$FilesOnly
    )

    Write-Log "Limpando categoria '$Category': $Path | Mais antigos que: $($OlderThan.ToString('yyyy-MM-dd HH:mm:ss'))"

    $items = Get-SafeChildItems -Path $Path
    if ($items.Count -eq 0) {
        return
    }

    $files = $items |
        Where-Object {
            -not $_.PSIsContainer -and
            $_.LastWriteTime -lt $OlderThan
        }

    if ($FileNameInclude.Count -gt 0 -and -not ($FileNameInclude.Count -eq 1 -and $FileNameInclude[0] -eq '*')) {
        $patterns = $FileNameInclude
        $files = $files | Where-Object {
            $name = $_.Name
            $matched = $false
            foreach ($pattern in $patterns) {
                if ($name -like $pattern) {
                    $matched = $true
                    break
                }
            }
            $matched
        }
    }

    foreach ($file in @($files)) {
        Remove-CandidateItem -Item $file -Category $Category
    }

    if (-not $FilesOnly) {
        # Depois de remover arquivos, tenta apagar diretórios vazios antigos.
        $dirs = $items |
            Where-Object {
                $_.PSIsContainer -and
                $_.LastWriteTime -lt $OlderThan
            } |
            Sort-Object FullName -Descending

        foreach ($dir in @($dirs)) {
            try {
                $hasChildren = @(Get-ChildItem -LiteralPath $dir.FullName -Force -ErrorAction SilentlyContinue).Count -gt 0
                if (-not $hasChildren) {
                    Remove-CandidateItem -Item $dir -Category $Category
                }
            }
            catch {
                $script:Stats.Failures++
                Add-CsvRow -Category $Category -Path $dir.FullName -ItemType 'Directory' -Action 'Failed' -Message $_.Exception.Message
            }
        }
    }
}

function Get-BrowserCacheTargets {
    $targets = New-Object System.Collections.Generic.List[object]
    $local = $env:LOCALAPPDATA
    $roaming = $env:APPDATA

    $chromiumRoots = @(
        @{ Name = 'Edge';   Path = Join-Path $local 'Microsoft\Edge\User Data' },
        @{ Name = 'Chrome'; Path = Join-Path $local 'Google\Chrome\User Data' },
        @{ Name = 'Brave';  Path = Join-Path $local 'BraveSoftware\Brave-Browser\User Data' },
        @{ Name = 'Opera';  Path = Join-Path $roaming 'Opera Software\Opera Stable' }
    )

    foreach ($root in $chromiumRoots) {
        if (Test-Path -LiteralPath $root.Path) {
            $profileRoots = @(Get-ChildItem -LiteralPath $root.Path -Directory -Force -ErrorAction SilentlyContinue |
                Where-Object {
                    $_.Name -eq 'Default' -or
                    $_.Name -like 'Profile *' -or
                    $_.Name -eq 'Guest Profile'
                })

            # Opera geralmente não usa subperfil Default/Profile.
            if ($root.Name -eq 'Opera') {
                $profileRoots += Get-Item -LiteralPath $root.Path -ErrorAction SilentlyContinue
            }

            foreach ($profile in $profileRoots) {
                $relativeCachePaths = @(
                    'Cache',
                    'Code Cache',
                    'GPUCache',
                    'DawnCache',
                    'ShaderCache',
                    'GrShaderCache',
                    'Service Worker\CacheStorage'
                )

                foreach ($relative in $relativeCachePaths) {
                    $cachePath = Join-Path $profile.FullName $relative
                    if (Test-Path -LiteralPath $cachePath) {
                        $targets.Add([PSCustomObject]@{
                            Category = "BrowserCache-$($root.Name)"
                            Path = $cachePath
                        })
                    }
                }
            }
        }
    }

    $firefoxProfiles = Join-Path $roaming 'Mozilla\Firefox\Profiles'
    if (Test-Path -LiteralPath $firefoxProfiles) {
        $profiles = @(Get-ChildItem -LiteralPath $firefoxProfiles -Directory -Force -ErrorAction SilentlyContinue)
        foreach ($profile in $profiles) {
            $firefoxCachePaths = @(
                Join-Path $profile.FullName 'cache2',
                Join-Path $profile.FullName 'startupCache'
            )

            foreach ($cachePath in $firefoxCachePaths) {
                if (Test-Path -LiteralPath $cachePath) {
                    $targets.Add([PSCustomObject]@{
                        Category = 'BrowserCache-Firefox'
                        Path = $cachePath
                    })
                }
            }
        }
    }

    return $targets
}

function Invoke-RecycleBinCleanup {
    Write-Log "Lixeira: limpeza solicitada via -EmptyRecycleBin."

    if ($ReportOnly) {
        Write-Log "ReportOnly ativo: a Lixeira não será esvaziada." 'WARN'
        Add-CsvRow -Category 'RecycleBin' -Path 'All recycle bins' -ItemType 'SpecialFolder' -Action 'WouldEmpty'
        return
    }

    $command = Get-Command Clear-RecycleBin -ErrorAction SilentlyContinue
    if ($null -eq $command) {
        Write-Log "Clear-RecycleBin não está disponível nesta versão/sessão do PowerShell." 'ERROR'
        $script:Stats.Failures++
        Add-CsvRow -Category 'RecycleBin' -Path 'All recycle bins' -ItemType 'SpecialFolder' -Action 'Failed' -Message 'Clear-RecycleBin unavailable'
        return
    }

    if ($PSCmdlet.ShouldProcess('Recycle Bin', 'Clear-RecycleBin -Force')) {
        try {
            Clear-RecycleBin -Force -ErrorAction Stop
            Write-Log "Lixeira esvaziada com sucesso." 'OK'
            Add-CsvRow -Category 'RecycleBin' -Path 'All recycle bins' -ItemType 'SpecialFolder' -Action 'Emptied'
        }
        catch {
            Write-Log "Falha ao esvaziar a Lixeira: $($_.Exception.Message)" 'ERROR'
            $script:Stats.Failures++
            Add-CsvRow -Category 'RecycleBin' -Path 'All recycle bins' -ItemType 'SpecialFolder' -Action 'Failed' -Message $_.Exception.Message
        }
    }
}

function Invoke-CleanMgrSuggestion {
    $cleanMgrPath = Join-Path $env:SystemRoot 'System32\cleanmgr.exe'
    if (Test-Path -LiteralPath $cleanMgrPath) {
        Write-Log "cleanmgr.exe encontrado. Este script não chama cleanmgr automaticamente para evitar seleção invisível de categorias."
        Write-Log "Para limpeza nativa adicional, use cleanmgr manualmente ou crie uma rotina separada com sageset/sagerun."
    }
}

try {
    New-SafeDirectory -Path $LogRoot

    $timestamp = Get-Date -Format 'yyyyMMdd-HHmmss'
    $script:LogFile = Join-Path $LogRoot "02-Temp-Cleanup-$timestamp.log"
    $script:SummaryCsv = Join-Path $LogRoot "02-Temp-Cleanup-Summary-$timestamp.csv"
    $script:TranscriptPath = Join-Path $LogRoot "02-Temp-Cleanup-Transcript-$timestamp.txt"

    New-Item -Path $script:LogFile -ItemType File -Force | Out-Null
    'Timestamp,Category,Path,ItemType,Action,Bytes,Message' | Set-Content -LiteralPath $script:SummaryCsv -Encoding UTF8

    try {
        Start-Transcript -Path $script:TranscriptPath -Force | Out-Null
        $transcriptStarted = $true
    }
    catch {
        # O log próprio continua funcionando mesmo se o transcript falhar.
    }

    Write-Log "=== 02-Temp-Cleanup iniciado ==="
    Write-Log "Computador: $env:COMPUTERNAME"
    Write-Log "Usuário: $env:USERDOMAIN\$env:USERNAME"
    Write-Log "PowerShell: $($PSVersionTable.PSVersion)"
    Write-Log "Administrador: $(Test-IsAdministrator)"
    Write-Log "TempDaysOld: $TempDaysOld | CacheDaysOld: $CacheDaysOld | LogDaysOld: $LogDaysOld"
    Write-Log "IncludeWindowsTemp: $IncludeWindowsTemp | IncludeBrowserCache: $IncludeBrowserCache | IncludeOldWindowsLogs: $IncludeOldWindowsLogs | EmptyRecycleBin: $EmptyRecycleBin"
    Write-Log "ReportOnly: $ReportOnly | WhatIfPreference: $WhatIfPreference"
    Write-Log "Log principal: $script:LogFile"
    Write-Log "Resumo CSV: $script:SummaryCsv"
    if ($transcriptStarted) {
        Write-Log "Transcript: $script:TranscriptPath"
    }

    if ($TempDaysOld -eq 0) {
        Write-Log "TempDaysOld=0: o script tentará remover arquivos temporários criados hoje. Isso aumenta falhas por arquivos em uso." 'WARN'
    }

    $isAdmin = Test-IsAdministrator
    if (($IncludeWindowsTemp -or $IncludeOldWindowsLogs) -and -not $isAdmin) {
        Write-Log "Você pediu limpeza em áreas do Windows, mas o PowerShell não está como Administrador. Alguns itens serão ignorados por permissão." 'WARN'
    }

    $tempCutoff = (Get-Date).AddDays(-$TempDaysOld)
    $cacheCutoff = (Get-Date).AddDays(-$CacheDaysOld)
    $logCutoff = (Get-Date).AddDays(-$LogDaysOld)

    $tempTargets = New-Object System.Collections.Generic.List[object]

    $candidateTempPaths = @(
        $env:TEMP,
        $env:TMP,
        (Join-Path $env:LOCALAPPDATA 'Temp')
    ) | Where-Object { $_ -and $_.Trim().Length -gt 0 } | Select-Object -Unique

    foreach ($path in $candidateTempPaths) {
        $tempTargets.Add([PSCustomObject]@{
            Category = 'UserTemp'
            Path = $path
        })
    }

    if ($IncludeWindowsTemp) {
        $tempTargets.Add([PSCustomObject]@{
            Category = 'WindowsTemp'
            Path = Join-Path $env:SystemRoot 'Temp'
        })
    }

    foreach ($target in $tempTargets) {
        Invoke-CleanupPath -Category $target.Category -Path $target.Path -OlderThan $tempCutoff
    }

    # Logs antigos e relatórios locais do usuário.
    $logTargets = New-Object System.Collections.Generic.List[object]
    $logTargets.Add([PSCustomObject]@{
        Category = 'TempLogs'
        Path = $env:TEMP
        Patterns = @('*.log', '*.old', '*.tmp')
    })

    $werLocal = Join-Path $env:LOCALAPPDATA 'Microsoft\Windows\WER'
    foreach ($werSub in @('ReportArchive', 'ReportQueue', 'Temp')) {
        $werPath = Join-Path $werLocal $werSub
        $logTargets.Add([PSCustomObject]@{
            Category = 'WindowsErrorReporting-User'
            Path = $werPath
            Patterns = @('*')
        })
    }

    $crashDumps = Join-Path $env:LOCALAPPDATA 'CrashDumps'
    $logTargets.Add([PSCustomObject]@{
        Category = 'CrashDumps-User'
        Path = $crashDumps
        Patterns = @('*.dmp', '*.mdmp', '*.hdmp')
    })

    foreach ($target in $logTargets) {
        Invoke-CleanupPath -Category $target.Category -Path $target.Path -OlderThan $logCutoff -FileNameInclude $target.Patterns
    }

    if ($IncludeOldWindowsLogs) {
        $windowsLogTargets = @(
            [PSCustomObject]@{
                Category = 'WindowsLogs-CBS-Rotated'
                Path = Join-Path $env:SystemRoot 'Logs\CBS'
                Patterns = @('CbsPersist_*.log', 'CbsPersist_*.cab')
            },
            [PSCustomObject]@{
                Category = 'WindowsLogs-DISM-Old'
                Path = Join-Path $env:SystemRoot 'Logs\DISM'
                Patterns = @('*.bak', '*.etl', '*.cab', 'dism-*.log')
            },
            [PSCustomObject]@{
                Category = 'WindowsErrorReporting-ProgramData'
                Path = Join-Path $env:ProgramData 'Microsoft\Windows\WER'
                Patterns = @('*')
            }
        )

        foreach ($target in $windowsLogTargets) {
            Invoke-CleanupPath -Category $target.Category -Path $target.Path -OlderThan $logCutoff -FileNameInclude $target.Patterns
        }
    }

    if ($IncludeBrowserCache) {
        $browserTargets = Get-BrowserCacheTargets
        foreach ($target in $browserTargets) {
            Invoke-CleanupPath -Category $target.Category -Path $target.Path -OlderThan $cacheCutoff
        }
    }
    else {
        Write-Log "Cache de navegador não incluído. Use -IncludeBrowserCache para limpar caches seguros de Edge/Chrome/Brave/Opera/Firefox."
    }

    if ($EmptyRecycleBin) {
        Invoke-RecycleBinCleanup
    }
    else {
        Write-Log "Lixeira não foi esvaziada. Use -EmptyRecycleBin para incluir essa etapa."
    }

    Invoke-CleanMgrSuggestion

    Write-Log "=== Resumo ==="
    Write-Log "Arquivos analisados: $($script:Stats.FilesScanned)"
    Write-Log "Diretórios analisados: $($script:Stats.DirectoriesScanned)"
    Write-Log "Candidatos a liberar: $(Format-ByteSize -Bytes $script:Stats.BytesCandidate)"
    Write-Log "Arquivos removidos: $($script:Stats.FilesDeleted)"
    Write-Log "Diretórios removidos: $($script:Stats.DirectoriesDeleted)"
    Write-Log "Espaço liberado estimado: $(Format-ByteSize -Bytes $script:Stats.BytesFreed)"
    Write-Log "Falhas: $($script:Stats.Failures)"
    Write-Log "Ignorados por WhatIf/Confirm: $($script:Stats.Skipped)"
    Write-Log "CSV detalhado: $script:SummaryCsv"

    if ($ReportOnly -or $WhatIfPreference) {
        Write-Log "Execução em modo simulação/relatório. Nenhum item deveria ter sido removido." 'WARN'
    }

    if ($script:Stats.Failures -gt 0) {
        Write-Log "Concluído com algumas falhas. Isso é comum quando arquivos temporários estão em uso." 'WARN'
        exit 2
    }

    Write-Log "Limpeza concluída." 'OK'
    exit 0
}
catch {
    if (-not $script:LogFile) {
        try {
            $fallbackRoot = "$env:ProgramData\WindowsOptimizer\Logs"
            New-SafeDirectory -Path $fallbackRoot
            $script:LogFile = Join-Path $fallbackRoot ("02-Temp-Cleanup-ERROR-{0}.log" -f (Get-Date -Format 'yyyyMMdd-HHmmss'))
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
