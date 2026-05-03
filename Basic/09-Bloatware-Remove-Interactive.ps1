<#
.SYNOPSIS
    21-Bloatware-Remove-Interactive.ps1

.DESCRIPTION
    Remove apps UWP/MSIX/AppX pré-instalados com confirmação manual, lista de exceções,
    proteção de componentes críticos e logs detalhados.

    Este script pode remover:
      - Pacotes instalados para o usuário atual.
      - Pacotes instalados para todos os usuários, se -AllUsers e Administrador.
      - Pacotes provisionados, para impedir instalação automática em novos usuários.

    Ele NÃO remove nada sem confirmação manual, exceto se você usar -AutoApprove junto com
    -IUnderstandRisk. O padrão é interativo.

    Risco: Alto.
    Motivo: remover AppX/provisioned packages pode quebrar Store, winget, codecs, apps padrão,
    shell, Start Menu, Segurança do Windows ou dependências de outros apps se filtros forem ruins.

.PARAMETER AllUsers
    Remove pacotes instalados para todos os usuários usando Remove-AppxPackage -AllUsers.
    Requer Administrador.

.PARAMETER CurrentUserOnly
    Remove apenas pacotes instalados no usuário atual.
    Se nem -AllUsers nem -CurrentUserOnly forem usados, o padrão é CurrentUserOnly.

.PARAMETER IncludeProvisioned
    Também remove pacotes provisionados com Remove-AppxProvisionedPackage -Online.
    Requer Administrador.

.PARAMETER CandidateRegex
    Regex de nomes candidatos. Se omitido, usa uma lista conservadora de bloatware comum.

.PARAMETER IncludeName
    Lista explícita de nomes AppX para incluir. Aceita curingas simples via -like.

.PARAMETER ExcludeName
    Lista de nomes para nunca remover. Aceita curingas simples via -like.

.PARAMETER ExcludeListPath
    Arquivo texto com um nome/padrão por linha para exceções.
    Linhas vazias e linhas começando com # são ignoradas.

.PARAMETER AuditCsvPath
    CSV gerado pelo 20-Bloatware-Audit.ps1. Se informado, usa como base de candidatos
    e cruza com os pacotes atualmente instalados/provisionados.

.PARAMETER IncludeProtected
    Permite que pacotes protegidos apareçam como candidatos.
    Ainda assim haverá confirmação manual. Não recomendado.

.PARAMETER ExportCandidatesOnly
    Só exporta candidatos e sai.

.PARAMETER AutoApprove
    Não pergunta pacote por pacote. Requer -IUnderstandRisk.
    Não recomendado. Existe para automação controlada.

.PARAMETER IUnderstandRisk
    Confirmação explícita para permitir -AutoApprove.

.PARAMETER ReportOnly
    Simula o fluxo e registra o que seria removido.

.PARAMETER LogRoot
    Pasta onde logs e relatórios serão salvos.
    Padrão: C:\ProgramData\WindowsOptimizer\Logs

.EXAMPLE
    .\21-Bloatware-Remove-Interactive.ps1

.EXAMPLE
    .\21-Bloatware-Remove-Interactive.ps1 -IncludeProvisioned

.EXAMPLE
    .\21-Bloatware-Remove-Interactive.ps1 -AllUsers -IncludeProvisioned

.EXAMPLE
    .\21-Bloatware-Remove-Interactive.ps1 -CandidateRegex 'Xbox|Bing|Solitaire|Clipchamp'

.EXAMPLE
    .\21-Bloatware-Remove-Interactive.ps1 -AuditCsvPath "C:\...\potential-bloatware-only.csv"

.EXAMPLE
    .\21-Bloatware-Remove-Interactive.ps1 -ReportOnly

.NOTES
    Recomenda-se rodar primeiro:
      .\20-Bloatware-Audit.ps1 -AllUsers -IncludeProvisioned
#>

[CmdletBinding(SupportsShouldProcess = $true, ConfirmImpact = 'High')]
param(
    [Parameter(Mandatory = $false)]
    [switch]$AllUsers,

    [Parameter(Mandatory = $false)]
    [switch]$CurrentUserOnly,

    [Parameter(Mandatory = $false)]
    [switch]$IncludeProvisioned,

    [Parameter(Mandatory = $false)]
    [string]$CandidateRegex,

    [Parameter(Mandatory = $false)]
    [string[]]$IncludeName = @(),

    [Parameter(Mandatory = $false)]
    [string[]]$ExcludeName = @(),

    [Parameter(Mandatory = $false)]
    [string]$ExcludeListPath,

    [Parameter(Mandatory = $false)]
    [string]$AuditCsvPath,

    [Parameter(Mandatory = $false)]
    [switch]$IncludeProtected,

    [Parameter(Mandatory = $false)]
    [switch]$ExportCandidatesOnly,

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
$script:CandidateCsv = $null
$script:RemovalCsv = $null
$transcriptStarted = $false

$script:DefaultCandidateRegex = '^(Microsoft\.BingNews|Microsoft\.BingWeather|Microsoft\.MicrosoftSolitaireCollection|Microsoft\.GamingApp|Microsoft\.Xbox|Microsoft\.ZuneMusic|Microsoft\.ZuneVideo|Microsoft\.People|Microsoft\.GetHelp|Microsoft\.Getstarted|Microsoft\.WindowsFeedbackHub|Microsoft\.MicrosoftOfficeHub|Microsoft\.Office\.OneNote|Microsoft\.Todos|Microsoft\.YourPhone|Microsoft\.WindowsMaps|Microsoft\.WindowsSoundRecorder|Microsoft\.WindowsAlarms|Microsoft\.PowerAutomateDesktop|Microsoft\.Windows\.DevHome|Clipchamp\.Clipchamp|Microsoft\.SkypeApp|microsoft\.windowscommunicationsapps|Microsoft\.OutlookForWindows|SpotifyAB\.SpotifyMusic|Disney\.|Facebook\.)'

$script:ProtectedPatterns = @(
    '^Microsoft\.WindowsStore$',
    '^Microsoft\.StorePurchaseApp$',
    '^Microsoft\.DesktopAppInstaller$',
    '^Microsoft\.Windows\.ShellExperienceHost$',
    '^Microsoft\.Windows\.StartMenuExperienceHost$',
    '^Microsoft\.SecHealthUI$',
    '^Microsoft\.AAD\.BrokerPlugin$',
    '^Microsoft\.AccountsControl$',
    '^Microsoft\.Windows\.CloudExperienceHost$',
    '^Microsoft\.Windows\.OOBENetwork',
    '^Microsoft\.WindowsCalculator$',
    '^Microsoft\.WindowsNotepad$',
    '^Microsoft\.Paint$',
    '^Microsoft\.Windows\.Photos$',
    '^Microsoft\.HEIFImageExtension$',
    '^Microsoft\.HEVCVideoExtension',
    '^Microsoft\.VP9VideoExtensions$',
    '^Microsoft\.WebMediaExtensions$',
    '^Microsoft\.WebpImageExtension$',
    '^Microsoft\.UI\.Xaml',
    '^Microsoft\.VCLibs',
    '^Microsoft\.NET\.Native',
    '^Microsoft\.WindowsAppRuntime',
    '^Microsoft\.MicrosoftEdge',
    '^Microsoft\.WebView',
    '^Microsoft\.RawImageExtension$',
    '^Microsoft\.AV1VideoExtension$',
    '^Microsoft\.MPEG2VideoExtension$'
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

function Import-ExcludePatterns {
    $patterns = New-Object System.Collections.Generic.List[string]

    foreach ($item in $ExcludeName) {
        if ($item -and $item.Trim().Length -gt 0) {
            $patterns.Add($item.Trim())
        }
    }

    if ($ExcludeListPath) {
        if (-not (Test-Path -LiteralPath $ExcludeListPath)) {
            throw "ExcludeListPath não encontrado: $ExcludeListPath"
        }

        Get-Content -LiteralPath $ExcludeListPath -Encoding UTF8 | ForEach-Object {
            $line = [string]$_
            $trimmed = $line.Trim()
            if ($trimmed.Length -gt 0 -and -not $trimmed.StartsWith('#')) {
                $patterns.Add($trimmed)
            }
        }
    }

    return [string[]]$patterns
}

function Test-NameLikeAny {
    param(
        [Parameter(Mandatory = $true)][string]$Name,
        [Parameter(Mandatory = $true)][string[]]$Patterns
    )

    foreach ($pattern in $Patterns) {
        if ($Name -like $pattern) {
            return $true
        }
    }

    return $false
}

function Test-ProtectedPackageName {
    param([Parameter(Mandatory = $true)][string]$Name)

    foreach ($pattern in $script:ProtectedPatterns) {
        if ($Name -match $pattern) {
            return $true
        }
    }

    return $false
}

function Get-AuditCsvCandidateNames {
    $names = New-Object System.Collections.Generic.HashSet[string]([StringComparer]::OrdinalIgnoreCase)

    if (-not $AuditCsvPath) {
        return $names
    }

    if (-not (Test-Path -LiteralPath $AuditCsvPath)) {
        throw "AuditCsvPath não encontrado: $AuditCsvPath"
    }

    $rows = @(Import-Csv -LiteralPath $AuditCsvPath)
    foreach ($row in $rows) {
        if ($row.PSObject.Properties.Name -contains 'Name' -and $row.Name) {
            [void]$names.Add([string]$row.Name)
        }
    }

    Write-Log "Nomes carregados do AuditCsvPath: $($names.Count)"
    return $names
}

function Get-InstalledPackages {
    $useAllUsers = [bool]$AllUsers
    if ($useAllUsers -and -not (Test-IsAdministrator)) {
        throw "Use -AllUsers apenas em PowerShell como Administrador."
    }

    if (-not $useAllUsers) {
        $CurrentUserOnly = $true
    }

    try {
        if ($useAllUsers) {
            return @(Get-AppxPackage -AllUsers -ErrorAction Stop)
        }

        return @(Get-AppxPackage -ErrorAction Stop)
    }
    catch {
        throw "Falha ao listar AppX instalados: $($_.Exception.Message)"
    }
}

function Get-ProvisionedPackages {
    if (-not $IncludeProvisioned) {
        return @()
    }

    if (-not (Test-IsAdministrator)) {
        throw "Use -IncludeProvisioned apenas em PowerShell como Administrador."
    }

    try {
        return @(Get-AppxProvisionedPackage -Online -ErrorAction Stop)
    }
    catch {
        throw "Falha ao listar AppX provisionados: $($_.Exception.Message)"
    }
}

function Get-CandidatePackageRows {
    $excludePatterns = Import-ExcludePatterns
    $auditNames = Get-AuditCsvCandidateNames
    $regex = if ($CandidateRegex) { $CandidateRegex } else { $script:DefaultCandidateRegex }

    $rows = New-Object System.Collections.Generic.List[object]

    $installed = @(Get-InstalledPackages)
    foreach ($pkg in $installed) {
        $name = [string]$pkg.Name
        $protected = Test-ProtectedPackageName -Name $name
        $includedByName = if ($IncludeName.Count -gt 0) { Test-NameLikeAny -Name $name -Patterns $IncludeName } else { $false }
        $includedByAudit = if ($auditNames.Count -gt 0) { $auditNames.Contains($name) } else { $false }
        $includedByRegex = $name -match $regex
        $excluded = Test-NameLikeAny -Name $name -Patterns $excludePatterns

        $eligible = ($includedByName -or $includedByAudit -or $includedByRegex) -and -not $excluded
        if ($protected -and -not $IncludeProtected) {
            $eligible = $false
        }

        $reason = @()
        if ($includedByName) { $reason += 'IncludeName' }
        if ($includedByAudit) { $reason += 'AuditCsv' }
        if ($includedByRegex) { $reason += 'CandidateRegex' }
        if ($excluded) { $reason += 'ExcludedByAllowList' }
        if ($protected) { $reason += 'ProtectedPattern' }
        if ($eligible) { $reason += 'Eligible' }

        $nonRemovable = $false
        if ($pkg.PSObject.Properties.Name -contains 'NonRemovable') {
            $nonRemovable = [bool]$pkg.NonRemovable
        }

        if ($nonRemovable -and -not $IncludeProtected) {
            $eligible = $false
            $reason += 'NonRemovable'
        }

        $rows.Add([PSCustomObject]@{
            Source = if ($AllUsers) { 'Installed-AllUsers' } else { 'Installed-CurrentUser' }
            Eligible = $eligible
            Name = $name
            PackageFullName = [string]$pkg.PackageFullName
            PackageFamilyName = [string]$pkg.PackageFamilyName
            ProvisionedPackageName = ''
            Version = [string]$pkg.Version
            Publisher = [string]$pkg.Publisher
            Architecture = [string]$pkg.Architecture
            NonRemovable = $nonRemovable
            Protected = $protected
            Reason = ($reason -join ';')
        })
    }

    $provisioned = @(Get-ProvisionedPackages)
    foreach ($pkg in $provisioned) {
        $name = [string]$pkg.DisplayName
        $protected = Test-ProtectedPackageName -Name $name
        $includedByName = if ($IncludeName.Count -gt 0) { Test-NameLikeAny -Name $name -Patterns $IncludeName } else { $false }
        $includedByAudit = if ($auditNames.Count -gt 0) { $auditNames.Contains($name) } else { $false }
        $includedByRegex = $name -match $regex
        $excluded = Test-NameLikeAny -Name $name -Patterns $excludePatterns

        $eligible = ($includedByName -or $includedByAudit -or $includedByRegex) -and -not $excluded
        if ($protected -and -not $IncludeProtected) {
            $eligible = $false
        }

        $reason = @()
        if ($includedByName) { $reason += 'IncludeName' }
        if ($includedByAudit) { $reason += 'AuditCsv' }
        if ($includedByRegex) { $reason += 'CandidateRegex' }
        if ($excluded) { $reason += 'ExcludedByAllowList' }
        if ($protected) { $reason += 'ProtectedPattern' }
        if ($eligible) { $reason += 'Eligible' }

        $rows.Add([PSCustomObject]@{
            Source = 'Provisioned-Online'
            Eligible = $eligible
            Name = $name
            PackageFullName = ''
            PackageFamilyName = ''
            ProvisionedPackageName = [string]$pkg.PackageName
            Version = ''
            Publisher = ''
            Architecture = ''
            NonRemovable = ''
            Protected = $protected
            Reason = ($reason -join ';')
        })
    }

    return @($rows | Sort-Object Eligible, Name, Source, PackageFullName -Descending)
}

function Add-RemovalRow {
    param(
        [Parameter(Mandatory = $true)][object]$Row,
        [Parameter(Mandatory = $true)][string]$Action,
        [Parameter(Mandatory = $false)][string]$Message = ''
    )

    [PSCustomObject]@{
        Timestamp = Get-Date -Format 'yyyy-MM-dd HH:mm:ss'
        Action = $Action
        Source = $Row.Source
        Name = $Row.Name
        PackageFullName = $Row.PackageFullName
        ProvisionedPackageName = $Row.ProvisionedPackageName
        Message = $Message
    } | Export-Csv -LiteralPath $script:RemovalCsv -NoTypeInformation -Encoding UTF8 -Append
}

function Confirm-PackageGroup {
    param(
        [Parameter(Mandatory = $true)][string]$Name,
        [Parameter(Mandatory = $true)][array]$Rows
    )

    if ($AutoApprove) {
        return $true
    }

    Write-Host ""
    Write-Host "Candidato: $Name" -ForegroundColor Yellow
    Write-Host "Itens relacionados:"
    foreach ($row in $Rows) {
        Write-Host (" - {0} | {1}" -f $row.Source, $(if ($row.PackageFullName) { $row.PackageFullName } else { $row.ProvisionedPackageName }))
        Write-Host ("   Motivo: {0}" -f $row.Reason)
    }

    Write-Host "Digite S para remover este app, ou qualquer outra coisa para pular." -ForegroundColor Cyan
    $answer = Read-Host "Remover $Name?"
    return ($answer -eq 'S' -or $answer -eq 's')
}

function Remove-CandidateRow {
    param([Parameter(Mandatory = $true)][object]$Row)

    if ($ReportOnly) {
        Write-Log "[ReportOnly] Removeria $($Row.Source): $($Row.Name)"
        Add-RemovalRow -Row $Row -Action 'WouldRemove' -Message 'ReportOnly'
        return
    }

    try {
        if ($Row.Source -like 'Installed-*') {
            if ($PSCmdlet.ShouldProcess($Row.PackageFullName, "Remove-AppxPackage")) {
                if ($AllUsers) {
                    Remove-AppxPackage -Package $Row.PackageFullName -AllUsers -ErrorAction Stop
                }
                else {
                    Remove-AppxPackage -Package $Row.PackageFullName -ErrorAction Stop
                }

                Write-Log "Removido instalado: $($Row.Name) | $($Row.PackageFullName)" 'OK'
                Add-RemovalRow -Row $Row -Action 'RemovedInstalled'
            }
        }
        elseif ($Row.Source -eq 'Provisioned-Online') {
            if ($PSCmdlet.ShouldProcess($Row.ProvisionedPackageName, "Remove-AppxProvisionedPackage -Online")) {
                Remove-AppxProvisionedPackage -Online -PackageName $Row.ProvisionedPackageName -ErrorAction Stop | Out-Null
                Write-Log "Removido provisionado: $($Row.Name) | $($Row.ProvisionedPackageName)" 'OK'
                Add-RemovalRow -Row $Row -Action 'RemovedProvisioned'
            }
        }
    }
    catch {
        Write-Log "Falha ao remover $($Row.Name): $($_.Exception.Message)" 'ERROR'
        Add-RemovalRow -Row $Row -Action 'Failed' -Message $_.Exception.Message
    }
}

try {
    if ([Environment]::OSVersion.Platform -ne [PlatformID]::Win32NT) {
        throw "Este script deve ser executado no Windows."
    }

    if ($AllUsers -and $CurrentUserOnly) {
        throw "Use apenas um: -AllUsers ou -CurrentUserOnly."
    }

    if ($AutoApprove -and -not $IUnderstandRisk) {
        throw "Para usar -AutoApprove, informe também -IUnderstandRisk."
    }

    try {
        New-SafeDirectory -Path $LogRoot
    }
    catch {
        $LogRoot = Join-Path $env:LOCALAPPDATA 'WindowsOptimizer\Logs'
        New-SafeDirectory -Path $LogRoot
    }

    $timestamp = Get-Date -Format 'yyyyMMdd-HHmmss'
    $script:ReportDirectory = Join-Path $LogRoot "21-Bloatware-Remove-Interactive-$timestamp"
    New-SafeDirectory -Path $script:ReportDirectory

    $script:LogFile = Join-Path $script:ReportDirectory '21-Bloatware-Remove-Interactive.log'
    $script:TranscriptPath = Join-Path $script:ReportDirectory '21-Bloatware-Remove-Interactive-Transcript.txt'
    $script:CandidateCsv = Join-Path $script:ReportDirectory 'bloatware-removal-candidates.csv'
    $script:RemovalCsv = Join-Path $script:ReportDirectory 'bloatware-removal-results.csv'

    New-Item -Path $script:LogFile -ItemType File -Force | Out-Null
    'Timestamp,Action,Source,Name,PackageFullName,ProvisionedPackageName,Message' | Set-Content -LiteralPath $script:RemovalCsv -Encoding UTF8

    try {
        Start-Transcript -Path $script:TranscriptPath -Force | Out-Null
        $transcriptStarted = $true
    }
    catch {}

    Write-Log "=== 21-Bloatware-Remove-Interactive iniciado ==="
    Write-Log "Administrador: $(Test-IsAdministrator)"
    Write-Log "AllUsers: $AllUsers | CurrentUserOnly: $CurrentUserOnly | IncludeProvisioned: $IncludeProvisioned"
    Write-Log "ReportOnly: $ReportOnly | AutoApprove: $AutoApprove | WhatIfPreference: $WhatIfPreference"
    Write-Log "CandidateRegex: $(if ($CandidateRegex) { $CandidateRegex } else { '<default>' })"
    Write-Log "AuditCsvPath: $AuditCsvPath"
    Write-Log "Pasta de relatórios: $script:ReportDirectory"

    $rows = @(Get-CandidatePackageRows)
    $rows | Export-Csv -LiteralPath $script:CandidateCsv -NoTypeInformation -Encoding UTF8

    $eligible = @($rows | Where-Object { $_.Eligible })
    Write-Log "Itens auditados: $($rows.Count)"
    Write-Log "Itens elegíveis: $($eligible.Count)"
    Write-Log "CSV de candidatos: $script:CandidateCsv"

    if ($ExportCandidatesOnly) {
        Write-Log "ExportCandidatesOnly ativo: saindo sem remover." 'WARN'
        exit 0
    }

    if ($eligible.Count -eq 0) {
        Write-Log "Nenhum candidato elegível para remoção." 'OK'
        exit 0
    }

    $groups = @($eligible | Group-Object Name | Sort-Object Name)
    foreach ($group in $groups) {
        $groupRows = @($group.Group)
        if (Confirm-PackageGroup -Name $group.Name -Rows $groupRows) {
            foreach ($row in $groupRows) {
                Remove-CandidateRow -Row $row
            }
        }
        else {
            foreach ($row in $groupRows) {
                Add-RemovalRow -Row $row -Action 'SkippedByUser' -Message 'Manual prompt declined'
            }
            Write-Log "Pulou: $($group.Name)"
        }
    }

    Write-Log "Resultados: $script:RemovalCsv"
    Write-Log "Concluído. Reinicie o Windows se apps ainda aparecerem no Start ou se a Store mantiver caches visuais." 'WARN'
    exit 0
}
catch {
    if (-not $script:LogFile) {
        try {
            $fallbackRoot = Join-Path $env:LOCALAPPDATA 'WindowsOptimizer\Logs'
            New-SafeDirectory -Path $fallbackRoot
            $fallbackDir = Join-Path $fallbackRoot ("21-Bloatware-Remove-Interactive-ERROR-{0}" -f (Get-Date -Format 'yyyyMMdd-HHmmss'))
            New-SafeDirectory -Path $fallbackDir
            $script:LogFile = Join-Path $fallbackDir '21-Bloatware-Remove-Interactive-ERROR.log'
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
