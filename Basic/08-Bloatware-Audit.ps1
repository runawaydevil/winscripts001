<#
.SYNOPSIS
    20-Bloatware-Audit.ps1

.DESCRIPTION
    Audita apps UWP/MSIX/AppX instalados e provisionados no Windows,
    marcando pacotes suspeitos, promocionais ou potencialmente inúteis.

    Este script NÃO remove nada.
    Ele apenas lista e classifica:
      - Apps instalados para o usuário atual ou todos os usuários, se Administrador.
      - Apps provisionados que serão instalados para novos usuários.
      - Possíveis bloatwares por allowlist/denylist/heurísticas.
      - Apps protegidos/essenciais que NÃO devem ser removidos às cegas.

    Risco: Baixo.

.PARAMETER AllUsers
    Tenta listar apps de todos os usuários com Get-AppxPackage -AllUsers.
    Requer Administrador. Se não for admin, o script cai para usuário atual.

.PARAMETER IncludeProvisioned
    Inclui Get-AppxProvisionedPackage -Online.
    Requer Administrador para resultado confiável.

.PARAMETER SuspiciousNameRegex
    Regex adicional para marcar apps como suspeitos.

.PARAMETER ExcludeNameRegex
    Regex para excluir nomes da classificação suspeita.

.PARAMETER ExportJson
    Também exporta JSON detalhado.

.PARAMETER LogRoot
    Pasta onde logs e relatórios serão salvos.
    Padrão: C:\ProgramData\WindowsOptimizer\Logs

.EXAMPLE
    .\20-Bloatware-Audit.ps1

.EXAMPLE
    .\20-Bloatware-Audit.ps1 -AllUsers -IncludeProvisioned

.EXAMPLE
    .\20-Bloatware-Audit.ps1 -SuspiciousNameRegex 'Xbox|Bing|Solitaire|Clipchamp'

.NOTES
    Este é um auditor, não removedor.
    Para remoção futura, crie outro script interativo com confirmação por pacote.
#>

[CmdletBinding()]
param(
    [Parameter(Mandatory = $false)]
    [switch]$AllUsers,

    [Parameter(Mandatory = $false)]
    [switch]$IncludeProvisioned,

    [Parameter(Mandatory = $false)]
    [string]$SuspiciousNameRegex,

    [Parameter(Mandatory = $false)]
    [string]$ExcludeNameRegex,

    [Parameter(Mandatory = $false)]
    [switch]$ExportJson,

    [Parameter(Mandatory = $false)]
    [ValidateNotNullOrEmpty()]
    [string]$LogRoot = "$env:ProgramData\WindowsOptimizer\Logs"
)

Set-StrictMode -Version 2.0
$ErrorActionPreference = 'Stop'

$script:LogFile = $null
$script:TranscriptPath = $null
$script:ReportDirectory = $null
$transcriptStarted = $false

$script:KnownSuspiciousPatterns = @(
    @{ Pattern = '^Microsoft\.BingNews$'; Category = 'News'; Reason = 'Notícias/promocional para muitos ambientes' },
    @{ Pattern = '^Microsoft\.BingWeather$'; Category = 'Weather'; Reason = 'Clima opcional' },
    @{ Pattern = '^Microsoft\.MicrosoftSolitaireCollection$'; Category = 'Game'; Reason = 'Jogo casual pré-instalado' },
    @{ Pattern = '^Microsoft\.GamingApp$'; Category = 'Gaming'; Reason = 'Xbox/Gaming opcional' },
    @{ Pattern = '^Microsoft\.Xbox'; Category = 'Gaming'; Reason = 'Componentes Xbox opcionais para quem não joga' },
    @{ Pattern = '^Microsoft\.ZuneMusic$'; Category = 'Media'; Reason = 'Media player legado/Groove opcional' },
    @{ Pattern = '^Microsoft\.ZuneVideo$'; Category = 'Media'; Reason = 'Movies & TV opcional' },
    @{ Pattern = '^Microsoft\.People$'; Category = 'Contacts'; Reason = 'App de contatos pouco usado' },
    @{ Pattern = '^Microsoft\.GetHelp$'; Category = 'Support'; Reason = 'Ajuda Microsoft opcional' },
    @{ Pattern = '^Microsoft\.Getstarted$'; Category = 'Support'; Reason = 'Dicas/introdução opcional' },
    @{ Pattern = '^Microsoft\.WindowsFeedbackHub$'; Category = 'Feedback'; Reason = 'Feedback Hub opcional' },
    @{ Pattern = '^Microsoft\.MicrosoftOfficeHub$'; Category = 'OfficePromo'; Reason = 'Hub/promocional do Office/Microsoft 365' },
    @{ Pattern = '^Microsoft\.Office\.OneNote$'; Category = 'Office'; Reason = 'OneNote opcional dependendo do ambiente' },
    @{ Pattern = '^Microsoft\.Todos$'; Category = 'ProductivityOptional'; Reason = 'To Do opcional' },
    @{ Pattern = '^Microsoft\.YourPhone$'; Category = 'PhoneLink'; Reason = 'Phone Link opcional' },
    @{ Pattern = '^Microsoft\.WindowsMaps$'; Category = 'Maps'; Reason = 'Maps opcional' },
    @{ Pattern = '^Microsoft\.WindowsSoundRecorder$'; Category = 'Media'; Reason = 'Gravador de som opcional' },
    @{ Pattern = '^Microsoft\.WindowsAlarms$'; Category = 'UtilityOptional'; Reason = 'Alarmes/Relógio opcional' },
    @{ Pattern = '^Microsoft\.PowerAutomateDesktop$'; Category = 'AutomationOptional'; Reason = 'Power Automate opcional' },
    @{ Pattern = '^Microsoft\.Windows.DevHome$'; Category = 'DeveloperOptional'; Reason = 'Dev Home opcional fora de máquinas dev' },
    @{ Pattern = '^Clipchamp\.Clipchamp$'; Category = 'MediaEditor'; Reason = 'Editor de vídeo opcional' },
    @{ Pattern = '^Microsoft\.CorporationII\.QuickAssist$'; Category = 'Support'; Reason = 'Assistência Rápida opcional, mas útil para suporte remoto' },
    @{ Pattern = '^Microsoft\.MicrosoftStickyNotes$'; Category = 'ProductivityOptional'; Reason = 'Sticky Notes opcional' },
    @{ Pattern = '^Microsoft\.SkypeApp$'; Category = 'CommunicationOptional'; Reason = 'Skype opcional' },
    @{ Pattern = '^microsoft\.windowscommunicationsapps$'; Category = 'MailCalendar'; Reason = 'Mail/Calendar legado ou substituído em alguns ambientes' },
    @{ Pattern = '^Microsoft\.OutlookForWindows$'; Category = 'MailCalendar'; Reason = 'Novo Outlook opcional/controverso em alguns ambientes' },
    @{ Pattern = '^SpotifyAB\.SpotifyMusic$'; Category = 'ThirdPartyPromo'; Reason = 'App de música de terceiro pré-instalado em alguns OEMs' },
    @{ Pattern = '^Disney\.'; Category = 'ThirdPartyPromo'; Reason = 'App de streaming/promocional de terceiro' },
    @{ Pattern = '^Facebook\.'; Category = 'ThirdPartyPromo'; Reason = 'App social/promocional de terceiro' }
)

$script:ProtectedPatterns = @(
    @{ Pattern = '^Microsoft\.WindowsStore$'; Reason = 'Microsoft Store; necessária para atualizar/instalar apps Store' },
    @{ Pattern = '^Microsoft\.StorePurchaseApp$'; Reason = 'Componente de compra/licenciamento da Store' },
    @{ Pattern = '^Microsoft\.DesktopAppInstaller$'; Reason = 'App Installer/winget' },
    @{ Pattern = '^Microsoft\.Windows\.ShellExperienceHost$'; Reason = 'Shell do Windows' },
    @{ Pattern = '^Microsoft\.Windows\.StartMenuExperienceHost$'; Reason = 'Start Menu' },
    @{ Pattern = '^Microsoft\.SecHealthUI$'; Reason = 'UI de Segurança do Windows' },
    @{ Pattern = '^Microsoft\.WindowsCalculator$'; Reason = 'Calculadora; normalmente útil e pequena' },
    @{ Pattern = '^Microsoft\.WindowsNotepad$'; Reason = 'Bloco de Notas; normalmente útil e pequeno' },
    @{ Pattern = '^Microsoft\.Paint$'; Reason = 'Paint; app pequeno e útil para muitos usuários' },
    @{ Pattern = '^Microsoft\.Windows\.Photos$'; Reason = 'Visualizador/fotos; usado por fluxo padrão de imagens' },
    @{ Pattern = '^Microsoft\.HEIFImageExtension$'; Reason = 'Codec/extensão de imagem' },
    @{ Pattern = '^Microsoft\.HEVCVideoExtension'; Reason = 'Codec/extensão de vídeo' },
    @{ Pattern = '^Microsoft\.VP9VideoExtensions$'; Reason = 'Codec/extensão de vídeo' },
    @{ Pattern = '^Microsoft\.WebMediaExtensions$'; Reason = 'Codec/extensão de mídia' },
    @{ Pattern = '^Microsoft\.WebpImageExtension$'; Reason = 'Codec/extensão de imagem' },
    @{ Pattern = '^Microsoft\.UI\.Xaml'; Reason = 'Framework UI usado por apps' },
    @{ Pattern = '^Microsoft\.VCLibs'; Reason = 'Framework/runtime usado por apps' },
    @{ Pattern = '^Microsoft\.NET\.Native'; Reason = 'Runtime usado por apps' },
    @{ Pattern = '^Microsoft\.WindowsAppRuntime'; Reason = 'Runtime usado por apps' },
    @{ Pattern = '^Microsoft\.MicrosoftEdge'; Reason = 'Edge/WebView/integrações podem ser dependência de componentes' },
    @{ Pattern = '^Microsoft\.WebView2'; Reason = 'WebView2 runtime usado por vários apps' }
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

function Get-MatchInfo {
    param(
        [Parameter(Mandatory = $true)][string]$Name,
        [Parameter(Mandatory = $true)][array]$Patterns
    )

    foreach ($item in $Patterns) {
        if ($Name -match $item.Pattern) {
            return [PSCustomObject]@{
                Matched = $true
                Category = if ($item.ContainsKey('Category')) { $item.Category } else { 'Protected' }
                Reason = $item.Reason
                Pattern = $item.Pattern
            }
        }
    }

    return [PSCustomObject]@{
        Matched = $false
        Category = ''
        Reason = ''
        Pattern = ''
    }
}

function Get-AppClassification {
    param(
        [Parameter(Mandatory = $true)][string]$Name,
        [Parameter(Mandatory = $false)][bool]$NonRemovable = $false
    )

    $protected = Get-MatchInfo -Name $Name -Patterns $script:ProtectedPatterns
    if ($protected.Matched) {
        return [PSCustomObject]@{
            Classification = 'ProtectedOrKeep'
            Category = $protected.Category
            Reason = $protected.Reason
            MatchPattern = $protected.Pattern
        }
    }

    if ($NonRemovable) {
        return [PSCustomObject]@{
            Classification = 'ProtectedOrNonRemovable'
            Category = 'NonRemovable'
            Reason = 'Pacote marcado como NonRemovable pelo Windows'
            MatchPattern = 'NonRemovable'
        }
    }

    if ($ExcludeNameRegex -and $Name -match $ExcludeNameRegex) {
        return [PSCustomObject]@{
            Classification = 'ExcludedByUserRegex'
            Category = 'UserExcluded'
            Reason = 'Excluído por ExcludeNameRegex'
            MatchPattern = $ExcludeNameRegex
        }
    }

    if ($SuspiciousNameRegex -and $Name -match $SuspiciousNameRegex) {
        return [PSCustomObject]@{
            Classification = 'SuspiciousByUserRegex'
            Category = 'UserSuspicious'
            Reason = 'Marcado por SuspiciousNameRegex'
            MatchPattern = $SuspiciousNameRegex
        }
    }

    $known = Get-MatchInfo -Name $Name -Patterns $script:KnownSuspiciousPatterns
    if ($known.Matched) {
        return [PSCustomObject]@{
            Classification = 'PotentialBloatware'
            Category = $known.Category
            Reason = $known.Reason
            MatchPattern = $known.Pattern
        }
    }

    if ($Name -notmatch '^Microsoft\.') {
        return [PSCustomObject]@{
            Classification = 'ThirdPartyReview'
            Category = 'ThirdParty'
            Reason = 'Pacote de terceiro; revisar se foi instalado pelo OEM ou pelo usuário'
            MatchPattern = 'NonMicrosoft'
        }
    }

    return [PSCustomObject]@{
        Classification = 'Review'
        Category = 'UnknownMicrosoft'
        Reason = 'Pacote Microsoft não classificado; revisar antes de qualquer remoção'
        MatchPattern = ''
    }
}

function Get-InstalledAppRows {
    $rows = New-Object System.Collections.Generic.List[object]

    $useAllUsers = [bool]$AllUsers
    if ($useAllUsers -and -not (Test-IsAdministrator)) {
        Write-Log "AllUsers solicitado, mas sem Administrador. Usando usuário atual." 'WARN'
        $useAllUsers = $false
    }

    try {
        $packages = if ($useAllUsers) {
            @(Get-AppxPackage -AllUsers -ErrorAction Stop)
        }
        else {
            @(Get-AppxPackage -ErrorAction Stop)
        }
    }
    catch {
        Write-Log "Falha ao executar Get-AppxPackage: $($_.Exception.Message)" 'ERROR'
        return $rows
    }

    foreach ($pkg in $packages) {
        $nonRemovable = $false
        if ($pkg.PSObject.Properties.Name -contains 'NonRemovable') {
            $nonRemovable = [bool]$pkg.NonRemovable
        }

        $classification = Get-AppClassification -Name ([string]$pkg.Name) -NonRemovable $nonRemovable

        $rows.Add([PSCustomObject]@{
            Timestamp = Get-Date -Format 'yyyy-MM-dd HH:mm:ss'
            Source = if ($useAllUsers) { 'Installed-AllUsers' } else { 'Installed-CurrentUser' }
            Classification = $classification.Classification
            Category = $classification.Category
            Reason = $classification.Reason
            MatchPattern = $classification.MatchPattern
            Name = [string]$pkg.Name
            PackageFullName = [string]$pkg.PackageFullName
            PackageFamilyName = [string]$pkg.PackageFamilyName
            Publisher = [string]$pkg.Publisher
            Version = [string]$pkg.Version
            Architecture = [string]$pkg.Architecture
            ResourceId = [string]$pkg.ResourceId
            IsFramework = [string]$pkg.IsFramework
            IsBundle = [string]$pkg.IsBundle
            NonRemovable = $nonRemovable
            InstallLocation = [string]$pkg.InstallLocation
            SignatureKind = [string]$pkg.SignatureKind
            Status = [string]$pkg.Status
        })
    }

    return $rows
}

function Get-ProvisionedAppRows {
    $rows = New-Object System.Collections.Generic.List[object]

    if (-not $IncludeProvisioned) {
        return $rows
    }

    if (-not (Test-IsAdministrator)) {
        Write-Log "IncludeProvisioned solicitado, mas sem Administrador. Pulando Get-AppxProvisionedPackage -Online." 'WARN'
        return $rows
    }

    try {
        $packages = @(Get-AppxProvisionedPackage -Online -ErrorAction Stop)
    }
    catch {
        Write-Log "Falha ao executar Get-AppxProvisionedPackage -Online: $($_.Exception.Message)" 'ERROR'
        return $rows
    }

    foreach ($pkg in $packages) {
        $classification = Get-AppClassification -Name ([string]$pkg.DisplayName)

        $rows.Add([PSCustomObject]@{
            Timestamp = Get-Date -Format 'yyyy-MM-dd HH:mm:ss'
            Source = 'Provisioned-Online'
            Classification = $classification.Classification
            Category = $classification.Category
            Reason = $classification.Reason
            MatchPattern = $classification.MatchPattern
            Name = [string]$pkg.DisplayName
            PackageFullName = [string]$pkg.PackageName
            PackageFamilyName = ''
            Publisher = ''
            Version = ''
            Architecture = ''
            ResourceId = ''
            IsFramework = ''
            IsBundle = ''
            NonRemovable = ''
            InstallLocation = ''
            SignatureKind = ''
            Status = ''
        })
    }

    return $rows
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
    $script:ReportDirectory = Join-Path $LogRoot "20-Bloatware-Audit-$timestamp"
    New-SafeDirectory -Path $script:ReportDirectory

    $script:LogFile = Join-Path $script:ReportDirectory '20-Bloatware-Audit.log'
    $script:TranscriptPath = Join-Path $script:ReportDirectory '20-Bloatware-Audit-Transcript.txt'
    $auditCsv = Join-Path $script:ReportDirectory 'bloatware-audit.csv'
    $summaryCsv = Join-Path $script:ReportDirectory 'bloatware-summary.csv'
    $suspiciousCsv = Join-Path $script:ReportDirectory 'potential-bloatware-only.csv'
    $jsonPath = Join-Path $script:ReportDirectory 'bloatware-audit.json'

    New-Item -Path $script:LogFile -ItemType File -Force | Out-Null

    try {
        Start-Transcript -Path $script:TranscriptPath -Force | Out-Null
        $transcriptStarted = $true
    }
    catch {}

    Write-Log "=== 20-Bloatware-Audit iniciado ==="
    Write-Log "Computador: $env:COMPUTERNAME"
    Write-Log "Usuário: $env:USERDOMAIN\$env:USERNAME"
    Write-Log "Windows: $([Environment]::OSVersion.VersionString)"
    Write-Log "PowerShell: $($PSVersionTable.PSVersion)"
    Write-Log "Administrador: $(Test-IsAdministrator)"
    Write-Log "AllUsers: $AllUsers | IncludeProvisioned: $IncludeProvisioned | ExportJson: $ExportJson"
    Write-Log "SuspiciousNameRegex: $SuspiciousNameRegex | ExcludeNameRegex: $ExcludeNameRegex"
    Write-Log "Pasta de relatórios: $script:ReportDirectory"

    $rows = New-Object System.Collections.Generic.List[object]

    foreach ($row in (Get-InstalledAppRows)) {
        $rows.Add($row)
    }

    foreach ($row in (Get-ProvisionedAppRows)) {
        $rows.Add($row)
    }

    $orderedRows = @($rows | Sort-Object Classification, Category, Name, Source)
    $orderedRows | Export-Csv -LiteralPath $auditCsv -NoTypeInformation -Encoding UTF8

    $suspicious = @($orderedRows | Where-Object {
        $_.Classification -in @('PotentialBloatware', 'SuspiciousByUserRegex', 'ThirdPartyReview')
    })
    $suspicious | Export-Csv -LiteralPath $suspiciousCsv -NoTypeInformation -Encoding UTF8

    $summary = @($orderedRows |
        Group-Object Source, Classification, Category |
        ForEach-Object {
            $parts = $_.Name -split ', '
            [PSCustomObject]@{
                Source = $parts[0]
                Classification = $parts[1]
                Category = $parts[2]
                Count = $_.Count
            }
        } |
        Sort-Object Source, Classification, Category)

    $summary | Export-Csv -LiteralPath $summaryCsv -NoTypeInformation -Encoding UTF8

    if ($ExportJson) {
        $orderedRows | ConvertTo-Json -Depth 5 | Set-Content -LiteralPath $jsonPath -Encoding UTF8
        Write-Log "JSON: $jsonPath" 'OK'
    }

    Write-Log "Total auditado: $($orderedRows.Count)"
    Write-Log "Potenciais bloatwares/revisão: $($suspicious.Count)"
    Write-Log "CSV completo: $auditCsv" 'OK'
    Write-Log "CSV resumo: $summaryCsv" 'OK'
    Write-Log "CSV só suspeitos: $suspiciousCsv" 'OK'

    Write-Log "Este script não remove nada. A próxima etapa correta seria um removedor interativo com allowlist, confirmação por pacote e backup." 'WARN'
    exit 0
}
catch {
    if (-not $script:LogFile) {
        try {
            $fallbackRoot = Join-Path $env:LOCALAPPDATA 'WindowsOptimizer\Logs'
            New-SafeDirectory -Path $fallbackRoot
            $fallbackDir = Join-Path $fallbackRoot ("20-Bloatware-Audit-ERROR-{0}" -f (Get-Date -Format 'yyyyMMdd-HHmmss'))
            New-SafeDirectory -Path $fallbackDir
            $script:LogFile = Join-Path $fallbackDir '20-Bloatware-Audit-ERROR.log'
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
