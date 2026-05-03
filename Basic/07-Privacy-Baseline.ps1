<#
.SYNOPSIS
    12-Privacy-Baseline.ps1

.DESCRIPTION
    Aplica uma baseline de privacidade para reduzir anúncios, sugestões,
    conteúdo promovido da Microsoft, diagnóstico opcional e execução de apps em segundo plano.

    O foco é remover/reduzir anúncios e recomendações da Microsoft em áreas como:
      - Start/Menu Iniciar
      - Search/Pesquisa
      - Settings/Configurações
      - Windows Spotlight
      - Widgets/News and Interests
      - Welcome Experience
      - Tips/Suggestions
      - Advertising ID
      - Consumer Experiences
      - Tailored Experiences

    Aviso honesto:
      - Não dá para prometer "zero anúncios em 100% do Windows" para sempre.
      - A Microsoft muda superfícies e alguns apps têm controles próprios.
      - Este script aplica as políticas e preferências mais relevantes e reversíveis.
      - Não desinstala apps, não bloqueia Windows Update, não desativa Defender e não mexe em firewall.

.PARAMETER BackgroundAppsMode
    Controle de apps em segundo plano:
      UserControlled = usuário decide nas Configurações
      ForceDeny      = força negação para apps Windows em segundo plano
      ForceAllow     = força permissão

    Padrão: UserControlled
    Observação: ForceDeny pode quebrar notificações/sync de email, mensagens e apps de comunicação.

.PARAMETER DiagnosticDataLevel
    Nível de diagnóstico via política:
      Required = dados obrigatórios/básicos
      Off      = tenta desativar diagnóstico, disponível apenas em Enterprise/Education/Server

    Padrão: Required

.PARAMETER KeepWidgets
    Não desativa Widgets/News and Interests.

.PARAMETER KeepWebSearch
    Não desativa resultados/sugestões web no Windows Search.

.PARAMETER KeepSpotlight
    Não desativa Windows Spotlight/Cloud Content.

.PARAMETER KeepStartRecommendations
    Não mexe em recomendações/sugestões do Start/Menu Iniciar e ContentDeliveryManager.

.PARAMETER RemovePolicy
    Remove os valores de política/preferência gerenciados por este script.
    Não restaura valores antigos; para restauração fiel, use -RestoreFromBackupJson.

.PARAMETER RestoreFromBackupJson
    Restaura os valores de registro a partir de backup JSON gerado por este script.

.PARAMETER ReportOnly
    Apenas registra o que seria alterado, sem alterar o Registro.

.PARAMETER LogRoot
    Pasta onde logs, relatórios e backups serão salvos.
    Padrão: C:\ProgramData\WindowsOptimizer\Logs

.EXAMPLE
    .\12-Privacy-Baseline.ps1

.EXAMPLE
    .\12-Privacy-Baseline.ps1 -ReportOnly

.EXAMPLE
    .\12-Privacy-Baseline.ps1 -BackgroundAppsMode ForceDeny

.EXAMPLE
    .\12-Privacy-Baseline.ps1 -RemovePolicy

.EXAMPLE
    .\12-Privacy-Baseline.ps1 -RestoreFromBackupJson "C:\ProgramData\WindowsOptimizer\Logs\12-Privacy-Baseline-YYYYMMDD-HHMMSS\backup-before.json"

.NOTES
    Risco: Médio
    Motivo: altera políticas HKLM/HKCU e pode deixar opções bloqueadas/cinzas na interface.
#>

[CmdletBinding(SupportsShouldProcess = $true, ConfirmImpact = 'Medium')]
param(
    [Parameter(Mandatory = $false)]
    [ValidateSet('UserControlled', 'ForceDeny', 'ForceAllow')]
    [string]$BackgroundAppsMode = 'UserControlled',

    [Parameter(Mandatory = $false)]
    [ValidateSet('Required', 'Off')]
    [string]$DiagnosticDataLevel = 'Required',

    [Parameter(Mandatory = $false)]
    [switch]$KeepWidgets,

    [Parameter(Mandatory = $false)]
    [switch]$KeepWebSearch,

    [Parameter(Mandatory = $false)]
    [switch]$KeepSpotlight,

    [Parameter(Mandatory = $false)]
    [switch]$KeepStartRecommendations,

    [Parameter(Mandatory = $false)]
    [switch]$RemovePolicy,

    [Parameter(Mandatory = $false)]
    [ValidateNotNullOrEmpty()]
    [string]$RestoreFromBackupJson,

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
$script:BackupJsonFile = $null
$script:RegistryReportCsv = $null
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

function New-RegValueSpec {
    param(
        [Parameter(Mandatory = $true)][string]$Path,
        [Parameter(Mandatory = $true)][string]$Name,
        [Parameter(Mandatory = $true)][ValidateSet('DWord', 'String')][string]$Kind,
        [Parameter(Mandatory = $true)]$Value,
        [Parameter(Mandatory = $true)][string]$Category,
        [Parameter(Mandatory = $true)][string]$Description
    )

    [PSCustomObject]@{
        Path = $Path
        Name = $Name
        Kind = $Kind
        Value = $Value
        Category = $Category
        Description = $Description
    }
}

function Get-PrivacyRegistrySpecs {
    $specs = New-Object System.Collections.Generic.List[object]

    # Advertising ID
    $specs.Add((New-RegValueSpec -Path 'HKLM:\SOFTWARE\Policies\Microsoft\Windows\AdvertisingInfo' -Name 'DisabledByGroupPolicy' -Kind DWord -Value 1 -Category 'AdvertisingId' -Description 'Desativa Advertising ID por política'))
    $specs.Add((New-RegValueSpec -Path 'HKCU:\Software\Microsoft\Windows\CurrentVersion\AdvertisingInfo' -Name 'Enabled' -Kind DWord -Value 0 -Category 'AdvertisingId' -Description 'Desativa Advertising ID para o usuário atual'))

    # Diagnostic data / tailored experiences
    $allowTelemetry = if ($DiagnosticDataLevel -eq 'Off') { 0 } else { 1 }
    $specs.Add((New-RegValueSpec -Path 'HKLM:\SOFTWARE\Policies\Microsoft\Windows\DataCollection' -Name 'AllowTelemetry' -Kind DWord -Value $allowTelemetry -Category 'Diagnostics' -Description 'Define diagnóstico como Required ou Off quando suportado pela edição'))
    $specs.Add((New-RegValueSpec -Path 'HKLM:\SOFTWARE\Policies\Microsoft\Windows\DataCollection' -Name 'LimitDumpCollection' -Kind DWord -Value 1 -Category 'Diagnostics' -Description 'Limita coleta de dumps diagnósticos quando suportado'))
    $specs.Add((New-RegValueSpec -Path 'HKLM:\SOFTWARE\Policies\Microsoft\Windows\DataCollection' -Name 'LimitDiagnosticLogCollection' -Kind DWord -Value 1 -Category 'Diagnostics' -Description 'Limita coleta de logs diagnósticos quando suportado'))
    $specs.Add((New-RegValueSpec -Path 'HKCU:\Software\Microsoft\Windows\CurrentVersion\Privacy' -Name 'TailoredExperiencesWithDiagnosticDataEnabled' -Kind DWord -Value 0 -Category 'Diagnostics' -Description 'Desativa experiências personalizadas com dados de diagnóstico'))

    # App launch tracking and language list
    $specs.Add((New-RegValueSpec -Path 'HKCU:\Software\Microsoft\Windows\CurrentVersion\Explorer\Advanced' -Name 'Start_TrackProgs' -Kind DWord -Value 0 -Category 'GeneralPrivacy' -Description 'Desativa rastreamento de lançamentos de apps para melhorar Start/Search'))
    $specs.Add((New-RegValueSpec -Path 'HKCU:\Control Panel\International\User Profile' -Name 'HttpAcceptLanguageOptOut' -Kind DWord -Value 1 -Category 'GeneralPrivacy' -Description 'Impede sites de acessarem lista de idiomas do Windows'))

    # Background apps
    $backgroundValue = switch ($BackgroundAppsMode) {
        'UserControlled' { 0 }
        'ForceAllow'     { 1 }
        'ForceDeny'      { 2 }
    }
    $specs.Add((New-RegValueSpec -Path 'HKLM:\SOFTWARE\Policies\Microsoft\Windows\AppPrivacy' -Name 'LetAppsRunInBackground' -Kind DWord -Value $backgroundValue -Category 'BackgroundApps' -Description "Apps em segundo plano: $BackgroundAppsMode"))

    if (-not $KeepSpotlight) {
        # Cloud content / Spotlight / Microsoft consumer experiences
        $specs.Add((New-RegValueSpec -Path 'HKLM:\SOFTWARE\Policies\Microsoft\Windows\CloudContent' -Name 'DisableWindowsConsumerFeatures' -Kind DWord -Value 1 -Category 'CloudContent' -Description 'Desativa Microsoft consumer experiences'))
        $specs.Add((New-RegValueSpec -Path 'HKLM:\SOFTWARE\Policies\Microsoft\Windows\CloudContent' -Name 'DisableSoftLanding' -Kind DWord -Value 1 -Category 'CloudContent' -Description 'Não mostrar Windows tips/soft landing'))
        $specs.Add((New-RegValueSpec -Path 'HKLM:\SOFTWARE\Policies\Microsoft\Windows\CloudContent' -Name 'DisableCloudOptimizedContent' -Kind DWord -Value 1 -Category 'CloudContent' -Description 'Desativa conteúdo otimizado por nuvem quando suportado'))

        $specs.Add((New-RegValueSpec -Path 'HKCU:\Software\Policies\Microsoft\Windows\CloudContent' -Name 'DisableWindowsSpotlightFeatures' -Kind DWord -Value 1 -Category 'CloudContent' -Description 'Desativa Windows Spotlight features'))
        $specs.Add((New-RegValueSpec -Path 'HKCU:\Software\Policies\Microsoft\Windows\CloudContent' -Name 'DisableWindowsSpotlightOnActionCenter' -Kind DWord -Value 1 -Category 'CloudContent' -Description 'Desativa Spotlight no Action Center'))
        $specs.Add((New-RegValueSpec -Path 'HKCU:\Software\Policies\Microsoft\Windows\CloudContent' -Name 'DisableWindowsSpotlightOnSettings' -Kind DWord -Value 1 -Category 'CloudContent' -Description 'Desativa sugestões no Settings'))
        $specs.Add((New-RegValueSpec -Path 'HKCU:\Software\Policies\Microsoft\Windows\CloudContent' -Name 'DisableWindowsSpotlightWindowsWelcomeExperience' -Kind DWord -Value 1 -Category 'CloudContent' -Description 'Desativa Windows Welcome Experience'))
        $specs.Add((New-RegValueSpec -Path 'HKCU:\Software\Policies\Microsoft\Windows\CloudContent' -Name 'DisableTailoredExperiencesWithDiagnosticData' -Kind DWord -Value 1 -Category 'CloudContent' -Description 'Não usar diagnóstico para experiências personalizadas'))
        $specs.Add((New-RegValueSpec -Path 'HKCU:\Software\Policies\Microsoft\Windows\CloudContent' -Name 'DisableThirdPartySuggestions' -Kind DWord -Value 1 -Category 'CloudContent' -Description 'Não sugerir conteúdo de terceiros no Spotlight'))
        $specs.Add((New-RegValueSpec -Path 'HKCU:\Software\Policies\Microsoft\Windows\CloudContent' -Name 'ConfigureWindowsSpotlight' -Kind DWord -Value 0 -Category 'CloudContent' -Description 'Desativa Windows Spotlight na tela de bloqueio quando suportado'))
    }

    if (-not $KeepWidgets) {
        # Widgets / News and Interests
        $specs.Add((New-RegValueSpec -Path 'HKLM:\SOFTWARE\Policies\Microsoft\Dsh' -Name 'AllowNewsAndInterests' -Kind DWord -Value 0 -Category 'Widgets' -Description 'Desativa Widgets/News and Interests'))
        $specs.Add((New-RegValueSpec -Path 'HKLM:\SOFTWARE\Policies\Microsoft\Dsh' -Name 'DisableWidgetsBoard' -Kind DWord -Value 1 -Category 'Widgets' -Description 'Desativa Widgets Board quando suportado'))
        $specs.Add((New-RegValueSpec -Path 'HKLM:\SOFTWARE\Policies\Microsoft\Dsh' -Name 'DisableWidgetsOnLockScreen' -Kind DWord -Value 1 -Category 'Widgets' -Description 'Desativa widgets na tela de bloqueio quando suportado'))
    }

    if (-not $KeepWebSearch) {
        # Search highlights, web results and search suggestions
        $specs.Add((New-RegValueSpec -Path 'HKLM:\SOFTWARE\Policies\Microsoft\Windows\Windows Search' -Name 'EnableDynamicContentInWSB' -Kind DWord -Value 0 -Category 'Search' -Description 'Desativa Search Highlights'))
        $specs.Add((New-RegValueSpec -Path 'HKLM:\SOFTWARE\Policies\Microsoft\Windows\Windows Search' -Name 'ConnectedSearchUseWeb' -Kind DWord -Value 0 -Category 'Search' -Description 'Não pesquisar web/exibir resultados web no Search quando suportado'))
        $specs.Add((New-RegValueSpec -Path 'HKLM:\SOFTWARE\Policies\Microsoft\Windows\Windows Search' -Name 'AllowSearchToUseLocation' -Kind DWord -Value 0 -Category 'Search' -Description 'Impede Search/Cortana de usar localização'))
        $specs.Add((New-RegValueSpec -Path 'HKCU:\Software\Policies\Microsoft\Windows\Explorer' -Name 'DisableSearchBoxSuggestions' -Kind DWord -Value 1 -Category 'Search' -Description 'Desativa sugestões web na caixa de pesquisa para o usuário atual'))
        $specs.Add((New-RegValueSpec -Path 'HKCU:\Software\Microsoft\Windows\CurrentVersion\SearchSettings' -Name 'IsDynamicSearchBoxEnabled' -Kind DWord -Value 0 -Category 'Search' -Description 'Desativa conteúdo dinâmico na pesquisa'))
        $specs.Add((New-RegValueSpec -Path 'HKCU:\Software\Microsoft\Windows\CurrentVersion\SearchSettings' -Name 'IsDeviceSearchHistoryEnabled' -Kind DWord -Value 0 -Category 'Search' -Description 'Desativa histórico de pesquisa do dispositivo'))
        $specs.Add((New-RegValueSpec -Path 'HKCU:\Software\Microsoft\Windows\CurrentVersion\Search' -Name 'BingSearchEnabled' -Kind DWord -Value 0 -Category 'Search' -Description 'Desativa Bing Search legado no Start/Search'))
        $specs.Add((New-RegValueSpec -Path 'HKCU:\Software\Microsoft\Windows\CurrentVersion\Search' -Name 'CortanaConsent' -Kind DWord -Value 0 -Category 'Search' -Description 'Desativa consentimento legado da Cortana'))
    }

    if (-not $KeepStartRecommendations) {
        # ContentDeliveryManager / Start recommendations / suggested apps
        $cdm = 'HKCU:\Software\Microsoft\Windows\CurrentVersion\ContentDeliveryManager'
        $cdmValues = @(
            'ContentDeliveryAllowed',
            'FeatureManagementEnabled',
            'OemPreInstalledAppsEnabled',
            'PreInstalledAppsEnabled',
            'PreInstalledAppsEverEnabled',
            'SilentInstalledAppsEnabled',
            'SoftLandingEnabled',
            'SystemPaneSuggestionsEnabled',
            'RotatingLockScreenEnabled',
            'RotatingLockScreenOverlayEnabled',
            'SubscribedContent-310093Enabled',
            'SubscribedContent-338387Enabled',
            'SubscribedContent-338388Enabled',
            'SubscribedContent-338389Enabled',
            'SubscribedContent-338393Enabled',
            'SubscribedContent-353694Enabled',
            'SubscribedContent-353696Enabled',
            'SubscribedContent-353698Enabled'
        )

        foreach ($name in $cdmValues) {
            $specs.Add((New-RegValueSpec -Path $cdm -Name $name -Kind DWord -Value 0 -Category 'StartRecommendations' -Description "Desativa sugestão/conteúdo promovido: $name"))
        }

        $specs.Add((New-RegValueSpec -Path 'HKCU:\Software\Microsoft\Windows\CurrentVersion\Explorer\Advanced' -Name 'Start_IrisRecommendations' -Kind DWord -Value 0 -Category 'StartRecommendations' -Description 'Desativa recomendações/tips no Start quando suportado'))
        $specs.Add((New-RegValueSpec -Path 'HKCU:\Software\Microsoft\Windows\CurrentVersion\Explorer\Advanced' -Name 'Start_AccountNotifications' -Kind DWord -Value 0 -Category 'StartRecommendations' -Description 'Desativa notificações de conta no Start quando suportado'))
        $specs.Add((New-RegValueSpec -Path 'HKCU:\Software\Microsoft\Windows\CurrentVersion\Explorer\Advanced' -Name 'ShowSyncProviderNotifications' -Kind DWord -Value 0 -Category 'StartRecommendations' -Description 'Desativa notificações/promos de sync provider no Explorer'))
    }

    return $specs
}

function Get-RegValueSnapshot {
    param([Parameter(Mandatory = $true)][array]$Specs)

    $snapshot = New-Object System.Collections.Generic.List[object]

    foreach ($spec in $Specs) {
        $exists = $false
        $value = $null
        $kind = $spec.Kind

        if (Test-Path -LiteralPath $spec.Path) {
            try {
                $key = Get-Item -LiteralPath $spec.Path -ErrorAction Stop
                $props = Get-ItemProperty -LiteralPath $spec.Path -ErrorAction Stop

                if ($props.PSObject.Properties.Name -contains $spec.Name) {
                    $exists = $true
                    $value = $props.PSObject.Properties[$spec.Name].Value
                    try { $kind = [string]$key.GetValueKind($spec.Name) } catch {}
                }
            }
            catch {
                Write-Log "Falha ao ler $($spec.Path)\$($spec.Name): $($_.Exception.Message)" 'WARN'
            }
        }

        $snapshot.Add([PSCustomObject]@{
            Path = $spec.Path
            Name = $spec.Name
            Exists = $exists
            Value = $value
            Kind = $kind
            Category = $spec.Category
            Description = $spec.Description
        })
    }

    return $snapshot
}

function Save-Backup {
    param([Parameter(Mandatory = $true)][array]$Specs)

    $backup = [PSCustomObject]@{
        CreatedAt = Get-Date -Format 'yyyy-MM-dd HH:mm:ss'
        ComputerName = $env:COMPUTERNAME
        User = "$env:USERDOMAIN\$env:USERNAME"
        Registry = @(Get-RegValueSnapshot -Specs $Specs)
        Parameters = [PSCustomObject]@{
            BackgroundAppsMode = $BackgroundAppsMode
            DiagnosticDataLevel = $DiagnosticDataLevel
            KeepWidgets = [bool]$KeepWidgets
            KeepWebSearch = [bool]$KeepWebSearch
            KeepSpotlight = [bool]$KeepSpotlight
            KeepStartRecommendations = [bool]$KeepStartRecommendations
        }
        Notes = 'Backup criado antes de aplicar 12-Privacy-Baseline.ps1'
    }

    $backup | ConvertTo-Json -Depth 7 | Set-Content -LiteralPath $script:BackupJsonFile -Encoding UTF8
    Write-Log "Backup salvo em: $script:BackupJsonFile" 'OK'
}

function Add-RegistryReportRow {
    param(
        [Parameter(Mandatory = $true)][object]$Spec,
        [Parameter(Mandatory = $true)][string]$Action,
        [Parameter(Mandatory = $false)][string]$Message = ''
    )

    [PSCustomObject]@{
        Timestamp = Get-Date -Format 'yyyy-MM-dd HH:mm:ss'
        Category = $Spec.Category
        Path = $Spec.Path
        Name = $Spec.Name
        Kind = $Spec.Kind
        DesiredValue = [string]$Spec.Value
        Action = $Action
        Message = $Message
        Description = $Spec.Description
    } | Export-Csv -LiteralPath $script:RegistryReportCsv -NoTypeInformation -Encoding UTF8 -Append
}

function Set-RegValue {
    param([Parameter(Mandatory = $true)][object]$Spec)

    $target = "$($Spec.Path)\$($Spec.Name)"

    if ($ReportOnly) {
        Write-Log "[ReportOnly] Definiria $target = $($Spec.Value) | $($Spec.Description)"
        Add-RegistryReportRow -Spec $Spec -Action 'WouldSet'
        return
    }

    if ($PSCmdlet.ShouldProcess($target, "Set $($Spec.Kind) = $($Spec.Value)")) {
        try {
            if (-not (Test-Path -LiteralPath $Spec.Path)) {
                New-Item -Path $Spec.Path -Force | Out-Null
            }

            if ($Spec.Kind -eq 'DWord') {
                New-ItemProperty -LiteralPath $Spec.Path -Name $Spec.Name -PropertyType DWord -Value ([int]$Spec.Value) -Force | Out-Null
            }
            else {
                New-ItemProperty -LiteralPath $Spec.Path -Name $Spec.Name -PropertyType String -Value ([string]$Spec.Value) -Force | Out-Null
            }

            Write-Log "Definido: $target = $($Spec.Value) | $($Spec.Description)" 'OK'
            Add-RegistryReportRow -Spec $Spec -Action 'Set'
        }
        catch {
            Write-Log "Falha ao definir $target: $($_.Exception.Message)" 'ERROR'
            Add-RegistryReportRow -Spec $Spec -Action 'Failed' -Message $_.Exception.Message
        }
    }
    else {
        Add-RegistryReportRow -Spec $Spec -Action 'SkippedByWhatIfOrConfirm'
    }
}

function Remove-RegValue {
    param([Parameter(Mandatory = $true)][object]$Spec)

    $target = "$($Spec.Path)\$($Spec.Name)"

    if (-not (Test-Path -LiteralPath $Spec.Path)) {
        Add-RegistryReportRow -Spec $Spec -Action 'NotFound'
        return
    }

    $props = Get-ItemProperty -LiteralPath $Spec.Path -ErrorAction Stop
    if (-not ($props.PSObject.Properties.Name -contains $Spec.Name)) {
        Add-RegistryReportRow -Spec $Spec -Action 'NotFound'
        return
    }

    if ($ReportOnly) {
        Write-Log "[ReportOnly] Removeria $target"
        Add-RegistryReportRow -Spec $Spec -Action 'WouldRemove'
        return
    }

    if ($PSCmdlet.ShouldProcess($target, 'Remove registry value')) {
        try {
            Remove-ItemProperty -LiteralPath $Spec.Path -Name $Spec.Name -ErrorAction Stop
            Write-Log "Removido: $target" 'OK'
            Add-RegistryReportRow -Spec $Spec -Action 'Removed'
        }
        catch {
            Write-Log "Falha ao remover $target: $($_.Exception.Message)" 'ERROR'
            Add-RegistryReportRow -Spec $Spec -Action 'Failed' -Message $_.Exception.Message
        }
    }
    else {
        Add-RegistryReportRow -Spec $Spec -Action 'SkippedByWhatIfOrConfirm'
    }
}

function Restore-FromBackup {
    param([Parameter(Mandatory = $true)][string]$BackupPath)

    if (-not (Test-Path -LiteralPath $BackupPath)) {
        throw "Backup JSON não encontrado: $BackupPath"
    }

    $backup = Get-Content -LiteralPath $BackupPath -Raw -Encoding UTF8 | ConvertFrom-Json
    Write-Log "Restaurando backup: $BackupPath"

    foreach ($item in $backup.Registry) {
        $spec = [PSCustomObject]@{
            Path = [string]$item.Path
            Name = [string]$item.Name
            Kind = [string]$item.Kind
            Value = $item.Value
            Category = [string]$item.Category
            Description = 'Restaurado do backup'
        }

        if ([bool]$item.Exists) {
            Set-RegValue -Spec $spec
        }
        else {
            Remove-RegValue -Spec $spec
        }
    }

    Write-Log "Restauração concluída. Reinicie o Explorer ou o Windows para refletir todas as superfícies." 'OK'
}

function Invoke-GpUpdateIfAvailable {
    $gpupdate = Join-Path $env:SystemRoot 'System32\gpupdate.exe'
    if (-not (Test-Path -LiteralPath $gpupdate)) {
        Write-Log "gpupdate.exe não encontrado; pulando atualização de política." 'WARN'
        return
    }

    if ($ReportOnly) {
        Write-Log "[ReportOnly] Chamaria gpupdate /target:computer /force"
        return
    }

    if ($PSCmdlet.ShouldProcess('Local Computer Policy', 'gpupdate /target:computer /force')) {
        try {
            Write-Log "Atualizando política local: gpupdate /target:computer /force"
            $output = & $gpupdate '/target:computer' '/force' 2>&1
            foreach ($line in $output) {
                Write-Log "[gpupdate] $line"
            }
        }
        catch {
            Write-Log "Falha ao executar gpupdate: $($_.Exception.Message)" 'WARN'
        }
    }
}

try {
    if ([Environment]::OSVersion.Platform -ne [PlatformID]::Win32NT) {
        throw "Este script deve ser executado no Windows."
    }

    if (-not (Test-IsAdministrator)) {
        throw "Execute este script como Administrador. A baseline escreve políticas em HKLM:\SOFTWARE\Policies."
    }

    if ($RemovePolicy -and $RestoreFromBackupJson) {
        throw "Use apenas um destes por vez: -RemovePolicy ou -RestoreFromBackupJson."
    }

    New-SafeDirectory -Path $LogRoot

    $timestamp = Get-Date -Format 'yyyyMMdd-HHmmss'
    $script:ReportDirectory = Join-Path $LogRoot "12-Privacy-Baseline-$timestamp"
    New-SafeDirectory -Path $script:ReportDirectory

    $script:LogFile = Join-Path $script:ReportDirectory '12-Privacy-Baseline.log'
    $script:TranscriptPath = Join-Path $script:ReportDirectory '12-Privacy-Baseline-Transcript.txt'
    $script:BackupJsonFile = Join-Path $script:ReportDirectory 'backup-before.json'
    $script:RegistryReportCsv = Join-Path $script:ReportDirectory 'registry-changes-report.csv'

    New-Item -Path $script:LogFile -ItemType File -Force | Out-Null
    'Timestamp,Category,Path,Name,Kind,DesiredValue,Action,Message,Description' | Set-Content -LiteralPath $script:RegistryReportCsv -Encoding UTF8

    try {
        Start-Transcript -Path $script:TranscriptPath -Force | Out-Null
        $transcriptStarted = $true
    }
    catch {}

    Write-Log "=== 12-Privacy-Baseline iniciado ==="
    Write-Log "Computador: $env:COMPUTERNAME"
    Write-Log "Usuário: $env:USERDOMAIN\$env:USERNAME"
    Write-Log "Windows: $([Environment]::OSVersion.VersionString)"
    Write-Log "PowerShell: $($PSVersionTable.PSVersion)"
    Write-Log "Administrador: $(Test-IsAdministrator)"
    Write-Log "BackgroundAppsMode: $BackgroundAppsMode"
    Write-Log "DiagnosticDataLevel: $DiagnosticDataLevel"
    Write-Log "KeepWidgets: $KeepWidgets | KeepWebSearch: $KeepWebSearch | KeepSpotlight: $KeepSpotlight | KeepStartRecommendations: $KeepStartRecommendations"
    Write-Log "RemovePolicy: $RemovePolicy | RestoreFromBackupJson: $RestoreFromBackupJson"
    Write-Log "ReportOnly: $ReportOnly | WhatIfPreference: $WhatIfPreference"
    Write-Log "Pasta de relatórios: $script:ReportDirectory"

    if ($BackgroundAppsMode -eq 'ForceDeny') {
        Write-Log "BackgroundAppsMode=ForceDeny pode quebrar notificações/sync de email, mensagens e apps de comunicação. A própria Microsoft alerta para esse risco." 'WARN'
    }

    if ($DiagnosticDataLevel -eq 'Off') {
        Write-Log "DiagnosticDataLevel=Off só é suportado em algumas edições como Enterprise/Education/Server. Em Home/Pro, o Windows pode ignorar ou limitar para Required." 'WARN'
    }

    $specs = @(Get-PrivacyRegistrySpecs)

    if ($RestoreFromBackupJson) {
        Restore-FromBackup -BackupPath $RestoreFromBackupJson
        Invoke-GpUpdateIfAvailable
        exit 0
    }

    Save-Backup -Specs $specs

    if ($RemovePolicy) {
        Write-Log "RemovePolicy ativo: removendo valores gerenciados por este script." 'WARN'
        foreach ($spec in $specs) {
            Remove-RegValue -Spec $spec
        }
        Invoke-GpUpdateIfAvailable
        Write-Log "Remoção concluída. Para restauração fiel do estado anterior, prefira -RestoreFromBackupJson." 'OK'
        exit 0
    }

    foreach ($spec in $specs) {
        Set-RegValue -Spec $spec
    }

    Invoke-GpUpdateIfAvailable

    Write-Log "Backup para desfazer: $script:BackupJsonFile"
    Write-Log "Relatório de alterações: $script:RegistryReportCsv"
    Write-Log "Baseline aplicada. Reinicie o Explorer ou o Windows para refletir todas as superfícies." 'OK'
    Write-Log "Nota honesta: isso reduz anúncios/sugestões da Microsoft nas principais superfícies do Windows; não promete bloquear publicidade dentro de apps, sites, Edge ou mudanças futuras do Windows." 'WARN'
    exit 0
}
catch {
    if (-not $script:LogFile) {
        try {
            $fallbackRoot = "$env:ProgramData\WindowsOptimizer\Logs"
            New-SafeDirectory -Path $fallbackRoot
            $fallbackDir = Join-Path $fallbackRoot ("12-Privacy-Baseline-ERROR-{0}" -f (Get-Date -Format 'yyyyMMdd-HHmmss'))
            New-SafeDirectory -Path $fallbackDir
            $script:LogFile = Join-Path $fallbackDir '12-Privacy-Baseline-ERROR.log'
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
