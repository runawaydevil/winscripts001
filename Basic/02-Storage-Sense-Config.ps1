<#
.SYNOPSIS
    03-Storage-Sense-Config.ps1

.DESCRIPTION
    Ativa e configura o Storage Sense usando políticas oficiais do Windows em:
      HKLM:\SOFTWARE\Policies\Microsoft\Windows\StorageSense

    Configuração padrão conservadora:
      - Storage Sense ativado.
      - Limpeza de arquivos temporários ativada.
      - Cadência semanal.
      - Lixeira: remover itens com mais de 30 dias.
      - Downloads: nunca limpar automaticamente.
      - Conteúdo em nuvem/OneDrive: nunca desidratar automaticamente.

    Por usar HKLM/Policies, o script deve ser executado como Administrador.
    Essas configurações podem deixar opções bloqueadas/cinzas na interface de Configurações,
    pois passam a ser gerenciadas por política.

.PARAMETER Cadence
    Frequência de execução do Storage Sense:
      LowDiskSpace = Somente quando houver pouco espaço em disco
      Daily        = Todos os dias
      Weekly       = Toda semana
      Monthly      = Todo mês

    Padrão: Weekly

.PARAMETER EnableTemporaryFilesCleanup
    Ativa a limpeza de arquivos temporários do usuário que não estão em uso.
    Padrão: $true

.PARAMETER RecycleBinDays
    Número mínimo de dias antes de o Storage Sense remover arquivos da Lixeira.
    0 = nunca remover da Lixeira.
    Intervalo: 0-365
    Padrão: 30

.PARAMETER DownloadsDays
    Número mínimo de dias antes de o Storage Sense remover arquivos da pasta Downloads.
    0 = nunca remover Downloads.
    Intervalo: 0-365
    Padrão: 0

.PARAMETER CloudContentDays
    Número mínimo de dias antes de o Storage Sense tornar conteúdo em nuvem apenas online.
    0 = nunca desidratar conteúdo em nuvem.
    Intervalo: 0-365
    Padrão: 0

.PARAMETER DisableStorageSense
    Define política para bloquear/desativar Storage Sense.

.PARAMETER RemovePolicy
    Remove os valores de política criados por este script, devolvendo o controle ao Windows/usuário.
    Não apaga a chave se ela tiver outros valores desconhecidos.

.PARAMETER ReportOnly
    Mostra e registra o que seria alterado, sem alterar o Registro.

.PARAMETER LogRoot
    Pasta onde logs e backups serão salvos.
    Padrão: C:\ProgramData\WindowsOptimizer\Logs

.EXAMPLE
    .\03-Storage-Sense-Config.ps1

.EXAMPLE
    .\03-Storage-Sense-Config.ps1 -Cadence Monthly -RecycleBinDays 60

.EXAMPLE
    .\03-Storage-Sense-Config.ps1 -DownloadsDays 0 -CloudContentDays 0

.EXAMPLE
    .\03-Storage-Sense-Config.ps1 -RemovePolicy

.EXAMPLE
    .\03-Storage-Sense-Config.ps1 -ReportOnly

.EXAMPLE
    .\03-Storage-Sense-Config.ps1 -WhatIf

.NOTES
    Risco: Baixo
    Recomendação: manter DownloadsDays=0 para evitar apagar Downloads automaticamente.
#>

[CmdletBinding(SupportsShouldProcess = $true, ConfirmImpact = 'Low')]
param(
    [Parameter(Mandatory = $false)]
    [ValidateSet('LowDiskSpace', 'Daily', 'Weekly', 'Monthly')]
    [string]$Cadence = 'Weekly',

    [Parameter(Mandatory = $false)]
    [bool]$EnableTemporaryFilesCleanup = $true,

    [Parameter(Mandatory = $false)]
    [ValidateRange(0, 365)]
    [int]$RecycleBinDays = 30,

    [Parameter(Mandatory = $false)]
    [ValidateRange(0, 365)]
    [int]$DownloadsDays = 0,

    [Parameter(Mandatory = $false)]
    [ValidateRange(0, 365)]
    [int]$CloudContentDays = 0,

    [Parameter(Mandatory = $false)]
    [switch]$DisableStorageSense,

    [Parameter(Mandatory = $false)]
    [switch]$RemovePolicy,

    [Parameter(Mandatory = $false)]
    [switch]$ReportOnly,

    [Parameter(Mandatory = $false)]
    [ValidateNotNullOrEmpty()]
    [string]$LogRoot = "$env:ProgramData\WindowsOptimizer\Logs"
)

Set-StrictMode -Version 2.0
$ErrorActionPreference = 'Stop'

$script:LogFile = $null
$script:BackupRegFile = $null
$script:BackupJsonFile = $null
$transcriptStarted = $false

$script:PolicyRegistryPath = 'HKLM:\SOFTWARE\Policies\Microsoft\Windows\StorageSense'
$script:PolicyRegistryPathForRegExe = 'HKLM\SOFTWARE\Policies\Microsoft\Windows\StorageSense'

$script:ManagedValueNames = @(
    'AllowStorageSenseGlobal',
    'AllowStorageSenseTemporaryFilesCleanup',
    'ConfigStorageSenseGlobalCadence',
    'ConfigStorageSenseRecycleBinCleanupThreshold',
    'ConfigStorageSenseDownloadsCleanupThreshold',
    'ConfigStorageSenseCloudContentDehydrationThreshold'
)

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

function Convert-CadenceToValue {
    param(
        [Parameter(Mandatory = $true)]
        [string]$Name
    )

    switch ($Name) {
        'LowDiskSpace' { return 0 }
        'Daily'        { return 1 }
        'Weekly'       { return 7 }
        'Monthly'      { return 30 }
        default        { throw "Cadência inválida: $Name" }
    }
}

function Get-CurrentPolicyState {
    $state = [ordered]@{
        RegistryPath = $script:PolicyRegistryPath
        Exists       = Test-Path -LiteralPath $script:PolicyRegistryPath
        Values       = [ordered]@{}
    }

    if ($state.Exists) {
        $props = Get-ItemProperty -LiteralPath $script:PolicyRegistryPath -ErrorAction Stop

        foreach ($name in $script:ManagedValueNames) {
            $value = $null
            $exists = $false

            if ($props.PSObject.Properties.Name -contains $name) {
                $value = $props.$name
                $exists = $true
            }

            $state.Values[$name] = [ordered]@{
                Exists = $exists
                Value  = $value
            }
        }
    }
    else {
        foreach ($name in $script:ManagedValueNames) {
            $state.Values[$name] = [ordered]@{
                Exists = $false
                Value  = $null
            }
        }
    }

    return $state
}

function Backup-PolicyRegistry {
    $state = Get-CurrentPolicyState
    $state | ConvertTo-Json -Depth 6 | Set-Content -LiteralPath $script:BackupJsonFile -Encoding UTF8
    Write-Log "Backup JSON salvo em: $script:BackupJsonFile"

    if (Test-Path -LiteralPath $script:PolicyRegistryPath) {
        $regExe = Join-Path $env:SystemRoot 'System32\reg.exe'

        if (Test-Path -LiteralPath $regExe) {
            $args = @(
                'export',
                $script:PolicyRegistryPathForRegExe,
                $script:BackupRegFile,
                '/y'
            )

            $output = & $regExe @args 2>&1
            $exitCode = $LASTEXITCODE

            foreach ($line in $output) {
                Write-Log "[reg.exe] $line"
            }

            if ($exitCode -eq 0) {
                Write-Log "Backup REG salvo em: $script:BackupRegFile" 'OK'
            }
            else {
                Write-Log "Falha ao exportar backup REG. Código: $exitCode" 'WARN'
            }
        }
        else {
            Write-Log "reg.exe não encontrado; backup REG não foi criado." 'WARN'
        }
    }
    else {
        Write-Log "Chave de política ainda não existe; backup REG não é necessário."
    }
}

function Set-PolicyDword {
    param(
        [Parameter(Mandatory = $true)]
        [string]$Name,

        [Parameter(Mandatory = $true)]
        [int]$Value
    )

    $target = "$script:PolicyRegistryPath\$Name"

    if ($ReportOnly) {
        Write-Log "[ReportOnly] Definiria $Name = $Value"
        return
    }

    if ($PSCmdlet.ShouldProcess($target, "Set DWORD = $Value")) {
        if (-not (Test-Path -LiteralPath $script:PolicyRegistryPath)) {
            New-Item -Path $script:PolicyRegistryPath -Force | Out-Null
        }

        New-ItemProperty -LiteralPath $script:PolicyRegistryPath -Name $Name -PropertyType DWord -Value $Value -Force | Out-Null
        Write-Log "Definido: $Name = $Value" 'OK'
    }
}

function Remove-PolicyValue {
    param(
        [Parameter(Mandatory = $true)]
        [string]$Name
    )

    if (-not (Test-Path -LiteralPath $script:PolicyRegistryPath)) {
        Write-Log "Chave não existe; nada a remover para $Name."
        return
    }

    $props = Get-ItemProperty -LiteralPath $script:PolicyRegistryPath -ErrorAction Stop
    if (-not ($props.PSObject.Properties.Name -contains $Name)) {
        Write-Log "Valor não existe; nada a remover: $Name"
        return
    }

    $target = "$script:PolicyRegistryPath\$Name"

    if ($ReportOnly) {
        Write-Log "[ReportOnly] Removeria $Name"
        return
    }

    if ($PSCmdlet.ShouldProcess($target, 'Remove policy value')) {
        Remove-ItemProperty -LiteralPath $script:PolicyRegistryPath -Name $Name -ErrorAction Stop
        Write-Log "Removido: $Name" 'OK'
    }
}

function Show-PolicyState {
    param(
        [Parameter(Mandatory = $true)]
        [string]$Title
    )

    Write-Log "--- $Title ---"
    $state = Get-CurrentPolicyState

    Write-Log "Chave existe: $($state.Exists)"
    foreach ($name in $script:ManagedValueNames) {
        $entry = $state.Values[$name]
        $display = if ($entry.Exists) { $entry.Value } else { '<não definido>' }
        Write-Log " $name = $display"
    }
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
            Write-Log "gpupdate concluído." 'OK'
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
        throw "Execute este script como Administrador. Esta rotina escreve em HKLM:\SOFTWARE\Policies."
    }

    if ($DisableStorageSense -and $RemovePolicy) {
        throw "Use apenas um destes parâmetros por vez: -DisableStorageSense ou -RemovePolicy."
    }

    New-SafeDirectory -Path $LogRoot

    $timestamp = Get-Date -Format 'yyyyMMdd-HHmmss'
    $script:LogFile = Join-Path $LogRoot "03-Storage-Sense-Config-$timestamp.log"
    $script:BackupRegFile = Join-Path $LogRoot "03-Storage-Sense-Config-Backup-$timestamp.reg"
    $script:BackupJsonFile = Join-Path $LogRoot "03-Storage-Sense-Config-Backup-$timestamp.json"
    $transcriptPath = Join-Path $LogRoot "03-Storage-Sense-Config-Transcript-$timestamp.txt"

    New-Item -Path $script:LogFile -ItemType File -Force | Out-Null

    try {
        Start-Transcript -Path $transcriptPath -Force | Out-Null
        $transcriptStarted = $true
    }
    catch {
        # O log próprio continua funcionando mesmo se o transcript falhar.
    }

    Write-Log "=== 03-Storage-Sense-Config iniciado ==="
    Write-Log "Computador: $env:COMPUTERNAME"
    Write-Log "Usuário: $env:USERDOMAIN\$env:USERNAME"
    Write-Log "Windows: $([Environment]::OSVersion.VersionString)"
    Write-Log "PowerShell: $($PSVersionTable.PSVersion)"
    Write-Log "Administrador: $(Test-IsAdministrator)"
    Write-Log "Cadence: $Cadence"
    Write-Log "EnableTemporaryFilesCleanup: $EnableTemporaryFilesCleanup"
    Write-Log "RecycleBinDays: $RecycleBinDays"
    Write-Log "DownloadsDays: $DownloadsDays"
    Write-Log "CloudContentDays: $CloudContentDays"
    Write-Log "DisableStorageSense: $DisableStorageSense"
    Write-Log "RemovePolicy: $RemovePolicy"
    Write-Log "ReportOnly: $ReportOnly | WhatIfPreference: $WhatIfPreference"
    Write-Log "Log principal: $script:LogFile"
    Write-Log "Transcript: $transcriptPath"

    if ($DownloadsDays -gt 0) {
        Write-Log "DownloadsDays > 0: isso pode apagar arquivos da pasta Downloads automaticamente. Só use se for política intencional." 'WARN'
    }

    if ($CloudContentDays -gt 0) {
        Write-Log "CloudContentDays > 0: conteúdo de OneDrive/arquivos em nuvem pode ficar somente online após o período definido." 'WARN'
    }

    Show-PolicyState -Title 'Estado antes'

    Backup-PolicyRegistry

    if ($RemovePolicy) {
        Write-Log "Modo RemovePolicy: removendo apenas os valores gerenciados por este script."

        foreach ($name in $script:ManagedValueNames) {
            Remove-PolicyValue -Name $name
        }

        Invoke-GpUpdateIfAvailable
        Show-PolicyState -Title 'Estado depois'
        Write-Log "Política removida. O Windows/usuário volta a controlar Storage Sense, salvo outras políticas externas." 'OK'
        exit 0
    }

    if ($DisableStorageSense) {
        Write-Log "Modo DisableStorageSense: definindo Storage Sense como bloqueado/desativado por política." 'WARN'

        Set-PolicyDword -Name 'AllowStorageSenseGlobal' -Value 0
        # Remove valores de configuração para evitar ambiguidade.
        foreach ($name in @(
            'AllowStorageSenseTemporaryFilesCleanup',
            'ConfigStorageSenseGlobalCadence',
            'ConfigStorageSenseRecycleBinCleanupThreshold',
            'ConfigStorageSenseDownloadsCleanupThreshold',
            'ConfigStorageSenseCloudContentDehydrationThreshold'
        )) {
            Remove-PolicyValue -Name $name
        }

        Invoke-GpUpdateIfAvailable
        Show-PolicyState -Title 'Estado depois'
        Write-Log "Storage Sense desativado/bloqueado por política." 'OK'
        exit 0
    }

    $cadenceValue = Convert-CadenceToValue -Name $Cadence
    $temporaryFilesValue = if ($EnableTemporaryFilesCleanup) { 1 } else { 0 }

    Write-Log "Aplicando configuração conservadora de Storage Sense."

    Set-PolicyDword -Name 'AllowStorageSenseGlobal' -Value 1
    Set-PolicyDword -Name 'AllowStorageSenseTemporaryFilesCleanup' -Value $temporaryFilesValue
    Set-PolicyDword -Name 'ConfigStorageSenseGlobalCadence' -Value $cadenceValue
    Set-PolicyDword -Name 'ConfigStorageSenseRecycleBinCleanupThreshold' -Value $RecycleBinDays
    Set-PolicyDword -Name 'ConfigStorageSenseDownloadsCleanupThreshold' -Value $DownloadsDays
    Set-PolicyDword -Name 'ConfigStorageSenseCloudContentDehydrationThreshold' -Value $CloudContentDays

    Invoke-GpUpdateIfAvailable

    Show-PolicyState -Title 'Estado depois'

    Write-Log "Configuração concluída." 'OK'
    Write-Log "Observação: as Configurações do Windows podem demorar um pouco para refletir políticas alteradas."
    Write-Log "Para conferir manualmente: Configurações > Sistema > Armazenamento > Sensor de Armazenamento."

    exit 0
}
catch {
    if (-not $script:LogFile) {
        try {
            $fallbackRoot = "$env:ProgramData\WindowsOptimizer\Logs"
            New-SafeDirectory -Path $fallbackRoot
            $script:LogFile = Join-Path $fallbackRoot ("03-Storage-Sense-Config-ERROR-{0}.log" -f (Get-Date -Format 'yyyyMMdd-HHmmss'))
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
