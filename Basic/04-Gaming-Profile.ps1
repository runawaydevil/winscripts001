<#
.SYNOPSIS
    10-Gaming-Profile.ps1

.DESCRIPTION
    Aplica um perfil conservador para jogos no Windows:
      - Ajusta plano de energia usando powercfg.
      - Ativa Game Mode para o usuário atual.
      - Desativa captura/Game DVR/background recording da Xbox Game Bar por padrão.
      - Gera relatório de overlays/processos comuns.
      - Opcionalmente encerra processos da Xbox Game Bar e/ou overlays de terceiros.
      - Executa limpeza pré-jogo leve em temporários do usuário.

    O script salva backup JSON antes de alterar energia/registro.
    Para desfazer, use -RestoreFromBackupJson apontando para o backup gerado.

    Importante:
      - Não desinstala Xbox Game Bar.
      - Não desativa Microsoft Defender.
      - Não mexe em Windows Update.
      - Não altera HAGS, HDR, drivers ou serviços do sistema.
      - Não limpa cache de shader por padrão, porque isso pode causar stutter na primeira abertura dos jogos.

.PARAMETER PowerPlan
    Plano de energia desejado:
      Current             = não altera o plano atual
      Balanced            = plano Equilibrado
      HighPerformance     = plano Alto desempenho
      UltimatePerformance = tenta criar/ativar o plano Desempenho Máximo

    Padrão: HighPerformance

.PARAMETER KeepGameDvrAndCaptures
    Mantém captura/Game DVR/background recording da Xbox Game Bar como estão.
    Sem este parâmetro, o script desativa captura/background recording para reduzir overhead.

.PARAMETER DisableGameMode
    Não ativa Game Mode. Útil se você quiser aplicar apenas energia/limpeza.

.PARAMETER StopGameBarProcesses
    Encerra processos conhecidos da Xbox Game Bar na sessão atual.
    Reversível: eles podem voltar ao abrir Win+G ou reiniciar.

.PARAMETER StopThirdPartyOverlayProcesses
    Encerra processos comuns de overlay/captura de terceiros, como OBS, RTSS, Overwolf e Medal.
    Não é padrão porque pode atrapalhar quem usa overlay intencionalmente.

.PARAMETER SkipPreGameCleanup
    Pula a limpeza pré-jogo leve.

.PARAMETER PreGameCleanupDaysOld
    Remove arquivos temporários do usuário mais antigos que este número de dias.
    Padrão: 1

.PARAMETER IncludeWindowsTemp
    Inclui C:\Windows\Temp na limpeza pré-jogo.
    Recomendado executar como Administrador.

.PARAMETER ReportOnly
    Só registra o que seria alterado, sem aplicar mudanças.

.PARAMETER RestoreFromBackupJson
    Restaura plano de energia e valores de registro a partir de um backup JSON gerado por este script.

.PARAMETER LogRoot
    Pasta onde logs, relatórios e backups serão salvos.
    Padrão: C:\ProgramData\WindowsOptimizer\Logs

.EXAMPLE
    .\10-Gaming-Profile.ps1

.EXAMPLE
    .\10-Gaming-Profile.ps1 -ReportOnly

.EXAMPLE
    .\10-Gaming-Profile.ps1 -PowerPlan UltimatePerformance

.EXAMPLE
    .\10-Gaming-Profile.ps1 -KeepGameDvrAndCaptures

.EXAMPLE
    .\10-Gaming-Profile.ps1 -StopGameBarProcesses

.EXAMPLE
    .\10-Gaming-Profile.ps1 -StopThirdPartyOverlayProcesses -WhatIf

.EXAMPLE
    .\10-Gaming-Profile.ps1 -RestoreFromBackupJson "C:\ProgramData\WindowsOptimizer\Logs\10-Gaming-Profile-20260502-180000\backup-before.json"

.NOTES
    Risco: Médio
    Motivo: altera plano de energia, chaves HKCU de Game Mode/Game DVR e pode encerrar processos se solicitado.
#>

[CmdletBinding(SupportsShouldProcess = $true, ConfirmImpact = 'Medium')]
param(
    [Parameter(Mandatory = $false)]
    [ValidateSet('Current', 'Balanced', 'HighPerformance', 'UltimatePerformance')]
    [string]$PowerPlan = 'HighPerformance',

    [Parameter(Mandatory = $false)]
    [switch]$KeepGameDvrAndCaptures,

    [Parameter(Mandatory = $false)]
    [switch]$DisableGameMode,

    [Parameter(Mandatory = $false)]
    [switch]$StopGameBarProcesses,

    [Parameter(Mandatory = $false)]
    [switch]$StopThirdPartyOverlayProcesses,

    [Parameter(Mandatory = $false)]
    [switch]$SkipPreGameCleanup,

    [Parameter(Mandatory = $false)]
    [ValidateRange(0, 365)]
    [int]$PreGameCleanupDaysOld = 1,

    [Parameter(Mandatory = $false)]
    [switch]$IncludeWindowsTemp,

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
$script:OverlayReportCsv = $null
$script:CleanupReportCsv = $null
$transcriptStarted = $false

$script:PowerSchemes = @{
    Balanced            = '381b4222-f694-41f0-9685-ff5bb260df2e'
    HighPerformance     = '8c5e7fda-e8bf-4a96-9a85-a6e23a8c635c'
    UltimatePerformance = 'e9a42b02-d5df-448d-aa00-03f14749eb61'
}

$script:ManagedRegistryValues = @(
    [PSCustomObject]@{
        Path = 'HKCU:\Software\Microsoft\GameBar'
        Name = 'AutoGameModeEnabled'
        DesiredValue = 1
        Description = 'Ativa Game Mode automático para o usuário atual'
    },
    [PSCustomObject]@{
        Path = 'HKCU:\Software\Microsoft\GameBar'
        Name = 'AllowAutoGameMode'
        DesiredValue = 1
        Description = 'Permite Game Mode automático para o usuário atual'
    },
    [PSCustomObject]@{
        Path = 'HKCU:\System\GameConfigStore'
        Name = 'GameDVR_Enabled'
        DesiredValue = 0
        Description = 'Desativa Game DVR para o usuário atual'
    },
    [PSCustomObject]@{
        Path = 'HKCU:\Software\Microsoft\Windows\CurrentVersion\GameDVR'
        Name = 'AppCaptureEnabled'
        DesiredValue = 0
        Description = 'Desativa captura de apps/jogos pela Game Bar'
    },
    [PSCustomObject]@{
        Path = 'HKCU:\Software\Microsoft\Windows\CurrentVersion\GameDVR'
        Name = 'HistoricalCaptureEnabled'
        DesiredValue = 0
        Description = 'Desativa gravação em segundo plano/record what happened'
    }
)

$script:GameBarProcessNames = @(
    'GameBar',
    'GameBarFTServer',
    'XboxGameBarWidgets',
    'GameBarPresenceWriter',
    'XboxPcApp'
)

$script:ThirdPartyOverlayProcessNames = @(
    'obs64',
    'obs32',
    'Overwolf',
    'OverwolfBrowser',
    'Medal',
    'Outplayed',
    'RTSS',
    'RTSSHooksLoader64',
    'MSIAfterburner',
    'NVIDIA Share',
    'NVIDIA Web Helper',
    'DiscordHookHelper',
    'DiscordHookHelper64'
)

$script:OverlayAuditProcessNames = @(
    'GameBar',
    'GameBarFTServer',
    'XboxGameBarWidgets',
    'GameBarPresenceWriter',
    'XboxPcApp',
    'obs64',
    'obs32',
    'Overwolf',
    'OverwolfBrowser',
    'Medal',
    'Outplayed',
    'RTSS',
    'RTSSHooksLoader64',
    'MSIAfterburner',
    'NVIDIA Share',
    'NVIDIA Web Helper',
    'Discord',
    'DiscordCanary',
    'DiscordPTB',
    'DiscordHookHelper',
    'DiscordHookHelper64',
    'steamwebhelper',
    'RadeonSoftware',
    'AMDSoftware',
    'EADesktop',
    'UbisoftConnect'
)

$script:CleanupStats = [ordered]@{
    FilesScanned       = 0
    FilesDeleted       = 0
    DirectoriesScanned = 0
    DirectoriesDeleted = 0
    BytesCandidate     = [int64]0
    BytesFreed         = [int64]0
    Failures           = 0
    Skipped            = 0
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

function Invoke-NativeCommandLogged {
    param(
        [Parameter(Mandatory = $true)]
        [string]$StepName,

        [Parameter(Mandatory = $true)]
        [string]$FilePath,

        [Parameter(Mandatory = $false)]
        [string[]]$Arguments = @(),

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
            Write-Log "$StepName terminou com código não-zero tratado como aviso. Código: $exitCode" 'WARN'
            $success = $true
        }
        else {
            Write-Log "$StepName falhou. Código de saída: $exitCode" 'ERROR'
            $success = $false
        }

        return [PSCustomObject]@{
            StepName = $StepName
            Command  = $displayCommand
            ExitCode = $exitCode
            Success  = $success
        }
    }
    catch {
        Write-Log "$StepName falhou: $($_.Exception.Message)" 'ERROR'
        return [PSCustomObject]@{
            StepName = $StepName
            Command  = $displayCommand
            ExitCode = -1
            Success  = $false
        }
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

function Get-PowerSchemeListText {
    $powerCfg = Get-PowerCfgPath
    $output = & $powerCfg '/list' 2>&1
    return ($output | ForEach-Object { [string]$_ }) -join "`n"
}

function Test-PowerSchemeExists {
    param(
        [Parameter(Mandatory = $true)]
        [string]$Guid
    )

    $list = Get-PowerSchemeListText
    return ($list -match [regex]::Escape($Guid))
}

function Set-GamingPowerPlan {
    param(
        [Parameter(Mandatory = $true)]
        [string]$PlanName
    )

    if ($PlanName -eq 'Current') {
        Write-Log "PowerPlan=Current: plano de energia não será alterado."
        return
    }

    $powerCfg = Get-PowerCfgPath
    $targetGuid = $script:PowerSchemes[$PlanName]

    if (-not $targetGuid) {
        throw "Plano de energia inválido: $PlanName"
    }

    if ($PlanName -eq 'UltimatePerformance') {
        if (-not (Test-PowerSchemeExists -Guid $targetGuid)) {
            Write-Log "Plano Desempenho Máximo não encontrado. Tentando duplicar esquema base oficial." 'WARN'

            if (-not $ReportOnly -and $PSCmdlet.ShouldProcess('Ultimate Performance scheme', 'powercfg /duplicatescheme')) {
                $result = Invoke-NativeCommandLogged -StepName 'Criar plano Ultimate Performance' -FilePath $powerCfg -Arguments @('/duplicatescheme', $targetGuid) -TreatNonZeroAsWarning
                if (-not $result.Success) {
                    Write-Log "Não foi possível criar o plano Ultimate Performance. O script continuará sem alterar para esse plano." 'WARN'
                    return
                }

                $listAfter = Get-PowerSchemeListText
                $guids = [regex]::Matches($listAfter, '([a-fA-F0-9]{8}-[a-fA-F0-9]{4}-[a-fA-F0-9]{4}-[a-fA-F0-9]{4}-[a-fA-F0-9]{12})') |
                    ForEach-Object { $_.Groups[1].Value.ToLowerInvariant() }

                # Se houver múltiplos, tenta usar o último da lista.
                if ($guids.Count -gt 0) {
                    $targetGuid = $guids[-1]
                }
            }
            elseif ($ReportOnly) {
                Write-Log "[ReportOnly] Criaria plano Ultimate Performance se necessário."
                return
            }
        }
    }

    if (-not (Test-PowerSchemeExists -Guid $targetGuid)) {
        Write-Log "Plano $PlanName ($targetGuid) não apareceu em powercfg /list. Tentando ativar mesmo assim." 'WARN'
    }

    if ($ReportOnly) {
        Write-Log "[ReportOnly] Ativaria plano de energia $PlanName ($targetGuid)."
        return
    }

    if ($PSCmdlet.ShouldProcess("Power scheme $targetGuid", "powercfg /setactive")) {
        $result = Invoke-NativeCommandLogged -StepName "Ativar plano de energia $PlanName" -FilePath $powerCfg -Arguments @('/setactive', $targetGuid)
        if (-not $result.Success) {
            Write-Log "Falha ao ativar plano $PlanName. Talvez ele não exista nesta edição do Windows." 'WARN'
        }
    }
}

function Get-ManagedRegistrySnapshot {
    $snapshot = New-Object System.Collections.Generic.List[object]

    foreach ($entry in $script:ManagedRegistryValues) {
        $exists = $false
        $value = $null
        $kind = 'DWord'

        if (Test-Path -LiteralPath $entry.Path) {
            try {
                $item = Get-Item -LiteralPath $entry.Path -ErrorAction Stop
                $props = Get-ItemProperty -LiteralPath $entry.Path -ErrorAction Stop

                if ($props.PSObject.Properties.Name -contains $entry.Name) {
                    $exists = $true
                    $value = $props.$($entry.Name)

                    try {
                        $kind = [string]$item.GetValueKind($entry.Name)
                    }
                    catch {
                        $kind = 'DWord'
                    }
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
    $backup = [PSCustomObject]@{
        CreatedAt = Get-Date -Format 'yyyy-MM-dd HH:mm:ss'
        ComputerName = $env:COMPUTERNAME
        User = "$env:USERDOMAIN\$env:USERNAME"
        ActivePowerSchemeGuid = Get-ActivePowerSchemeGuid
        Registry = @(Get-ManagedRegistrySnapshot)
        Notes = 'Backup criado antes de aplicar 10-Gaming-Profile.ps1'
    }

    $backup | ConvertTo-Json -Depth 6 | Set-Content -LiteralPath $script:BackupJsonFile -Encoding UTF8
    Write-Log "Backup salvo em: $script:BackupJsonFile" 'OK'
}

function Set-RegistryDword {
    param(
        [Parameter(Mandatory = $true)]
        [string]$Path,

        [Parameter(Mandatory = $true)]
        [string]$Name,

        [Parameter(Mandatory = $true)]
        [int]$Value,

        [Parameter(Mandatory = $false)]
        [string]$Description = ''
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
        [Parameter(Mandatory = $true)]
        [string]$Path,

        [Parameter(Mandatory = $true)]
        [string]$Name
    )

    if (-not (Test-Path -LiteralPath $Path)) {
        return
    }

    $props = Get-ItemProperty -LiteralPath $Path -ErrorAction Stop
    if (-not ($props.PSObject.Properties.Name -contains $Name)) {
        return
    }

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

function Apply-GameRegistryProfile {
    if (-not $DisableGameMode) {
        $gameModeEntries = $script:ManagedRegistryValues | Where-Object {
            $_.Path -eq 'HKCU:\Software\Microsoft\GameBar' -and
            ($_.Name -eq 'AutoGameModeEnabled' -or $_.Name -eq 'AllowAutoGameMode')
        }

        foreach ($entry in $gameModeEntries) {
            Set-RegistryDword -Path $entry.Path -Name $entry.Name -Value $entry.DesiredValue -Description $entry.Description
        }
    }
    else {
        Write-Log "DisableGameMode ativo: Game Mode não será alterado." 'WARN'
    }

    if (-not $KeepGameDvrAndCaptures) {
        $captureEntries = $script:ManagedRegistryValues | Where-Object {
            -not ($_.Path -eq 'HKCU:\Software\Microsoft\GameBar')
        }

        foreach ($entry in $captureEntries) {
            Set-RegistryDword -Path $entry.Path -Name $entry.Name -Value $entry.DesiredValue -Description $entry.Description
        }
    }
    else {
        Write-Log "KeepGameDvrAndCaptures ativo: Game DVR/capturas não serão alterados." 'WARN'
    }
}

function Restore-FromBackup {
    param(
        [Parameter(Mandatory = $true)]
        [string]$BackupPath
    )

    if (-not (Test-Path -LiteralPath $BackupPath)) {
        throw "Backup JSON não encontrado: $BackupPath"
    }

    $backup = Get-Content -LiteralPath $BackupPath -Raw -Encoding UTF8 | ConvertFrom-Json

    Write-Log "Restaurando backup: $BackupPath"
    Write-Log "Criado em: $($backup.CreatedAt) | Computador: $($backup.ComputerName) | Usuário: $($backup.User)"

    if ($backup.ActivePowerSchemeGuid) {
        $powerCfg = Get-PowerCfgPath
        $guid = [string]$backup.ActivePowerSchemeGuid

        if ($ReportOnly) {
            Write-Log "[ReportOnly] Restauraria plano de energia ativo: $guid"
        }
        elseif ($PSCmdlet.ShouldProcess("Power scheme $guid", "Restore active scheme")) {
            Invoke-NativeCommandLogged -StepName 'Restaurar plano de energia ativo' -FilePath $powerCfg -Arguments @('/setactive', $guid) -TreatNonZeroAsWarning | Out-Null
        }
    }

    foreach ($item in $backup.Registry) {
        $path = [string]$item.Path
        $name = [string]$item.Name
        $exists = [bool]$item.Exists

        if ($exists) {
            $value = [int]$item.Value
            Set-RegistryDword -Path $path -Name $name -Value $value -Description 'Restaurado do backup'
        }
        else {
            Remove-RegistryValue -Path $path -Name $name
        }
    }

    Write-Log "Restauração concluída. Alguns ajustes podem exigir sair/entrar no usuário ou reiniciar." 'OK'
}

function Export-OverlayProcessReport {
    $rows = New-Object System.Collections.Generic.List[object]

    foreach ($name in $script:OverlayAuditProcessNames) {
        $processes = @(Get-Process -Name $name -ErrorAction SilentlyContinue)
        foreach ($process in $processes) {
            $category = if ($script:GameBarProcessNames -contains $process.ProcessName) {
                'XboxGameBar'
            }
            elseif ($script:ThirdPartyOverlayProcessNames -contains $process.ProcessName) {
                'ThirdPartyOverlayOrRecorder'
            }
            else {
                'PossibleLauncherOrOverlay'
            }

            $rows.Add([PSCustomObject]@{
                Timestamp = Get-Date -Format 'yyyy-MM-dd HH:mm:ss'
                Category = $category
                ProcessName = $process.ProcessName
                Id = $process.Id
                CPU = $process.CPU
                WorkingSetMB = [math]::Round(($process.WorkingSet64 / 1MB), 2)
                Path = try { $process.Path } catch { '' }
            })
        }
    }

    if ($rows.Count -eq 0) {
        [PSCustomObject]@{
            Timestamp = Get-Date -Format 'yyyy-MM-dd HH:mm:ss'
            Category = 'NoneDetected'
            ProcessName = ''
            Id = ''
            CPU = ''
            WorkingSetMB = ''
            Path = ''
        } | Export-Csv -LiteralPath $script:OverlayReportCsv -NoTypeInformation -Encoding UTF8
        Write-Log "Nenhum processo comum de overlay/launcher foi detectado."
    }
    else {
        $rows | Sort-Object Category, ProcessName, Id | Export-Csv -LiteralPath $script:OverlayReportCsv -NoTypeInformation -Encoding UTF8
        Write-Log "Relatório de overlays/processos salvo em: $script:OverlayReportCsv" 'OK'

        $summary = $rows | Group-Object Category | ForEach-Object { "$($_.Name)=$($_.Count)" }
        Write-Log "Resumo de processos detectados: $($summary -join ', ')"
    }
}

function Stop-ProcessesByNameList {
    param(
        [Parameter(Mandatory = $true)]
        [string[]]$Names,

        [Parameter(Mandatory = $true)]
        [string]$Reason
    )

    foreach ($name in $Names) {
        $processes = @(Get-Process -Name $name -ErrorAction SilentlyContinue)

        foreach ($process in $processes) {
            $target = "$($process.ProcessName) [$($process.Id)]"

            if ($ReportOnly) {
                Write-Log "[ReportOnly] Encerraria $target | $Reason"
                continue
            }

            if ($PSCmdlet.ShouldProcess($target, "Stop-Process | $Reason")) {
                try {
                    Stop-Process -Id $process.Id -Force -ErrorAction Stop
                    Write-Log "Processo encerrado: $target | $Reason" 'OK'
                }
                catch {
                    Write-Log "Falha ao encerrar $target: $($_.Exception.Message)" 'WARN'
                }
            }
        }
    }
}

function Test-IsReparsePoint {
    param(
        [Parameter(Mandatory = $true)]
        [System.IO.FileSystemInfo]$Item
    )

    return (($Item.Attributes -band [System.IO.FileAttributes]::ReparsePoint) -ne 0)
}

function Add-CleanupCsvRow {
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

    [PSCustomObject]@{
        Timestamp = Get-Date -Format 'yyyy-MM-dd HH:mm:ss'
        Category  = $Category
        Path      = $Path
        ItemType  = $ItemType
        Action    = $Action
        Bytes     = $Bytes
        Message   = $Message
    } | Export-Csv -LiteralPath $script:CleanupReportCsv -NoTypeInformation -Encoding UTF8 -Append
}

function Remove-CleanupCandidate {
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
        $script:CleanupStats.DirectoriesScanned++
    }
    else {
        $script:CleanupStats.FilesScanned++
        $script:CleanupStats.BytesCandidate += $bytes
    }

    if ($ReportOnly) {
        Add-CleanupCsvRow -Category $Category -Path $Item.FullName -ItemType $itemType -Action 'WouldDelete' -Bytes $bytes
        return
    }

    if ($PSCmdlet.ShouldProcess($Item.FullName, "Pre-game cleanup remove $itemType")) {
        try {
            Remove-Item -LiteralPath $Item.FullName -Force -Recurse:$Item.PSIsContainer -ErrorAction Stop

            if ($Item.PSIsContainer) {
                $script:CleanupStats.DirectoriesDeleted++
            }
            else {
                $script:CleanupStats.FilesDeleted++
                $script:CleanupStats.BytesFreed += $bytes
            }

            Add-CleanupCsvRow -Category $Category -Path $Item.FullName -ItemType $itemType -Action 'Deleted' -Bytes $bytes
        }
        catch {
            $script:CleanupStats.Failures++
            Add-CleanupCsvRow -Category $Category -Path $Item.FullName -ItemType $itemType -Action 'Failed' -Bytes $bytes -Message $_.Exception.Message
        }
    }
    else {
        $script:CleanupStats.Skipped++
        Add-CleanupCsvRow -Category $Category -Path $Item.FullName -ItemType $itemType -Action 'SkippedByWhatIfOrConfirm' -Bytes $bytes
    }
}

function Invoke-PreGameCleanupPath {
    param(
        [Parameter(Mandatory = $true)]
        [string]$Category,

        [Parameter(Mandatory = $true)]
        [string]$Path,

        [Parameter(Mandatory = $true)]
        [datetime]$OlderThan
    )

    if (-not (Test-Path -LiteralPath $Path)) {
        Write-Log "Caminho de limpeza não existe, pulando: $Path" 'WARN'
        return
    }

    Write-Log "Limpeza pré-jogo: $Category | $Path | mais antigos que $($OlderThan.ToString('yyyy-MM-dd HH:mm:ss'))"

    try {
        $items = @(Get-ChildItem -LiteralPath $Path -Force -Recurse -ErrorAction SilentlyContinue |
            Where-Object { -not (Test-IsReparsePoint -Item $_) })
    }
    catch {
        Write-Log "Falha ao enumerar $Path: $($_.Exception.Message)" 'WARN'
        $script:CleanupStats.Failures++
        return
    }

    $files = @($items | Where-Object {
        -not $_.PSIsContainer -and
        $_.LastWriteTime -lt $OlderThan
    })

    foreach ($file in $files) {
        Remove-CleanupCandidate -Item $file -Category $Category
    }

    $dirs = @($items |
        Where-Object {
            $_.PSIsContainer -and
            $_.LastWriteTime -lt $OlderThan
        } |
        Sort-Object FullName -Descending)

    foreach ($dir in $dirs) {
        try {
            $hasChildren = @(Get-ChildItem -LiteralPath $dir.FullName -Force -ErrorAction SilentlyContinue).Count -gt 0
            if (-not $hasChildren) {
                Remove-CleanupCandidate -Item $dir -Category $Category
            }
        }
        catch {
            $script:CleanupStats.Failures++
            Add-CleanupCsvRow -Category $Category -Path $dir.FullName -ItemType 'Directory' -Action 'Failed' -Message $_.Exception.Message
        }
    }
}

function Invoke-PreGameCleanup {
    if ($SkipPreGameCleanup) {
        Write-Log "SkipPreGameCleanup ativo: limpeza pré-jogo não será executada." 'WARN'
        return
    }

    if ($PreGameCleanupDaysOld -eq 0) {
        Write-Log "PreGameCleanupDaysOld=0: tentará limpar temporários criados hoje; espere mais falhas por arquivo em uso." 'WARN'
    }

    $cutoff = (Get-Date).AddDays(-$PreGameCleanupDaysOld)

    'Timestamp,Category,Path,ItemType,Action,Bytes,Message' | Set-Content -LiteralPath $script:CleanupReportCsv -Encoding UTF8

    $targets = @(
        [PSCustomObject]@{ Category = 'UserTemp-envTEMP'; Path = $env:TEMP },
        [PSCustomObject]@{ Category = 'UserTemp-envTMP';  Path = $env:TMP },
        [PSCustomObject]@{ Category = 'UserTemp-LocalAppData'; Path = (Join-Path $env:LOCALAPPDATA 'Temp') }
    ) | Where-Object {
        $_.Path -and $_.Path.Trim().Length -gt 0
    } | Sort-Object Path -Unique

    foreach ($target in $targets) {
        Invoke-PreGameCleanupPath -Category $target.Category -Path $target.Path -OlderThan $cutoff
    }

    if ($IncludeWindowsTemp) {
        if (-not (Test-IsAdministrator)) {
            Write-Log "IncludeWindowsTemp foi solicitado sem PowerShell como Administrador. Muitos arquivos serão ignorados por permissão." 'WARN'
        }

        Invoke-PreGameCleanupPath -Category 'WindowsTemp' -Path (Join-Path $env:SystemRoot 'Temp') -OlderThan $cutoff
    }

    Write-Log "Resumo limpeza pré-jogo:"
    Write-Log " Arquivos analisados: $($script:CleanupStats.FilesScanned)"
    Write-Log " Diretórios analisados: $($script:CleanupStats.DirectoriesScanned)"
    Write-Log " Candidatos a liberar: $(Format-ByteSize -Bytes $script:CleanupStats.BytesCandidate)"
    Write-Log " Arquivos removidos: $($script:CleanupStats.FilesDeleted)"
    Write-Log " Diretórios removidos: $($script:CleanupStats.DirectoriesDeleted)"
    Write-Log " Espaço liberado estimado: $(Format-ByteSize -Bytes $script:CleanupStats.BytesFreed)"
    Write-Log " Falhas: $($script:CleanupStats.Failures)"
    Write-Log " CSV de limpeza: $script:CleanupReportCsv"
}

try {
    if ([Environment]::OSVersion.Platform -ne [PlatformID]::Win32NT) {
        throw "Este script deve ser executado no Windows."
    }

    try {
        New-SafeDirectory -Path $LogRoot
    }
    catch {
        $fallbackRoot = Join-Path $env:LOCALAPPDATA 'WindowsOptimizer\Logs'
        New-SafeDirectory -Path $fallbackRoot
        $LogRoot = $fallbackRoot
    }

    $timestamp = Get-Date -Format 'yyyyMMdd-HHmmss'
    $script:ReportDirectory = Join-Path $LogRoot "10-Gaming-Profile-$timestamp"
    New-SafeDirectory -Path $script:ReportDirectory

    $script:LogFile = Join-Path $script:ReportDirectory '10-Gaming-Profile.log'
    $script:CommandOutputLog = Join-Path $script:ReportDirectory '10-Gaming-Profile-CommandOutput.log'
    $script:TranscriptPath = Join-Path $script:ReportDirectory '10-Gaming-Profile-Transcript.txt'
    $script:BackupJsonFile = Join-Path $script:ReportDirectory 'backup-before.json'
    $script:OverlayReportCsv = Join-Path $script:ReportDirectory 'overlay-process-report.csv'
    $script:CleanupReportCsv = Join-Path $script:ReportDirectory 'pre-game-cleanup-report.csv'

    New-Item -Path $script:LogFile -ItemType File -Force | Out-Null
    New-Item -Path $script:CommandOutputLog -ItemType File -Force | Out-Null

    try {
        Start-Transcript -Path $script:TranscriptPath -Force | Out-Null
        $transcriptStarted = $true
    }
    catch {
        # O log próprio continua funcionando mesmo se transcript falhar.
    }

    Write-Log "=== 10-Gaming-Profile iniciado ==="
    Write-Log "Computador: $env:COMPUTERNAME"
    Write-Log "Usuário: $env:USERDOMAIN\$env:USERNAME"
    Write-Log "Windows: $([Environment]::OSVersion.VersionString)"
    Write-Log "PowerShell: $($PSVersionTable.PSVersion)"
    Write-Log "Administrador: $(Test-IsAdministrator)"
    Write-Log "PowerPlan: $PowerPlan"
    Write-Log "KeepGameDvrAndCaptures: $KeepGameDvrAndCaptures | DisableGameMode: $DisableGameMode"
    Write-Log "StopGameBarProcesses: $StopGameBarProcesses | StopThirdPartyOverlayProcesses: $StopThirdPartyOverlayProcesses"
    Write-Log "SkipPreGameCleanup: $SkipPreGameCleanup | PreGameCleanupDaysOld: $PreGameCleanupDaysOld | IncludeWindowsTemp: $IncludeWindowsTemp"
    Write-Log "ReportOnly: $ReportOnly | WhatIfPreference: $WhatIfPreference"
    Write-Log "RestoreFromBackupJson: $RestoreFromBackupJson"
    Write-Log "Pasta de relatórios: $script:ReportDirectory"

    if ($StopThirdPartyOverlayProcesses) {
        Write-Log "StopThirdPartyOverlayProcesses ativado: isso pode encerrar apps que você abriu de propósito, como OBS, RTSS, Overwolf ou Medal." 'WARN'
    }

    if ($PowerPlan -eq 'UltimatePerformance') {
        Write-Log "UltimatePerformance pode aumentar consumo, temperatura e ruído. Em notebook, use com tomada e bom resfriamento." 'WARN'
    }

    if ($RestoreFromBackupJson) {
        Restore-FromBackup -BackupPath $RestoreFromBackupJson
        Write-Log "Pasta de relatórios: $script:ReportDirectory"
        exit 0
    }

    Save-Backup

    Write-Log "Plano de energia ativo antes: $(Get-ActivePowerSchemeGuid)"
    Set-GamingPowerPlan -PlanName $PowerPlan
    Write-Log "Plano de energia ativo depois: $(Get-ActivePowerSchemeGuid)"

    Apply-GameRegistryProfile

    Export-OverlayProcessReport

    if ($StopGameBarProcesses) {
        Stop-ProcessesByNameList -Names $script:GameBarProcessNames -Reason 'Encerrar Xbox Game Bar para sessão de jogo'
    }

    if ($StopThirdPartyOverlayProcesses) {
        Stop-ProcessesByNameList -Names $script:ThirdPartyOverlayProcessNames -Reason 'Encerrar overlay/gravador de terceiros para sessão de jogo'
    }

    Invoke-PreGameCleanup

    Write-Log "=== Resumo final ==="
    Write-Log "Backup para desfazer: $script:BackupJsonFile"
    Write-Log "Relatório de overlays: $script:OverlayReportCsv"
    if (-not $SkipPreGameCleanup) {
        Write-Log "Relatório de limpeza: $script:CleanupReportCsv"
    }
    Write-Log "Log principal: $script:LogFile"
    Write-Log "Command output: $script:CommandOutputLog"

    if (-not $KeepGameDvrAndCaptures) {
        Write-Log "Capturas/Game DVR foram desativados para o usuário atual. Use -RestoreFromBackupJson para desfazer ou rode novamente com -KeepGameDvrAndCaptures para não mexer nisso." 'WARN'
    }

    Write-Log "Algumas alterações de Game Bar/Game Mode podem exigir sair e entrar no usuário, reiniciar o Explorer ou reiniciar o Windows." 'WARN'
    Write-Log "Perfil gamer concluído." 'OK'
    exit 0
}
catch {
    if (-not $script:LogFile) {
        try {
            $fallbackRoot = Join-Path $env:LOCALAPPDATA 'WindowsOptimizer\Logs'
            New-SafeDirectory -Path $fallbackRoot
            $fallbackDir = Join-Path $fallbackRoot ("10-Gaming-Profile-ERROR-{0}" -f (Get-Date -Format 'yyyyMMdd-HHmmss'))
            New-SafeDirectory -Path $fallbackDir
            $script:LogFile = Join-Path $fallbackDir '10-Gaming-Profile-ERROR.log'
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
