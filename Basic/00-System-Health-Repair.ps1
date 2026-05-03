<# 
.SYNOPSIS
    01-System-Health-Repair.ps1

.DESCRIPTION
    Executa uma rotina conservadora de reparo do Windows:
      1. DISM /Online /Cleanup-Image /CheckHealth
      2. DISM /Online /Cleanup-Image /ScanHealth
      3. DISM /Online /Cleanup-Image /RestoreHealth
      4. SFC /scannow

    O script exige execução como Administrador, grava logs em ProgramData,
    não reinicia o computador automaticamente e aceita uma fonte opcional
    de reparo para o DISM.

.PARAMETER SourcePath
    Caminho opcional para fonte de reparo do Windows.
    Exemplos:
      - C:\Mount\Windows
      - Z:\sources\SxS
      - WIM:D:\sources\install.wim:6

.PARAMETER LimitAccess
    Impede o DISM de usar o Windows Update como fonte de reparo.
    Use isso apenas quando SourcePath for confiável e compatível com a versão/build do Windows.

.PARAMETER SkipScanHealth
    Pula o DISM /ScanHealth e executa CheckHealth, RestoreHealth e SFC.
    Útil quando você quer economizar tempo e já sabe que vai reparar.

.PARAMETER LogRoot
    Pasta raiz dos logs. Padrão: C:\ProgramData\WindowsOptimizer\Logs

.EXAMPLE
    .\01-System-Health-Repair.ps1

.EXAMPLE
    .\01-System-Health-Repair.ps1 -SourcePath "WIM:D:\sources\install.wim:6" -LimitAccess

.NOTES
    Risco: Médio
    Recomendação: criar ponto de restauração antes de executar.
#>

[CmdletBinding()]
param(
    [Parameter(Mandatory = $false)]
    [ValidateNotNullOrEmpty()]
    [string]$SourcePath,

    [Parameter(Mandatory = $false)]
    [switch]$LimitAccess,

    [Parameter(Mandatory = $false)]
    [switch]$SkipScanHealth,

    [Parameter(Mandatory = $false)]
    [ValidateNotNullOrEmpty()]
    [string]$LogRoot = "$env:ProgramData\WindowsOptimizer\Logs"
)

Set-StrictMode -Version 2.0
$ErrorActionPreference = 'Stop'

$script:LogFile = $null
$script:CommandOutputLog = $null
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

    Add-Content -LiteralPath $script:LogFile -Value $line -Encoding UTF8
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

        [Parameter(Mandatory = $true)]
        [string[]]$Arguments
    )

    $commandText = "$FilePath $($Arguments -join ' ')"
    Write-Log "Iniciando: $StepName"
    Write-Log "Comando: $commandText"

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

        if ($exitCode -eq 0 -or $exitCode -eq 3010) {
            Write-Log "$StepName concluído. Código de saída: $exitCode" 'OK'
            $success = $true
        }
        else {
            Write-Log "$StepName terminou com possível erro. Código de saída: $exitCode" 'ERROR'
            $success = $false
        }

        return [PSCustomObject]@{
            StepName = $StepName
            Command  = $commandText
            ExitCode = $exitCode
            Success  = $success
        }
    }
    catch {
        Write-Log "$StepName falhou: $($_.Exception.Message)" 'ERROR'
        return [PSCustomObject]@{
            StepName = $StepName
            Command  = $commandText
            ExitCode = -1
            Success  = $false
        }
    }
}

function Test-PendingReboot {
    $checks = @(
        'HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Component Based Servicing\RebootPending',
        'HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\WindowsUpdate\Auto Update\RebootRequired',
        'HKLM:\SYSTEM\CurrentControlSet\Control\Session Manager'
    )

    $pending = $false

    if (Test-Path -LiteralPath $checks[0]) { $pending = $true }
    if (Test-Path -LiteralPath $checks[1]) { $pending = $true }

    try {
        $sessionManager = Get-ItemProperty -LiteralPath $checks[2] -Name PendingFileRenameOperations -ErrorAction SilentlyContinue
        if ($null -ne $sessionManager.PendingFileRenameOperations) {
            $pending = $true
        }
    }
    catch {
        # Sem ação: ausência da chave/valor não é erro crítico.
    }

    return $pending
}

function Assert-CommandExists {
    param(
        [Parameter(Mandatory = $true)]
        [string]$CommandName
    )

    $command = Get-Command $CommandName -ErrorAction SilentlyContinue
    if ($null -eq $command) {
        throw "Comando obrigatório não encontrado: $CommandName"
    }

    return $command.Source
}

try {
    if ([Environment]::OSVersion.Platform -ne [PlatformID]::Win32NT) {
        throw "Este script deve ser executado no Windows."
    }

    if (-not (Test-IsAdministrator)) {
        throw "Execute este script como Administrador. Clique com o botão direito no PowerShell e escolha 'Executar como administrador'."
    }

    $timestamp = Get-Date -Format 'yyyyMMdd-HHmmss'
    New-SafeDirectory -Path $LogRoot

    $script:LogFile = Join-Path $LogRoot "01-System-Health-Repair-$timestamp.log"
    $script:CommandOutputLog = Join-Path $LogRoot "01-System-Health-Repair-CommandOutput-$timestamp.log"
    $transcriptPath = Join-Path $LogRoot "01-System-Health-Repair-Transcript-$timestamp.txt"

    New-Item -Path $script:LogFile -ItemType File -Force | Out-Null
    New-Item -Path $script:CommandOutputLog -ItemType File -Force | Out-Null

    try {
        Start-Transcript -Path $transcriptPath -Force | Out-Null
        $transcriptStarted = $true
    }
    catch {
        # O log próprio continua funcionando mesmo que Start-Transcript falhe.
    }

    Write-Log "=== 01-System-Health-Repair iniciado ==="
    Write-Log "Computador: $env:COMPUTERNAME"
    Write-Log "Usuário: $env:USERDOMAIN\$env:USERNAME"
    Write-Log "Windows: $([Environment]::OSVersion.VersionString)"
    Write-Log "PowerShell: $($PSVersionTable.PSVersion)"
    Write-Log "Log principal: $script:LogFile"
    Write-Log "Log dos comandos: $script:CommandOutputLog"
    if ($transcriptStarted) {
        Write-Log "Transcript: $transcriptPath"
    }

    if (Test-PendingReboot) {
        Write-Log "Há sinais de reinicialização pendente antes do reparo. O ideal é reiniciar antes e rodar novamente se possível." 'WARN'
    }

    $dismPath = Assert-CommandExists -CommandName 'dism.exe'
    $sfcPath = Assert-CommandExists -CommandName 'sfc.exe'

    $results = New-Object System.Collections.Generic.List[object]

    $results.Add((Invoke-NativeCommandLogged `
        -StepName 'DISM CheckHealth' `
        -FilePath $dismPath `
        -Arguments @('/Online', '/Cleanup-Image', '/CheckHealth')))

    if (-not $SkipScanHealth) {
        $results.Add((Invoke-NativeCommandLogged `
            -StepName 'DISM ScanHealth' `
            -FilePath $dismPath `
            -Arguments @('/Online', '/Cleanup-Image', '/ScanHealth')))
    }
    else {
        Write-Log "DISM ScanHealth pulado por parâmetro -SkipScanHealth." 'WARN'
    }

    $restoreArgs = @('/Online', '/Cleanup-Image', '/RestoreHealth')

    if ($SourcePath) {
        $restoreArgs += "/Source:$SourcePath"
        Write-Log "Fonte de reparo informada: $SourcePath"

        if ($LimitAccess) {
            $restoreArgs += '/LimitAccess'
            Write-Log "LimitAccess ativado: o DISM não tentará usar o Windows Update como fonte de reparo." 'WARN'
        }
    }
    elseif ($LimitAccess) {
        Write-Log "O parâmetro -LimitAccess foi informado sem -SourcePath. Isso pode fazer o RestoreHealth falhar por falta de fonte de reparo." 'WARN'
        $restoreArgs += '/LimitAccess'
    }

    $results.Add((Invoke-NativeCommandLogged `
        -StepName 'DISM RestoreHealth' `
        -FilePath $dismPath `
        -Arguments $restoreArgs))

    $results.Add((Invoke-NativeCommandLogged `
        -StepName 'SFC Scannow' `
        -FilePath $sfcPath `
        -Arguments @('/scannow')))

    Write-Log "Resumo:"
    foreach ($result in $results) {
        $status = if ($result.Success) { 'OK' } else { 'FALHOU' }
        Write-Log (" - {0}: {1} | ExitCode={2}" -f $result.StepName, $status, $result.ExitCode)
    }

    if (Test-PendingReboot) {
        Write-Log "Reinicialização recomendada após a execução. O script não reiniciou o computador automaticamente." 'WARN'
    }
    else {
        Write-Log "Nenhum sinal simples de reinicialização pendente foi detectado após a execução." 'OK'
    }

    $failed = $results | Where-Object { -not $_.Success }

    if ($failed.Count -gt 0) {
        Write-Log "Rotina concluída com falhas. Confira o log dos comandos e o CBS.log se o SFC reportar arquivos não reparados." 'ERROR'
        Write-Log "CBS.log padrão: C:\Windows\Logs\CBS\CBS.log"
        Write-Log "DISM.log padrão: C:\Windows\Logs\DISM\dism.log"
        exit 1
    }

    Write-Log "Rotina concluída com sucesso." 'OK'
    exit 0
}
catch {
    if (-not $script:LogFile) {
        $fallbackRoot = "$env:ProgramData\WindowsOptimizer\Logs"
        New-SafeDirectory -Path $fallbackRoot
        $script:LogFile = Join-Path $fallbackRoot ("01-System-Health-Repair-ERROR-{0}.log" -f (Get-Date -Format 'yyyyMMdd-HHmmss'))
        New-Item -Path $script:LogFile -ItemType File -Force | Out-Null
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
