#requires -Version 5.1
<#
.SYNOPSIS
  Configura Windows 11 para usar duas redes ao mesmo tempo:
  - rede principal/internet: 192.168.1.x
  - rede interna/casa:      192.168.50.x

.DESCRIPTION
  O script faz quatro coisas:
  1. Desativa a politica do Windows Connection Manager que pode impedir conexoes simultaneas.
  2. Tenta desativar opcoes de driver tipo "Disable Upon Wired Connect" / "LAN-WLAN Switching", quando existirem.
  3. Define metrica menor para a rede de internet e metrica maior para a rede interna.
  4. Faz a rede interna ignorar rotas padrao recebidas por DHCP, mantendo acesso aos IPs 192.168.50.x.

.NOTES
  Execute em PowerShell como Administrador.

  Importante:
  - Se a BIOS/UEFI tiver uma opcao de LAN/WLAN switching forçando o desligamento,
    nenhum script universal de Windows consegue garantir a correcao. Nesse caso,
    desative essa opcao manualmente na BIOS/UEFI.
  - O script nao muda seu IP para estatico por padrao.
  - Use -ReportOnly primeiro se quiser apenas ver o que seria feito.

.EXAMPLE
  .\DualNetworkFix.ps1 -ReportOnly

.EXAMPLE
  .\DualNetworkFix.ps1 -InternetAlias "Wi-Fi" -HomeAlias "Ethernet" -RestartAdapters

.EXAMPLE
  .\DualNetworkFix.ps1 -InternetIPv4Prefix "192.168.1." -HomeIPv4Prefix "192.168.50." -RestartAdapters
#>

[CmdletBinding()]
param(
    [string]$InternetAlias = "",
    [string]$HomeAlias = "",

    [string]$InternetIPv4Prefix = "192.168.1.",
    [string]$HomeIPv4Prefix = "192.168.50.",

    [ValidateRange(1, 9999)]
    [int]$InternetMetric = 10,

    [ValidateRange(1, 9999)]
    [int]$HomeMetric = 500,

    [switch]$SkipAdvancedDriverTweaks,
    [switch]$SkipPowerManagementTweaks,
    [switch]$RestartAdapters,
    [switch]$ReportOnly
)

Set-StrictMode -Version 2.0
$ErrorActionPreference = "Stop"

$script:LogDir = Join-Path $env:ProgramData "DualNetworkFix"
$script:LogFile = Join-Path $script:LogDir ("DualNetworkFix-{0}.log" -f (Get-Date -Format "yyyyMMdd-HHmmss"))

function Write-Log {
    param(
        [Parameter(Mandatory = $true)]
        [string]$Message,

        [ValidateSet("INFO", "OK", "WARN", "ERROR", "DRY")]
        [string]$Level = "INFO"
    )

    if (-not (Test-Path $script:LogDir)) {
        New-Item -Path $script:LogDir -ItemType Directory -Force | Out-Null
    }

    $line = "{0} [{1}] {2}" -f (Get-Date -Format "s"), $Level, $Message
    Add-Content -Path $script:LogFile -Value $line -Encoding UTF8

    $color = switch ($Level) {
        "OK"    { "Green" }
        "WARN"  { "Yellow" }
        "ERROR" { "Red" }
        "DRY"   { "Cyan" }
        default { "White" }
    }

    Write-Host $line -ForegroundColor $color
}

function Assert-Administrator {
    $identity = [Security.Principal.WindowsIdentity]::GetCurrent()
    $principal = New-Object Security.Principal.WindowsPrincipal($identity)
    $isAdmin = $principal.IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)

    if (-not $isAdmin) {
        throw "Execute este script em um PowerShell aberto como Administrador."
    }
}

function Normalize-IPv4Prefix {
    param([Parameter(Mandatory = $true)][string]$Prefix)

    $p = $Prefix.Trim()
    $p = $p.TrimEnd("*")
    if (-not $p.EndsWith(".")) {
        $p = $p + "."
    }
    return $p
}

function Show-AdapterHelp {
    Write-Host ""
    Write-Host "Adaptadores fisicos encontrados:" -ForegroundColor Cyan
    try {
        Get-NetAdapter -Physical -ErrorAction Stop |
            Sort-Object Name |
            Select-Object Name, Status, ifIndex, InterfaceDescription, MacAddress |
            Format-Table -AutoSize
    }
    catch {
        Write-Log "Nao consegui listar adaptadores fisicos: $($_.Exception.Message)" "WARN"
    }

    Write-Host ""
    Write-Host "Dica: use os nomes da coluna 'Name' assim:" -ForegroundColor Cyan
    Write-Host '.\DualNetworkFix.ps1 -InternetAlias "Wi-Fi" -HomeAlias "Ethernet" -RestartAdapters'
    Write-Host ""
}

function Resolve-Adapter {
    param(
        [string]$Alias,
        [string]$IPv4Prefix,
        [string]$Role
    )

    if (-not [string]::IsNullOrWhiteSpace($Alias)) {
        try {
            $adapter = Get-NetAdapter -Name $Alias -ErrorAction Stop
            Write-Log "$Role encontrado por alias: $($adapter.Name) / ifIndex $($adapter.ifIndex)" "OK"
            return $adapter
        }
        catch {
            throw "Nao encontrei o adaptador '$Alias' para '$Role'. Rode Get-NetAdapter e confira o nome exato."
        }
    }

    $normalizedPrefix = Normalize-IPv4Prefix -Prefix $IPv4Prefix
    $pattern = "$normalizedPrefix*"

    $ips = @(Get-NetIPAddress -AddressFamily IPv4 -ErrorAction SilentlyContinue |
        Where-Object {
            $_.IPAddress -like $pattern -and
            $_.InterfaceAlias -notmatch "Loopback" -and
            $_.IPAddress -notmatch "^169\.254\."
        })

    $aliases = @($ips | Select-Object -ExpandProperty InterfaceAlias -Unique)

    if ($aliases.Count -eq 1) {
        $adapter = Get-NetAdapter -Name $aliases[0] -ErrorAction Stop
        Write-Log "$Role detectado por IP $pattern: $($adapter.Name) / ifIndex $($adapter.ifIndex)" "OK"
        return $adapter
    }

    if ($aliases.Count -gt 1) {
        throw "Mais de um adaptador bate com $pattern para '$Role': $($aliases -join ', '). Passe -InternetAlias e -HomeAlias manualmente."
    }

    throw "Nao consegui detectar o adaptador '$Role' pela faixa $pattern. Passe -InternetAlias e -HomeAlias manualmente."
}

function Invoke-Change {
    param(
        [Parameter(Mandatory = $true)][string]$Target,
        [Parameter(Mandatory = $true)][string]$Action,
        [Parameter(Mandatory = $true)][scriptblock]$Script
    )

    if ($ReportOnly) {
        Write-Log "$Action -> $Target" "DRY"
        return
    }

    try {
        & $Script
        Write-Log "$Action -> $Target" "OK"
    }
    catch {
        Write-Log "$Action falhou em '$Target': $($_.Exception.Message)" "WARN"
    }
}

function Set-RegistryDword {
    param(
        [Parameter(Mandatory = $true)][string]$Path,
        [Parameter(Mandatory = $true)][string]$Name,
        [Parameter(Mandatory = $true)][int]$Value
    )

    Invoke-Change -Target "$Path\$Name" -Action "Definir DWORD $Name=$Value" -Script {
        if (-not (Test-Path $Path)) {
            New-Item -Path $Path -Force | Out-Null
        }

        New-ItemProperty -Path $Path -Name $Name -PropertyType DWord -Value $Value -Force | Out-Null
    }
}

function Set-WindowsConnectionManagerPolicy {
    $policyPath = "HKLM:\SOFTWARE\Policies\Microsoft\Windows\WcmSvc\GroupPolicy"

    # 0 = permite conexoes simultaneas.
    Set-RegistryDword -Path $policyPath -Name "fMinimizeConnections" -Value 0

    # 0 = nao bloquear conexoes simultaneas entre rede de dominio e rede nao-dominio.
    Set-RegistryDword -Path $policyPath -Name "fBlockNonDomain" -Value 0

    # 0 = evita soft-disconnect via politica quando presente.
    Set-RegistryDword -Path $policyPath -Name "fSoftDisconnectConnections" -Value 0

    Invoke-Change -Target "Politicas de computador" -Action "Executar gpupdate /target:computer /force" -Script {
        $p = Start-Process -FilePath "gpupdate.exe" -ArgumentList "/target:computer", "/force" -Wait -PassThru -WindowStyle Hidden
        if ($p.ExitCode -ne 0) {
            throw "gpupdate terminou com ExitCode $($p.ExitCode)"
        }
    }
}

function Enable-AdapterIfDisabled {
    param([Parameter(Mandatory = $true)]$Adapter)

    $current = Get-NetAdapter -Name $Adapter.Name -ErrorAction Stop
    if ($current.Status -eq "Disabled") {
        Invoke-Change -Target $Adapter.Name -Action "Habilitar adaptador" -Script {
            Enable-NetAdapter -Name $Adapter.Name -Confirm:$false -ErrorAction Stop
        }
    }
    else {
        Write-Log "Adaptador ja nao esta desabilitado: $($Adapter.Name) / status atual: $($current.Status)" "INFO"
    }
}

function Set-InterfaceBehavior {
    param(
        [Parameter(Mandatory = $true)]$Adapter,
        [Parameter(Mandatory = $true)][int]$Metric,
        [Parameter(Mandatory = $true)][ValidateSet("Enabled", "Disabled")][string]$IgnoreDefaultRoutes,
        [Parameter(Mandatory = $true)][string]$Role
    )

    foreach ($family in @("IPv4", "IPv6")) {
        $ipIf = Get-NetIPInterface -InterfaceIndex $Adapter.ifIndex -AddressFamily $family -ErrorAction SilentlyContinue
        if ($null -eq $ipIf) {
            Write-Log "$Role/$family nao tem interface IP ativa em $($Adapter.Name); ignorando." "WARN"
            continue
        }

        Invoke-Change -Target "$Role/$family em $($Adapter.Name)" -Action "Metric=$Metric; AutomaticMetric=Disabled; IgnoreDefaultRoutes=$IgnoreDefaultRoutes" -Script {
            Set-NetIPInterface `
                -InterfaceIndex $Adapter.ifIndex `
                -AddressFamily $family `
                -AutomaticMetric Disabled `
                -InterfaceMetric $Metric `
                -IgnoreDefaultRoutes $IgnoreDefaultRoutes `
                -ErrorAction Stop
        }
    }
}

function Remove-DefaultRoutesFromAdapter {
    param([Parameter(Mandatory = $true)]$Adapter)

    $targets = @(
        @{ Family = "IPv4"; Prefix = "0.0.0.0/0" },
        @{ Family = "IPv6"; Prefix = "::/0" }
    )

    foreach ($target in $targets) {
        $routes = @(Get-NetRoute `
            -InterfaceIndex $Adapter.ifIndex `
            -AddressFamily $target.Family `
            -DestinationPrefix $target.Prefix `
            -ErrorAction SilentlyContinue)

        if ($routes.Count -eq 0) {
            Write-Log "Nenhuma rota padrao $($target.Prefix) encontrada em $($Adapter.Name)." "INFO"
            continue
        }

        foreach ($route in $routes) {
            $desc = "$($route.DestinationPrefix) via $($route.NextHop), metric $($route.RouteMetric), store $($route.PolicyStore)"
            Invoke-Change -Target "$($Adapter.Name): $desc" -Action "Remover rota padrao da rede interna" -Script {
                Remove-NetRoute -InputObject $route -Confirm:$false -ErrorAction Stop
            }
        }
    }
}

function Disable-AdapterPowerSaving {
    param([Parameter(Mandatory = $true)]$Adapter)

    if ($SkipPowerManagementTweaks) {
        Write-Log "Pulando ajustes de energia por parametro -SkipPowerManagementTweaks." "INFO"
        return
    }

    try {
        $pm = Get-NetAdapterPowerManagement -Name $Adapter.Name -ErrorAction Stop

        $changed = $false

        if ($pm.PSObject.Properties.Name -contains "AllowComputerToTurnOffDevice") {
            if ($pm.AllowComputerToTurnOffDevice -ne "Unsupported" -and $pm.AllowComputerToTurnOffDevice -ne "Disabled") {
                $pm.AllowComputerToTurnOffDevice = "Disabled"
                $changed = $true
            }
        }

        if ($changed) {
            Invoke-Change -Target $Adapter.Name -Action "Desativar economia de energia do adaptador" -Script {
                $pm | Set-NetAdapterPowerManagement -ErrorAction Stop
            }
        }
        else {
            Write-Log "Sem ajuste de energia aplicavel em $($Adapter.Name)." "INFO"
        }
    }
    catch {
        Write-Log "Nao consegui ajustar energia em $($Adapter.Name): $($_.Exception.Message)" "WARN"
    }
}

function Disable-DriverAutoSwitching {
    param([Parameter(Mandatory = $true)]$Adapter)

    if ($SkipAdvancedDriverTweaks) {
        Write-Log "Pulando ajustes avancados de driver por parametro -SkipAdvancedDriverTweaks." "INFO"
        return
    }

    $regex = "(?i)(disable\s+upon\s+wired|lan\s*/?\s*wlan|wlan\s*/?\s*lan|wireless.*auto.*disable|auto.*disable.*wlan|wlan.*auto.*switch|wireless.*radio.*control|wired.*wireless.*switch|auto.*switch.*wlan|auto.*switch.*lan)"

    try {
        $props = @(Get-NetAdapterAdvancedProperty -Name $Adapter.Name -AllProperties -ErrorAction Stop |
            Where-Object {
                ($_.DisplayName -match $regex) -or
                ($_.RegistryKeyword -match $regex)
            })

        if ($props.Count -eq 0) {
            Write-Log "Nenhuma propriedade de auto-switching encontrada em $($Adapter.Name)." "INFO"
            return
        }

        foreach ($prop in $props) {
            $propName = $prop.DisplayName
            if ([string]::IsNullOrWhiteSpace($propName)) {
                $propName = $prop.RegistryKeyword
            }

            if ($ReportOnly) {
                Write-Log "Encontrada propriedade possivel de auto-switching em $($Adapter.Name): $propName = $($prop.DisplayValue)" "DRY"
                continue
            }

            $success = $false
            $lastError = ""

            foreach ($candidate in @("Disabled", "Disable", "Off", "0", "No")) {
                try {
                    if (-not [string]::IsNullOrWhiteSpace($prop.DisplayName)) {
                        Set-NetAdapterAdvancedProperty `
                            -Name $Adapter.Name `
                            -DisplayName $prop.DisplayName `
                            -DisplayValue $candidate `
                            -NoRestart `
                            -ErrorAction Stop

                        Write-Log "Propriedade '$propName' em $($Adapter.Name) definida como '$candidate'." "OK"
                        $success = $true
                        break
                    }
                }
                catch {
                    $lastError = $_.Exception.Message
                }
            }

            if (-not $success -and -not [string]::IsNullOrWhiteSpace($prop.RegistryKeyword)) {
                foreach ($candidate in @("0", "False", "Disabled")) {
                    try {
                        Set-NetAdapterAdvancedProperty `
                            -Name $Adapter.Name `
                            -RegistryKeyword $prop.RegistryKeyword `
                            -RegistryValue $candidate `
                            -NoRestart `
                            -ErrorAction Stop

                        Write-Log "Registro '$($prop.RegistryKeyword)' em $($Adapter.Name) definido como '$candidate'." "OK"
                        $success = $true
                        break
                    }
                    catch {
                        $lastError = $_.Exception.Message
                    }
                }
            }

            if (-not $success) {
                Write-Log "Nao consegui alterar '$propName' em $($Adapter.Name). Ultimo erro: $lastError" "WARN"
            }
        }
    }
    catch {
        Write-Log "Nao consegui ler propriedades avancadas em $($Adapter.Name): $($_.Exception.Message)" "WARN"
    }
}

function Restart-TargetAdapters {
    param(
        [Parameter(Mandatory = $true)]$InternetAdapter,
        [Parameter(Mandatory = $true)]$HomeAdapter
    )

    if (-not $RestartAdapters) {
        Write-Log "Nao reiniciei adaptadores. Use -RestartAdapters para aplicar ajustes de driver imediatamente." "INFO"
        return
    }

    foreach ($adapter in @($HomeAdapter, $InternetAdapter)) {
        Invoke-Change -Target $adapter.Name -Action "Reiniciar adaptador" -Script {
            Restart-NetAdapter -Name $adapter.Name -Confirm:$false -ErrorAction Stop
            Start-Sleep -Seconds 3
        }
    }
}

function Show-FinalReport {
    param(
        [Parameter(Mandatory = $true)]$InternetAdapter,
        [Parameter(Mandatory = $true)]$HomeAdapter
    )

    Write-Host ""
    Write-Host "=== RESUMO DOS ADAPTADORES ===" -ForegroundColor Cyan
    Get-NetAdapter -Name @($InternetAdapter.Name, $HomeAdapter.Name) -ErrorAction SilentlyContinue |
        Select-Object Name, Status, ifIndex, LinkSpeed, InterfaceDescription |
        Format-Table -AutoSize

    Write-Host ""
    Write-Host "=== INTERFACES IP ===" -ForegroundColor Cyan
    Get-NetIPInterface -InterfaceIndex @($InternetAdapter.ifIndex, $HomeAdapter.ifIndex) -ErrorAction SilentlyContinue |
        Sort-Object InterfaceAlias, AddressFamily |
        Select-Object InterfaceAlias, AddressFamily, InterfaceMetric, AutomaticMetric, IgnoreDefaultRoutes, ConnectionState |
        Format-Table -AutoSize

    Write-Host ""
    Write-Host "=== ROTAS PADRAO IPv4 ===" -ForegroundColor Cyan
    $v4Routes = @(Get-NetRoute -AddressFamily IPv4 -DestinationPrefix "0.0.0.0/0" -ErrorAction SilentlyContinue |
        Sort-Object InterfaceMetric, RouteMetric |
        Select-Object InterfaceAlias, InterfaceIndex, NextHop, RouteMetric, InterfaceMetric, PolicyStore)

    if ($v4Routes.Count -gt 0) {
        $v4Routes | Format-Table -AutoSize
    }
    else {
        Write-Host "Nenhuma rota padrao IPv4 encontrada." -ForegroundColor Yellow
    }

    Write-Host ""
    Write-Host "=== ROTAS PADRAO IPv6 ===" -ForegroundColor Cyan
    $v6Routes = @(Get-NetRoute -AddressFamily IPv6 -DestinationPrefix "::/0" -ErrorAction SilentlyContinue |
        Sort-Object InterfaceMetric, RouteMetric |
        Select-Object InterfaceAlias, InterfaceIndex, NextHop, RouteMetric, InterfaceMetric, PolicyStore)

    if ($v6Routes.Count -gt 0) {
        $v6Routes | Format-Table -AutoSize
    }
    else {
        Write-Host "Nenhuma rota padrao IPv6 encontrada." -ForegroundColor Yellow
    }

    $badHomeV4 = @($v4Routes | Where-Object { $_.InterfaceIndex -eq $HomeAdapter.ifIndex })
    $badHomeV6 = @($v6Routes | Where-Object { $_.InterfaceIndex -eq $HomeAdapter.ifIndex })

    Write-Host ""
    if ($badHomeV4.Count -eq 0 -and $badHomeV6.Count -eq 0) {
        Write-Host "OK: a rede interna nao tem rota padrao. Internet deve sair pela rede principal." -ForegroundColor Green
    }
    else {
        Write-Host "ATENCAO: ainda existe rota padrao pela rede interna. Veja as rotas acima." -ForegroundColor Yellow
    }

    Write-Host ""
    Write-Host "Log salvo em: $script:LogFile" -ForegroundColor Cyan
}

try {
    Write-Log "Iniciando DualNetworkFix.ps1" "INFO"
    Assert-Administrator

    $internet = Resolve-Adapter -Alias $InternetAlias -IPv4Prefix $InternetIPv4Prefix -Role "Internet/principal"
    $home = Resolve-Adapter -Alias $HomeAlias -IPv4Prefix $HomeIPv4Prefix -Role "Rede interna/casa"

    if ($internet.ifIndex -eq $home.ifIndex) {
        throw "O mesmo adaptador foi detectado para internet e rede interna. Isso nao faz sentido para duas redes independentes."
    }

    Write-Log "Internet/principal: $($internet.Name), ifIndex $($internet.ifIndex), prefixo $InternetIPv4Prefix" "INFO"
    Write-Log "Rede interna/casa: $($home.Name), ifIndex $($home.ifIndex), prefixo $HomeIPv4Prefix" "INFO"

    Set-WindowsConnectionManagerPolicy

    Enable-AdapterIfDisabled -Adapter $internet
    Enable-AdapterIfDisabled -Adapter $home

    Disable-DriverAutoSwitching -Adapter $internet
    Disable-DriverAutoSwitching -Adapter $home

    Disable-AdapterPowerSaving -Adapter $internet
    Disable-AdapterPowerSaving -Adapter $home

    Set-InterfaceBehavior -Adapter $internet -Metric $InternetMetric -IgnoreDefaultRoutes "Disabled" -Role "Internet/principal"
    Set-InterfaceBehavior -Adapter $home -Metric $HomeMetric -IgnoreDefaultRoutes "Enabled" -Role "Rede interna/casa"

    Remove-DefaultRoutesFromAdapter -Adapter $home

    Restart-TargetAdapters -InternetAdapter $internet -HomeAdapter $home

    Show-FinalReport -InternetAdapter $internet -HomeAdapter $home

    Write-Log "Concluido." "OK"
}
catch {
    Write-Log $_.Exception.Message "ERROR"
    Show-AdapterHelp
    Write-Host "Falha. Veja o log em: $script:LogFile" -ForegroundColor Red
    exit 1
}
