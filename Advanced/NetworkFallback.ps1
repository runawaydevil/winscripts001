<#
.SYNOPSIS
  Configura prioridade de rede no Windows para usar Ethernet como principal e Wi-Fi como fallback.

.DESCRIPTION
  Seguro por padrao:
  - Nao altera nada sem o parametro -Apply.
  - Nao mexe em IP, DHCP, DNS, gateway, firewall ou no estado dos adaptadores.
  - So altera AutomaticMetric e InterfaceMetric das interfaces escolhidas.
  - Cria backup em C:\ProgramData\NetworkFallbackMetrics antes de aplicar mudancas.
  - Aborta se encontrar ambiguidade, por exemplo mais de um Ethernet ou mais de um Wi-Fi plausivel.

.EXAMPLES
  .\Set-NetworkFallback.ps1

  Simula a deteccao e mostra o que seria alterado.

.EXAMPLES
  .\Set-NetworkFallback.ps1 -Apply

  Aplica Ethernet=10 e Wi-Fi=50 em IPv4 e IPv6.

.EXAMPLES
  .\Set-NetworkFallback.ps1 -EthernetAlias "Ethernet" -WifiAlias "Wi-Fi" -Apply

  Aplica usando aliases especificos.

.EXAMPLES
  .\Set-NetworkFallback.ps1 -RestoreAutomatic -Apply

  Volta Ethernet e Wi-Fi detectados para metrica automatica do Windows.

.EXAMPLES
  .\Set-NetworkFallback.ps1 -RestoreLatestBackup -Apply

  Restaura o ultimo backup salvo por este script neste computador.
#>

[CmdletBinding()]
param(
    [string]$EthernetAlias,
    [string]$WifiAlias,

    [ValidateRange(1,9999)]
    [int]$EthernetMetric = 10,

    [ValidateRange(1,9999)]
    [int]$WifiMetric = 50,

    [switch]$IPv4Only,
    [switch]$RestoreAutomatic,
    [switch]$RestoreLatestBackup,
    [switch]$ListOnly,
    [switch]$Apply
)

Set-StrictMode -Version 2.0
$ErrorActionPreference = 'Stop'

$BackupRoot = Join-Path $env:ProgramData 'NetworkFallbackMetrics'
$Families = if ($IPv4Only) { @('IPv4') } else { @('IPv4', 'IPv6') }

function Write-Info {
    param([string]$Message)
    Write-Host "[INFO] $Message" -ForegroundColor Cyan
}

function Write-Ok {
    param([string]$Message)
    Write-Host "[OK] $Message" -ForegroundColor Green
}

function Write-Dry {
    param([string]$Message)
    Write-Host "[DRY-RUN] $Message" -ForegroundColor Yellow
}

function Stop-Safe {
    param([string]$Message)
    throw "[ABORTADO] $Message"
}

function Test-IsAdmin {
    $identity = [Security.Principal.WindowsIdentity]::GetCurrent()
    $principal = New-Object Security.Principal.WindowsPrincipal($identity)
    return $principal.IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)
}

function Assert-Admin {
    if (-not (Test-IsAdmin)) {
        Stop-Safe "Execute o PowerShell como Administrador para aplicar mudancas. Sem -Apply, o script apenas simula."
    }
}

function Get-AdapterText {
    param([Parameter(Mandatory=$true)]$Adapter)

    $parts = New-Object System.Collections.Generic.List[string]
    foreach ($prop in @('Name', 'InterfaceDescription', 'MediaType', 'NdisPhysicalMedium', 'PhysicalMediaType', 'Status')) {
        if ($Adapter.PSObject.Properties[$prop]) {
            $value = [string]$Adapter.$prop
            if (-not [string]::IsNullOrWhiteSpace($value)) {
                $parts.Add($value)
            }
        }
    }
    return ($parts -join ' ')
}

function Test-IsWifiAdapter {
    param([Parameter(Mandatory=$true)]$Adapter)

    $text = Get-AdapterText -Adapter $Adapter
    return ($text -match '(?i)(\bWi[- ]?Fi\b|Wireless|WLAN|802\.11|Native\s*802_11|WirelessLan)')
}

function Test-IsUnsafeOrVirtualAdapter {
    param([Parameter(Mandatory=$true)]$Adapter)

    $text = Get-AdapterText -Adapter $Adapter

    # Evita tocar em adaptadores virtuais, VPN, Bluetooth PAN, celular/WWAN e similares.
    return ($text -match '(?i)(vEthernet|Hyper-V|Virtual|VMware|VirtualBox|Loopback|VPN|WireGuard|Tailscale|TAP|Wintun|OpenVPN|Fortinet|Cisco|AnyConnect|ZeroTier|Npcap|Docker|Bluetooth|Cellular|WWAN|Mobile Broadband|LTE|5G)')
}

function Get-AllCandidateAdapters {
    $adapters = @(Get-NetAdapter -ErrorAction Stop | Where-Object {
        $_.Status -ne 'Disabled' -and -not (Test-IsUnsafeOrVirtualAdapter -Adapter $_)
    })

    return $adapters
}

function Get-AdapterByExactAlias {
    param([Parameter(Mandatory=$true)][string]$Alias)

    $adapter = @(Get-NetAdapter -ErrorAction Stop | Where-Object { $_.Name -eq $Alias })
    if ($adapter.Count -eq 0) {
        Stop-Safe "Nao encontrei adaptador com alias exato '$Alias'. Rode com -ListOnly para ver os nomes corretos."
    }
    if ($adapter.Count -gt 1) {
        Stop-Safe "Alias '$Alias' retornou mais de um adaptador. Isso nao deveria acontecer; nao vou arriscar."
    }
    return $adapter[0]
}

function Select-SingleAdapter {
    param(
        [Parameter(Mandatory=$true)]$Candidates,
        [Parameter(Mandatory=$true)][string]$Kind
    )

    $list = @($Candidates)

    if ($list.Count -eq 0) {
        Stop-Safe "Nao encontrei nenhum adaptador $Kind confiavel. Rode com -ListOnly ou passe -${Kind}Alias manualmente."
    }

    $up = @($list | Where-Object { $_.Status -eq 'Up' })

    if ($up.Count -eq 1) {
        return $up[0]
    }

    if ($up.Count -gt 1) {
        Write-Host ""
        Write-Warning "Encontrei mais de um adaptador $Kind ativo. Nao vou escolher sozinho."
        $up | Sort-Object Name | Format-Table Name, Status, LinkSpeed, InterfaceDescription -AutoSize
        Stop-Safe "Passe -${Kind}Alias com o nome exato do adaptador desejado."
    }

    if ($list.Count -eq 1) {
        return $list[0]
    }

    Write-Host ""
    Write-Warning "Encontrei mais de um adaptador $Kind possivel e nenhum esta ativo. Nao vou escolher sozinho."
    $list | Sort-Object Name | Format-Table Name, Status, LinkSpeed, InterfaceDescription -AutoSize
    Stop-Safe "Passe -${Kind}Alias com o nome exato do adaptador desejado."
}

function Resolve-TargetAdapters {
    $all = @(Get-AllCandidateAdapters)

    if ($EthernetAlias) {
        $ethernet = Get-AdapterByExactAlias -Alias $EthernetAlias
        if (Test-IsUnsafeOrVirtualAdapter -Adapter $ethernet) {
            Stop-Safe "O adaptador '$EthernetAlias' parece virtual/VPN/Bluetooth/celular. Nao vou alterar metricas nele."
        }
    } else {
        $ethernetCandidates = @($all | Where-Object { -not (Test-IsWifiAdapter -Adapter $_) })
        $ethernet = Select-SingleAdapter -Candidates $ethernetCandidates -Kind 'Ethernet'
    }

    if ($WifiAlias) {
        $wifi = Get-AdapterByExactAlias -Alias $WifiAlias
        if (Test-IsUnsafeOrVirtualAdapter -Adapter $wifi) {
            Stop-Safe "O adaptador '$WifiAlias' parece virtual/VPN/Bluetooth/celular. Nao vou alterar metricas nele."
        }
        if (-not (Test-IsWifiAdapter -Adapter $wifi)) {
            Write-Warning "O adaptador '$WifiAlias' nao parece Wi-Fi pelo nome/descricao, mas como voce passou explicitamente, vou considerar como Wi-Fi."
        }
    } else {
        $wifiCandidates = @($all | Where-Object { Test-IsWifiAdapter -Adapter $_ })
        $wifi = Select-SingleAdapter -Candidates $wifiCandidates -Kind 'Wifi'
    }

    if ($ethernet.Name -eq $wifi.Name) {
        Stop-Safe "Ethernet e Wi-Fi resolveram para o mesmo adaptador ('$($ethernet.Name)'). Isso esta errado; nao vou aplicar."
    }

    return [pscustomobject]@{
        Ethernet = $ethernet
        Wifi     = $wifi
    }
}

function Get-IpStateForAliases {
    param([Parameter(Mandatory=$true)][string[]]$Aliases)

    $items = New-Object System.Collections.Generic.List[object]

    foreach ($alias in $Aliases) {
        foreach ($family in $Families) {
            $entries = @(Get-NetIPInterface -InterfaceAlias $alias -AddressFamily $family -ErrorAction SilentlyContinue)
            foreach ($entry in $entries) {
                $items.Add([pscustomobject]@{
                    ComputerName     = $env:COMPUTERNAME
                    Timestamp        = (Get-Date).ToString('o')
                    InterfaceAlias   = [string]$entry.InterfaceAlias
                    InterfaceIndex   = [int]$entry.InterfaceIndex
                    AddressFamily    = [string]$entry.AddressFamily
                    AutomaticMetric  = [string]$entry.AutomaticMetric
                    InterfaceMetric  = [int]$entry.InterfaceMetric
                })
            }
        }
    }

    return @($items)
}

function Save-Backup {
    param([Parameter(Mandatory=$true)][string[]]$Aliases)

    if (-not (Test-Path $BackupRoot)) {
        New-Item -Path $BackupRoot -ItemType Directory -Force | Out-Null
    }

    $state = @(Get-IpStateForAliases -Aliases $Aliases)
    if ($state.Count -eq 0) {
        Stop-Safe "Nao consegui ler o estado atual das interfaces para backup. Nao vou aplicar sem backup."
    }

    $stamp = Get-Date -Format 'yyyyMMdd-HHmmss'
    $path = Join-Path $BackupRoot ("metrics-{0}-{1}.json" -f $env:COMPUTERNAME, $stamp)

    $state | ConvertTo-Json -Depth 4 | Set-Content -Path $path -Encoding UTF8
    Write-Ok "Backup salvo em: $path"
    return $path
}

function Show-Adapters {
    Write-Host ""
    Write-Info "Adaptadores detectados (filtrando virtual/VPN/Bluetooth/celular):"
    @(Get-AllCandidateAdapters) |
        Sort-Object Name |
        Select-Object Name, Status, LinkSpeed, InterfaceDescription |
        Format-Table -AutoSize
}

function Show-IpState {
    param([Parameter(Mandatory=$true)][string[]]$Aliases)

    Write-Host ""
    Write-Info "Metricas atuais:"
    @(Get-IpStateForAliases -Aliases $Aliases) |
        Sort-Object InterfaceAlias, AddressFamily |
        Format-Table InterfaceAlias, AddressFamily, AutomaticMetric, InterfaceMetric -AutoSize
}

function Show-DefaultRoutes {
    Write-Host ""
    Write-Info "Rotas default relevantes:"
    $prefixes = if ($IPv4Only) { @('0.0.0.0/0') } else { @('0.0.0.0/0', '::/0') }

    foreach ($prefix in $prefixes) {
        $routes = @(Get-NetRoute -DestinationPrefix $prefix -ErrorAction SilentlyContinue |
            Sort-Object RouteMetric, InterfaceMetric, InterfaceAlias |
            Select-Object DestinationPrefix, InterfaceAlias, NextHop, RouteMetric, InterfaceMetric)

        if ($routes.Count -gt 0) {
            $routes | Format-Table -AutoSize
        } else {
            Write-Host "Sem rota default para $prefix"
        }
    }
}

function Set-ManualMetric {
    param(
        [Parameter(Mandatory=$true)][string]$Alias,
        [Parameter(Mandatory=$true)][int]$Metric
    )

    foreach ($family in $Families) {
        $entries = @(Get-NetIPInterface -InterfaceAlias $Alias -AddressFamily $family -ErrorAction SilentlyContinue)
        if ($entries.Count -eq 0) {
            Write-Warning "Sem interface IP $family para '$Alias'. Pulando."
            continue
        }

        foreach ($entry in $entries) {
            if ($Apply) {
                Set-NetIPInterface -InterfaceIndex $entry.InterfaceIndex -AddressFamily $family -AutomaticMetric Disabled -InterfaceMetric $Metric
                Write-Ok "$Alias / $family => AutomaticMetric Disabled, InterfaceMetric $Metric"
            } else {
                Write-Dry "$Alias / $family => AutomaticMetric Disabled, InterfaceMetric $Metric"
            }
        }
    }
}

function Set-AutomaticMetricForAlias {
    param([Parameter(Mandatory=$true)][string]$Alias)

    foreach ($family in $Families) {
        $entries = @(Get-NetIPInterface -InterfaceAlias $Alias -AddressFamily $family -ErrorAction SilentlyContinue)
        if ($entries.Count -eq 0) {
            Write-Warning "Sem interface IP $family para '$Alias'. Pulando."
            continue
        }

        foreach ($entry in $entries) {
            if ($Apply) {
                Set-NetIPInterface -InterfaceIndex $entry.InterfaceIndex -AddressFamily $family -AutomaticMetric Enabled
                Write-Ok "$Alias / $family => AutomaticMetric Enabled"
            } else {
                Write-Dry "$Alias / $family => AutomaticMetric Enabled"
            }
        }
    }
}

function Restore-LatestBackup {
    if (-not (Test-Path $BackupRoot)) {
        Stop-Safe "Nenhuma pasta de backup encontrada em $BackupRoot."
    }

    $latest = @(Get-ChildItem -Path $BackupRoot -Filter ("metrics-{0}-*.json" -f $env:COMPUTERNAME) -File |
        Sort-Object LastWriteTime -Descending |
        Select-Object -First 1)

    if ($latest.Count -eq 0) {
        Stop-Safe "Nenhum backup encontrado para este computador em $BackupRoot."
    }

    Write-Info "Backup escolhido: $($latest[0].FullName)"
    $items = @(Get-Content -Path $latest[0].FullName -Raw | ConvertFrom-Json)

    if ($items.Count -eq 0) {
        Stop-Safe "Backup vazio ou invalido."
    }

    if ($Apply) {
        Assert-Admin
    }

    foreach ($item in $items) {
        $family = [string]$item.AddressFamily
        $index = [int]$item.InterfaceIndex
        $alias = [string]$item.InterfaceAlias
        $automatic = [string]$item.AutomaticMetric
        $metric = [int]$item.InterfaceMetric

        $current = @(Get-NetIPInterface -InterfaceIndex $index -AddressFamily $family -ErrorAction SilentlyContinue)
        if ($current.Count -eq 0) {
            $current = @(Get-NetIPInterface -InterfaceAlias $alias -AddressFamily $family -ErrorAction SilentlyContinue)
        }

        if ($current.Count -eq 0) {
            Write-Warning "Nao encontrei mais '$alias' / $family. Pulando."
            continue
        }

        foreach ($entry in $current) {
            if ($Apply) {
                if ($automatic -eq 'Enabled') {
                    Set-NetIPInterface -InterfaceIndex $entry.InterfaceIndex -AddressFamily $family -AutomaticMetric Enabled
                    Write-Ok "$($entry.InterfaceAlias) / $family restaurado para AutomaticMetric Enabled"
                } else {
                    Set-NetIPInterface -InterfaceIndex $entry.InterfaceIndex -AddressFamily $family -AutomaticMetric Disabled -InterfaceMetric $metric
                    Write-Ok "$($entry.InterfaceAlias) / $family restaurado para AutomaticMetric Disabled, InterfaceMetric $metric"
                }
            } else {
                if ($automatic -eq 'Enabled') {
                    Write-Dry "$($entry.InterfaceAlias) / $family => AutomaticMetric Enabled"
                } else {
                    Write-Dry "$($entry.InterfaceAlias) / $family => AutomaticMetric Disabled, InterfaceMetric $metric"
                }
            }
        }
    }
}

# ---------------- MAIN ----------------

try {
    if ($RestoreAutomatic -and $RestoreLatestBackup) {
        Stop-Safe "Use apenas um: -RestoreAutomatic ou -RestoreLatestBackup."
    }

    if ($EthernetMetric -ge $WifiMetric) {
        Stop-Safe "EthernetMetric precisa ser menor que WifiMetric. Menor metrica = maior prioridade. Exemplo seguro: Ethernet=10, Wi-Fi=50."
    }

    if ($ListOnly) {
        Show-Adapters
        Write-Host ""
        Write-Info "Todas as interfaces IP:"
        foreach ($family in $Families) {
            Get-NetIPInterface -AddressFamily $family |
                Sort-Object InterfaceMetric, InterfaceAlias |
                Format-Table InterfaceAlias, AddressFamily, ConnectionState, AutomaticMetric, InterfaceMetric -AutoSize
        }
        Show-DefaultRoutes
        return
    }

    if ($RestoreLatestBackup) {
        if ($Apply) {
            Assert-Admin
        } else {
            Write-Warning "Modo simulacao: nada sera alterado. Use -Apply para aplicar."
        }

        Restore-LatestBackup

        if ($Apply) {
            Write-Ok "Restauracao concluida."
        } else {
            Write-Warning "Nada foi alterado. Revise acima e rode novamente com -Apply se estiver correto."
        }
        return
    }

    $targets = Resolve-TargetAdapters
    $eth = $targets.Ethernet
    $wifi = $targets.Wifi
    $aliases = @([string]$eth.Name, [string]$wifi.Name)

    Write-Host ""
    Write-Info "Alvo Ethernet : $($eth.Name) [$($eth.Status)] $($eth.LinkSpeed) - $($eth.InterfaceDescription)"
    Write-Info "Alvo Wi-Fi    : $($wifi.Name) [$($wifi.Status)] $($wifi.LinkSpeed) - $($wifi.InterfaceDescription)"

    if ($wifi.Status -ne 'Up') {
        Write-Warning "O Wi-Fi nao esta conectado agora. A metrica pode ser configurada, mas fallback so funciona se o Wi-Fi estiver conectado a uma rede."
    }

    if ($eth.Status -ne 'Up') {
        Write-Warning "A Ethernet nao esta ativa agora. A metrica pode ser configurada, mas ela nao sera usada ate o link subir."
    }

    Show-IpState -Aliases $aliases
    Show-DefaultRoutes

    if ($Apply) {
        Assert-Admin
        [void](Save-Backup -Aliases $aliases)
    } else {
        Write-Warning "Modo simulacao: nada sera alterado. Use -Apply para aplicar."
    }

    if ($RestoreAutomatic) {
        Write-Info "Restaurando metrica automatica do Windows nos adaptadores selecionados..."
        Set-AutomaticMetricForAlias -Alias $eth.Name
        Set-AutomaticMetricForAlias -Alias $wifi.Name
    } else {
        Write-Info "Configurando prioridade: Ethernet=$EthernetMetric, Wi-Fi=$WifiMetric..."
        Set-ManualMetric -Alias $eth.Name -Metric $EthernetMetric
        Set-ManualMetric -Alias $wifi.Name -Metric $WifiMetric
    }

    if ($Apply) {
        Show-IpState -Aliases $aliases
        Show-DefaultRoutes
        Write-Ok "Concluido. Nao foi alterado IP, DHCP, DNS, gateway, firewall nem estado dos adaptadores."
    } else {
        Write-Warning "Nada foi alterado. Revise a simulacao acima e rode novamente com -Apply se estiver correto."
    }
}
catch {
    Write-Host ""
    Write-Host $_.Exception.Message -ForegroundColor Red
    exit 1
}
