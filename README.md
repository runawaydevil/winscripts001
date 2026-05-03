# Win-Scritps

Coleção de scripts para **manutenção, otimização conservadora e rede no Windows**, além de um utilitário em Python para **inventário de software** em Excel.

**Requisitos geral**

- Windows 10/11 (cenário alvo dos scripts PowerShell).
- **PowerShell 5.1+** (scripts marcam `#requires` ou equivalente onde aplicável).
- Execução como **Administrador** quando cada script indicar (rede, políticas HKLM, DISM/SFC, etc.).

**Política de execução (exemplo seguro por sessão)**

```powershell
Set-ExecutionPolicy -Scope Process -ExecutionPolicy Bypass
```

Para arquivos baixados da internet, use também:

```powershell
Unblock-File .\NomeDoScript.ps1
```

---

## Estrutura do repositório

| Pasta | Conteúdo |
|-------|----------|
| `Basic/` | Rotinas numeradas de saúde do sistema, limpeza, perfis, privacidade, winget, bloatware e menus |
| `Advanced/` | Ajustes de **métricas de interface** e **duas redes simultâneas** |
| `Software Listing/` | Script Python + `requirements.txt` para listar programas instalados e gerar `.xlsx` |

---

## Basic (`Basic/`)

Scripts numerados `00`–`11`. Muitos gravam logs sob `C:\ProgramData\...` (por exemplo `WindowsOptimizer\Logs`, conforme cada script). Os blocos de ajuda internos podem citar números antigos nos `.SYNOPSIS`; **o nome do arquivo `.ps1` é o que vale**.

| Script | Função (resumo) |
|--------|------------------|
| `00-System-Health-Repair.ps1` | DISM (CheckHealth / ScanHealth / RestoreHealth) + `sfc /scannow`; administrador; fonte opcional para DISM |
| `01-Temp-Cleanup.ps1` | Limpeza conservadora de temporários, caches seguros e logs antigos; suporte a `-WhatIf` / `-ReportOnly` |
| `02-Storage-Sense-Config.ps1` | Ativa e configura Storage Sense via políticas em HKLM |
| `03-Winget-Update-All.ps1` | Atualização de apps com **winget**, com modo relatório e opções seguras |
| `04-Gaming-Profile.ps1` | Perfil para jogos (energia, Game Mode, redução de overhead da Game Bar, etc.) com backup JSON |
| `05-Workstation-Profile.ps1` | Perfil de produtividade (equilibrado, serviços essenciais, sem “desativa tudo”) |
| `06-Device-Cleanup.ps1` | **Auditoria** de dispositivos PnP desconectados; remoção só com parâmetros explícitos (risco alto) |
| `07-Privacy-Baseline.ps1` | Baseline de privacidade (anúncios, sugestões, diagnóstico opcional, etc.) |
| `08-Bloatware-Audit.ps1` | Apenas **audita** AppX/UWP/MSIX e provisionados; não remove nada |
| `09-Bloatware-Remove-Interactive.ps1` | Remoção **interativa** de AppX com proteções e confirmações (risco alto) |
| `10-Windows-Update-Cleanup.ps1` | Limpeza conservadora de caches do Windows Update (renomeia para backup) |
| `11-ContextMenu-Cleanup.ps1` | **Auditoria** do menu de contexto; alterações só com `-RemoveEntries` e confirmações |

Para detalhes, parâmetros e exemplos, use:

```powershell
Get-Help .\Basic\00-System-Health-Repair.ps1 -Full
```

---

## Advanced (`Advanced/`)

| Arquivo | Função |
|---------|--------|
| `NetworkFallback.ps1` | Prioriza **Ethernet** sobre **Wi‑Fi** ajustando **métricas** (simulação por padrão; `-Apply` para aplicar). Backup em `C:\ProgramData\NetworkFallbackMetrics`. O arquivo de texto de instruções cita `Set-NetworkFallback.ps1` — é este script. |
| `2NETs.ps1` | Cenário **duas redes ao mesmo tempo** (ex.: internet `192.168.1.x` e rede interna `192.168.50.x`): políticas do Connection Manager, métricas, rotas. Use `-ReportOnly` antes de aplicar. As instruções em texto citam `DualNetworkFix.ps1` — corresponde a este arquivo. |
| `Instruções Internet.txt` | Passo a passo em português para **Network Fallback** e **2NETs** |

---

## Software Listing (`Software Listing/`)

Script **`listar_softwares.py`**: lê o registro do Windows (`Uninstall`), filtra jogos/plataformas comuns e gera um **Excel** por execução.

**Dependências**

```powershell
cd "Software Listing"
python -m venv .venv
.\.venv\Scripts\Activate.ps1
pip install -r requirements.txt
```

**Execução**

```powershell
python .\listar_softwares.py
```

Saída: pasta com o **hostname** no diretório atual (`Software Listing\<hostname>\`) e arquivo `<hostname>_<data-hora>.xlsx`.

---

## Boas práticas

1. **Backups**: scripts de reparo (`DISM`/`SFC`), remoção de AppX ou dispositivos PnP merecem **ponto de restauração** ou imagem de backup.
2. **Ordem**: para manutenção geral, costuma fazer sentido começar por saúde da imagem (`00`) antes de limpezas agressivas.
3. **Leia o `-Full`**: cada script documenta risco e parâmetros (`Get-Help ... -Full`).

---

## Licença e autoria

O script Python indica autoria **Pablo Murad** (`pablomurad@pm.me`). Demais scripts: use e adapte conforme a política da sua organização; não há garantia implícita — sempre teste em ambiente controlado.
