"""
Script para listar softwares instalados no Windows e gerar tabela Excel.
Exclui jogos e plataformas de jogos (Steam, Battle.net, Uplay, GOG).

Autor: Pablo Murad <pablomurad@pm.me>
Versao: 0.01
"""

import winreg
import socket
import os
from datetime import datetime
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter


def obter_hostname():
    """Obtém o nome da máquina (hostname)."""
    return socket.gethostname()


def listar_softwares_registro():
    """
    Lê softwares instalados do registro do Windows.
    Retorna lista de dicionários com informações dos softwares.
    """
    softwares = []
    
    # Chaves do registro onde os softwares estão instalados
    chaves_registro = [
        (winreg.HKEY_LOCAL_MACHINE, r"SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall"),
        (winreg.HKEY_LOCAL_MACHINE, r"SOFTWARE\WOW6432Node\Microsoft\Windows\CurrentVersion\Uninstall")
    ]
    
    for hkey, caminho in chaves_registro:
        try:
            chave = winreg.OpenKey(hkey, caminho)
            i = 0
            while True:
                try:
                    subchave_nome = winreg.EnumKey(chave, i)
                    subchave = winreg.OpenKey(chave, subchave_nome)
                    
                    # Extrai informações do software
                    info = extrair_info_software(subchave)
                    if info and info.get('nome'):
                        softwares.append(info)
                    
                    winreg.CloseKey(subchave)
                    i += 1
                except OSError:
                    break
            winreg.CloseKey(chave)
        except Exception as e:
            print(f"Erro ao acessar registro {caminho}: {e}")
            continue
    
    return softwares


def extrair_info_software(chave):
    """
    Extrai informações de um software do registro.
    Retorna dicionário com nome, versão, editor, categoria, link, etc.
    """
    info = {}
    
    try:
        # Nome do software
        try:
            info['nome'] = winreg.QueryValueEx(chave, "DisplayName")[0]
        except:
            info['nome'] = None
        
        # Versão
        try:
            info['versao'] = winreg.QueryValueEx(chave, "DisplayVersion")[0]
        except:
            info['versao'] = ""
        
        # Editor/Publisher
        try:
            info['editor'] = winreg.QueryValueEx(chave, "Publisher")[0]
        except:
            info['editor'] = ""
        
        # Categoria
        try:
            categoria = winreg.QueryValueEx(chave, "Category")[0]
            # Garante que categoria seja string
            info['categoria'] = str(categoria) if categoria else ""
        except:
            try:
                # Tenta obter categoria de outras chaves
                system_component = winreg.QueryValueEx(chave, "SystemComponent")[0]
                if system_component:
                    info['categoria'] = "Sistema"
                else:
                    info['categoria'] = ""
            except:
                info['categoria'] = ""
        
        # Link do produto (tenta várias chaves)
        info['link'] = ""
        chaves_link = ["URLInfoAbout", "HelpLink", "URLUpdateInfo", "Contact"]
        for chave_link in chaves_link:
            try:
                link = winreg.QueryValueEx(chave, chave_link)[0]
                if link and link.startswith(('http://', 'https://')):
                    info['link'] = link
                    break
            except:
                continue
        
        # Data de instalação
        try:
            data_instalacao = winreg.QueryValueEx(chave, "InstallDate")[0]
            if data_instalacao and len(data_instalacao) == 8:
                # Formato YYYYMMDD
                info['data_instalacao'] = f"{data_instalacao[:4]}-{data_instalacao[4:6]}-{data_instalacao[6:8]}"
            else:
                info['data_instalacao'] = ""
        except:
            info['data_instalacao'] = ""
        
        # Caminho de instalação (para filtros)
        try:
            info['caminho_instalacao'] = winreg.QueryValueEx(chave, "InstallLocation")[0]
        except:
            info['caminho_instalacao'] = ""
        
    except Exception as e:
        return None
    
    return info


def filtrar_jogos(softwares):
    """
    Filtra e remove jogos e plataformas de jogos.
    Exclui: Steam, Battle.net, Uplay, GOG e jogos em geral.
    """
    softwares_filtrados = []
    
    # Lista de publishers a excluir
    publishers_excluir = [
        "Valve", "Steam", "Steam Games", "Steam App",
        "Blizzard Entertainment", "Battle.net", "Activision Blizzard",
        "Ubisoft", "Uplay", "Ubisoft Entertainment",
        "GOG.com", "GOG", "CD Projekt"
    ]
    
    # Palavras-chave no nome a excluir
    palavras_excluir = [
        "steam", "battle.net", "battlenet", "uplay", "gog",
        "game", "jogo", "gaming", "gamer",
        "microsoft", "windows"
    ]
    
    # Caminhos de instalação a excluir
    caminhos_excluir = [
        "steam", "battle.net", "battlenet", "uplay", "ubisoft", "gog"
    ]
    
    for software in softwares:
        nome = str(software.get('nome', '')).lower()
        editor = str(software.get('editor', '')).lower()
        caminho = str(software.get('caminho_instalacao', '')).lower()
        categoria = str(software.get('categoria', '')).lower()
        
        # Verifica se é um publisher excluído
        if any(pub.lower() in editor for pub in publishers_excluir):
            continue
        
        # Verifica se contém palavras-chave excluídas no nome
        if any(palavra in nome for palavra in palavras_excluir):
            continue
        
        # Verifica se o caminho de instalação contém plataformas de jogos
        if any(caminho_excluir in caminho for caminho_excluir in caminhos_excluir):
            continue
        
        # Verifica se é um componente do sistema (opcional - pode remover se quiser incluir)
        if categoria == 'sistema':
            # Mantém componentes do sistema, mas pode filtrar se necessário
            pass
        
        softwares_filtrados.append(software)
    
    return softwares_filtrados


def criar_pasta_saida(hostname):
    """
    Cria pasta de saída com nome do hostname.
    Retorna o caminho da pasta criada.
    """
    nome_pasta = hostname
    caminho_pasta = os.path.join(os.getcwd(), nome_pasta)
    
    if not os.path.exists(caminho_pasta):
        os.makedirs(caminho_pasta)
        print(f"Pasta criada: {caminho_pasta}")
    
    return caminho_pasta


def organizar_por_categoria(softwares):
    """
    Organiza softwares por categoria.
    Retorna dicionário com categorias como chaves.
    """
    categorias = {}
    
    for software in softwares:
        categoria = software.get('categoria', 'Outros')
        # Garante que categoria seja string
        categoria = str(categoria) if categoria else 'Outros'
        if not categoria or categoria.strip() == '':
            categoria = 'Outros'
        
        if categoria not in categorias:
            categorias[categoria] = []
        
        categorias[categoria].append(software)
    
    return categorias


def gerar_excel(softwares, hostname, data_hora, caminho_pasta):
    """
    Gera arquivo Excel com os softwares organizados por categoria.
    """
    nome_arquivo = f"{hostname}_{data_hora}.xlsx"
    caminho_arquivo = os.path.join(caminho_pasta, nome_arquivo)
    
    # Organiza por categoria
    categorias = organizar_por_categoria(softwares)
    
    # Cria workbook
    wb = Workbook()
    
    # Remove planilha padrão
    if 'Sheet' in wb.sheetnames:
        wb.remove(wb['Sheet'])
    
    # Estilos
    header_fill = PatternFill(start_color="366092", end_color="366092", fill_type="solid")
    header_font = Font(bold=True, color="FFFFFF", size=11)
    align_center = Alignment(horizontal="center", vertical="center")
    align_left = Alignment(horizontal="left", vertical="center")
    
    # Cria planilha para cada categoria
    for categoria, lista_softwares in sorted(categorias.items()):
        # Limita nome da aba (Excel tem limite de 31 caracteres)
        nome_aba = categoria[:31] if len(categoria) <= 31 else categoria[:28] + "..."
        
        ws = wb.create_sheet(title=nome_aba)
        
        # Informações de data/hora e hostname (primeira linha)
        info_cell = ws.cell(row=1, column=1, value=f"Hostname: {hostname} | Data/Hora: {data_hora}")
        info_cell.font = Font(bold=True, size=10)
        info_cell.alignment = align_left
        ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=6)
        
        # Cabeçalhos (agora na linha 2)
        headers = ["Nome", "Versão", "Editor", "Categoria", "Link do Produto", "Data de Instalação"]
        for col, header in enumerate(headers, start=1):
            cell = ws.cell(row=2, column=col, value=header)
            cell.fill = header_fill
            cell.font = header_font
            cell.alignment = align_center
        
        # Dados (começando na linha 3, pois linha 1 tem info e linha 2 tem cabeçalhos)
        for row, software in enumerate(lista_softwares, start=3):
            # Garante que valores None sejam convertidos para string vazia
            ws.cell(row=row, column=1, value=software.get('nome') or '')
            ws.cell(row=row, column=2, value=software.get('versao') or '')
            ws.cell(row=row, column=3, value=software.get('editor') or '')
            ws.cell(row=row, column=4, value=software.get('categoria') or '')
            ws.cell(row=row, column=5, value=software.get('link') or '')
            ws.cell(row=row, column=6, value=software.get('data_instalacao') or '')
            
            # Alinhamento
            for col in range(1, 7):
                ws.cell(row=row, column=col).alignment = align_left
        
        # Ajusta largura das colunas
        ws.column_dimensions['A'].width = 50  # Nome
        ws.column_dimensions['B'].width = 15  # Versão
        ws.column_dimensions['C'].width = 30  # Editor
        ws.column_dimensions['D'].width = 20  # Categoria
        ws.column_dimensions['E'].width = 50  # Link
        ws.column_dimensions['F'].width = 18  # Data
    
    # Salva arquivo
    wb.save(caminho_arquivo)
    print(f"Arquivo Excel criado: {caminho_arquivo}")
    print(f"Total de softwares listados: {len(softwares)}")
    print(f"Total de categorias: {len(categorias)}")


def main():
    """Função principal do script."""
    print("=" * 60)
    print("Listador de Softwares Windows")
    print("=" * 60)
    print("v0.01 | Pablo Murad <pablomurad@pm.me>")
    print()
    
    # Obtém hostname e data/hora
    hostname = obter_hostname()
    data_hora = datetime.now().strftime("%Y-%m-%d_%H-%M-%S")
    data_formatada = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    
    print(f"Hostname: {hostname}")
    print(f"Data/Hora: {data_formatada}")
    print()
    
    # Lista softwares do registro
    print("Lendo softwares do registro do Windows...")
    softwares = listar_softwares_registro()
    print(f"Softwares encontrados: {len(softwares)}")
    
    # Filtra jogos e plataformas de jogos
    print("Filtrando jogos, plataformas de jogos, Microsoft e Windows...")
    softwares_filtrados = filtrar_jogos(softwares)
    print(f"Softwares após filtro: {len(softwares_filtrados)}")
    
    # Cria pasta de saída
    caminho_pasta = criar_pasta_saida(hostname)
    
    # Gera Excel
    print("Gerando arquivo Excel...")
    gerar_excel(softwares_filtrados, hostname, data_hora, caminho_pasta)
    
    print()
    print("=" * 60)
    print("Processo concluído com sucesso!")
    print("=" * 60)


if __name__ == "__main__":
    main()
