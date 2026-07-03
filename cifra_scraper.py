"""
Script para extrair cifras do Cifra Club e gerar um documento consolidado.
"""

import requests
from bs4 import BeautifulSoup
import re
import time
from typing import List, Tuple
from datetime import datetime
from docx import Document
from docx.shared import Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from selenium import webdriver
from selenium.webdriver.chrome.options import Options
from selenium.webdriver.chrome.service import Service
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from webdriver_manager.chrome import ChromeDriverManager
from duckduckgo_search import DDGS

NOTAS_SHARP = ['C', 'C#', 'D', 'D#', 'E', 'F', 'F#', 'G', 'G#', 'A', 'A#', 'B']
ENHARMONICOS = {'Db': 'C#', 'Eb': 'D#', 'Fb': 'E', 'Gb': 'F#', 'Ab': 'G#', 'Bb': 'A#', 'Cb': 'B'}


def criar_driver():
    """
    Cria e configura o driver do Selenium.
    """
    chrome_options = Options()
    chrome_options.add_argument("--headless")  # Executar sem abrir janela
    chrome_options.add_argument("--disable-gpu")
    chrome_options.add_argument("--no-sandbox")
    chrome_options.add_argument("--disable-dev-shm-usage")
    chrome_options.add_argument("--window-size=1920,1080")
    chrome_options.add_argument("--log-level=3")  # Reduzir logs
    chrome_options.add_experimental_option('excludeSwitches', ['enable-logging'])

    service = Service(ChromeDriverManager().install())
    driver = webdriver.Chrome(service=service, options=chrome_options)
    return driver


def buscar_url_cifraclub(nome_musica: str) -> str | None:
    """
    Busca a URL de uma música no CifraClub via DuckDuckGo.

    Args:
        nome_musica: Nome da música (e opcionalmente o artista)

    Returns:
        URL do CifraClub ou None se não encontrada
    """
    try:
        with DDGS() as ddgs:
            results = list(ddgs.text(f"site:cifraclub.com.br {nome_musica}", max_results=5))
            for r in results:
                if 'cifraclub.com.br' in r.get('href', ''):
                    return r['href']
    except Exception as e:
        print(f"  ⚠️ Erro na busca: {e}")
    return None


def transpor_acorde(acorde: str, semitons: int) -> str:
    """
    Transpõe um único acorde pelo número de semitons especificado.
    """
    match = re.match(r'^([A-G][#b]?)(.*)', acorde)
    if not match:
        return acorde
    nota_raiz = match.group(1)
    sufixo = match.group(2)
    nota_raiz = ENHARMONICOS.get(nota_raiz, nota_raiz)
    if nota_raiz not in NOTAS_SHARP:
        return acorde
    idx = NOTAS_SHARP.index(nota_raiz)
    nova_nota = NOTAS_SHARP[(idx + semitons) % 12]
    return nova_nota + sufixo


def transpor_cifra(cifra: str, semitons: int) -> str:
    """
    Transpõe todos os acordes (no formato [ACORDE]) de uma cifra.
    """
    if semitons == 0:
        return cifra

    def substituir_acorde(match):
        acorde = match.group(1)
        return f'[{transpor_acorde(acorde, semitons)}]'

    return re.sub(r'\[([^\]]+)\]', substituir_acorde, cifra)


def calcular_novo_tom(tom_atual: str, semitons: int) -> str:
    """
    Calcula o novo tom após a transposição.
    """
    tom_limpo = tom_atual.split('/')[0].rstrip('m').strip()
    resultado = transpor_acorde(tom_limpo, semitons)
    return resultado if resultado != tom_limpo or semitons == 0 else tom_atual


def extrair_cifra(url: str, driver=None) -> Tuple[str, str, str, str]:
    """
    Extrai o título, artista, cifra e tom de uma página do Cifra Club.
    Usa Selenium para aguardar o carregamento dinâmico do tom (key).

    Args:
        url: URL da página do Cifra Club
        driver: Instância do Selenium WebDriver (opcional)

    Returns:
        Tupla com (titulo, artista, cifra, tom)
    """
    fechar_driver = False

    try:
        # Se não foi passado um driver, criar um novo
        if driver is None:
            driver = criar_driver()
            fechar_driver = True

        # Acessar a página
        driver.get(url)

        # Aguardar 1.5 segundos para o JavaScript atualizar o tom
        time.sleep(1.5)

        # Aguardar o elemento da cifra estar presente
        WebDriverWait(driver, 10).until(
            EC.presence_of_element_located((By.CLASS_NAME, "cifra_cnt"))
        )

        # Obter o HTML atualizado
        html = driver.page_source
        soup = BeautifulSoup(html, 'html.parser')

        # Extrair título da música
        titulo_elem = soup.find('h1', class_='t1')
        titulo = titulo_elem.get_text(strip=True) if titulo_elem else "Título não encontrado"

        # Extrair nome do artista
        artista_elem = soup.find('h2', class_='t3')
        artista = artista_elem.get_text(strip=True) if artista_elem else "Artista não encontrado"

        # Extrair o tom da música
        tom_elem = soup.find('b', class_='cifra_tom')
        tom = tom_elem.get_text(strip=True) if tom_elem else '?'

        # Extrair a cifra (está dentro de <pre> na div cifra_cnt)
        cifra_container = soup.find('div', class_='cifra_cnt')
        if cifra_container:
            pre_elem = cifra_container.find('pre')
            if pre_elem:
                # Substituir tags <b> por marcadores de acorde para manter formatação
                for b_tag in pre_elem.find_all('b'):
                    b_tag.replace_with(f"[{b_tag.get_text()}]")
                cifra = pre_elem.get_text()
            else:
                cifra = "Cifra não encontrada no elemento <pre>"
        else:
            cifra = "Container da cifra não encontrado"

        return titulo, artista, cifra, tom

    except Exception as e:
        return "Erro", "Erro", f"Erro ao acessar a página: {str(e)}", "?"

    finally:
        if fechar_driver and driver:
            driver.quit()


def formatar_cifra_texto(titulo: str, artista: str, cifra: str) -> str:
    """
    Formata a cifra em texto plano.
    """
    separador = "=" * 60

    texto = f"""
{separador}
{titulo.upper()}
{artista}
{separador}

{cifra}

"""
    return texto


def gerar_documento_txt(cifras: List[Tuple[str, str, str]], arquivo_saida: str = "cifras.txt"):
    """
    Gera um documento TXT com todas as cifras.
    """
    with open(arquivo_saida, 'w', encoding='utf-8') as f:
        f.write(f"DOCUMENTO DE CIFRAS\n")
        f.write(f"Gerado em: {datetime.now().strftime('%d/%m/%Y %H:%M:%S')}\n")
        f.write(f"Total de músicas: {len(cifras)}\n")
        f.write("=" * 60 + "\n\n")

        for titulo, artista, cifra in cifras:
            f.write(formatar_cifra_texto(titulo, artista, cifra))

    print(f"Documento gerado: {arquivo_saida}")


def gerar_documento_html(cifras: List[Tuple[str, str, str]], arquivo_saida: str = "cifras.html"):
    """
    Gera um documento HTML com todas as cifras.
    """
    html_content = f"""<!DOCTYPE html>
<html lang="pt-BR">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <title>Documento de Cifras</title>
    <style>
        body {{
            font-family: 'Courier New', monospace;
            max-width: 900px;
            margin: 0 auto;
            padding: 20px;
            background-color: #f5f5f5;
        }}
        .header {{
            text-align: center;
            margin-bottom: 30px;
            padding: 20px;
            background-color: #333;
            color: white;
            border-radius: 8px;
        }}
        .cifra-container {{
            background-color: white;
            padding: 30px;
            margin-bottom: 40px;
            border-radius: 8px;
            box-shadow: 0 2px 5px rgba(0,0,0,0.1);
            page-break-after: always;
        }}
        .titulo {{
            font-size: 24px;
            font-weight: bold;
            color: #333;
            margin-bottom: 5px;
            border-bottom: 2px solid #ff7700;
            padding-bottom: 10px;
        }}
        .artista {{
            font-size: 18px;
            color: #666;
            margin-bottom: 20px;
        }}
        .cifra {{
            white-space: pre-wrap;
            font-family: 'Courier New', monospace;
            font-size: 14px;
            line-height: 1.6;
            background-color: #fafafa;
            padding: 20px;
            border-radius: 4px;
            border: 1px solid #e0e0e0;
        }}
        .acorde {{
            color: #ff7700;
            font-weight: bold;
        }}
        .indice {{
            margin-bottom: 30px;
            background-color: white;
            padding: 20px;
            border-radius: 8px;
        }}
        .indice h2 {{
            margin-bottom: 15px;
        }}
        .indice ul {{
            list-style-type: none;
            padding: 0;
        }}
        .indice li {{
            padding: 8px 0;
            border-bottom: 1px solid #eee;
        }}
        .indice a {{
            color: #333;
            text-decoration: none;
        }}
        .indice a:hover {{
            color: #ff7700;
        }}
        @media print {{
            .cifra-container {{
                page-break-after: always;
                box-shadow: none;
            }}
            body {{
                background-color: white;
            }}
        }}
    </style>
</head>
<body>
    <div class="header">
        <h1>📖 Documento de Cifras</h1>
        <p>Gerado em: {datetime.now().strftime('%d/%m/%Y %H:%M:%S')}</p>
        <p>Total de músicas: {len(cifras)}</p>
    </div>
    
    <div class="indice">
        <h2>📋 Índice</h2>
        <ul>
"""

    # Adicionar índice
    for i, (titulo, artista, _) in enumerate(cifras, 1):
        html_content += f'            <li><a href="#cifra-{i}">{i}. {titulo} - {artista}</a></li>\n'

    html_content += """        </ul>
    </div>
"""

    # Adicionar cifras
    for i, (titulo, artista, cifra) in enumerate(cifras, 1):
        # Formatar acordes no HTML
        cifra_formatada = re.sub(r'\[([^\]]+)\]', r'<span class="acorde">\1</span>', cifra)

        html_content += f"""
    <div class="cifra-container" id="cifra-{i}">
        <div class="titulo">{titulo}</div>
        <div class="artista">{artista}</div>
        <div class="cifra">{cifra_formatada}</div>
    </div>
"""

    html_content += """
</body>
</html>
"""

    with open(arquivo_saida, 'w', encoding='utf-8') as f:
        f.write(html_content)

    print(f"Documento HTML gerado: {arquivo_saida}")


def gerar_documento_docx(cifras: List[Tuple[str, str, str]], arquivo_saida: str = "cifras.docx"):
    """
    Gera um documento DOCX com todas as cifras.
    """
    doc = Document()

    # Configurar estilos
    styles = doc.styles

    # Cabeçalho do documento
    header = doc.add_heading("DOCUMENTO DE CIFRAS", level=0)
    header.alignment = WD_ALIGN_PARAGRAPH.CENTER

    info = doc.add_paragraph()
    info.alignment = WD_ALIGN_PARAGRAPH.CENTER
    info.paragraph_format.line_spacing = 1.10
    info.add_run(f"Gerado em: {datetime.now().strftime('%d/%m/%Y %H:%M:%S')}\n")
    info.add_run(f"Total de músicas: {len(cifras)}")

    doc.add_paragraph()

    # Índice
    doc.add_heading("ÍNDICE", level=1)
    for i, (titulo, artista, _) in enumerate(cifras, 1):
        indice_item = doc.add_paragraph()
        indice_item.paragraph_format.line_spacing = 1.10
        run_num = indice_item.add_run(f"{i}. ")
        run_num.bold = True
        run_titulo = indice_item.add_run(f"{titulo}")
        run_titulo.bold = True
        indice_item.add_run(f" - {artista}")

    doc.add_page_break()

    # Adicionar cifras
    for i, (titulo, artista, cifra) in enumerate(cifras, 1):
        # Título da música
        titulo_heading = doc.add_heading(titulo.upper(), level=1)
        titulo_heading.alignment = WD_ALIGN_PARAGRAPH.CENTER

        # Artista
        artista_para = doc.add_paragraph()
        artista_para.alignment = WD_ALIGN_PARAGRAPH.CENTER
        artista_para.paragraph_format.line_spacing = 1.10
        run_artista = artista_para.add_run(artista)
        run_artista.italic = True
        run_artista.font.size = Pt(14)
        run_artista.font.color.rgb = RGBColor(102, 102, 102)

        doc.add_paragraph()

        # Separador
        separador = doc.add_paragraph("=" * 50)
        separador.alignment = WD_ALIGN_PARAGRAPH.CENTER
        separador.paragraph_format.line_spacing = 1.10

        doc.add_paragraph()

        # Cifra com formatação de acordes
        for linha in cifra.split('\n'):
            cifra_para = doc.add_paragraph()
            cifra_para.paragraph_format.line_spacing = 1.10
            cifra_para.paragraph_format.space_after = Pt(0)
            cifra_para.paragraph_format.space_before = Pt(0)

            # Processar a linha para destacar acordes
            partes = re.split(r'(\[[^\]]+\])', linha)

            for parte in partes:
                if parte.startswith('[') and parte.endswith(']'):
                    # É um acorde - destacar em laranja/negrito
                    acorde = parte[1:-1]  # Remover colchetes
                    run = cifra_para.add_run(acorde)
                    run.bold = True
                    run.font.color.rgb = RGBColor(255, 119, 0)  # Cor laranja do CifraClub
                    run.font.name = 'Courier New'
                    run.font.size = Pt(12)
                else:
                    # Texto normal
                    run = cifra_para.add_run(parte)
                    run.font.name = 'Courier New'
                    run.font.size = Pt(12)

        # Quebra de página entre músicas (exceto na última)
        if i < len(cifras):
            doc.add_page_break()

    # Salvar documento
    doc.save(arquivo_saida)
    print(f"Documento DOCX gerado: {arquivo_saida}")


def processar_links(links: List[str], formato: str = "ambos") -> None:
    """
    Processa uma lista de links do Cifra Club e gera o(s) documento(s).

    Args:
        links: Lista de URLs do Cifra Club
        formato: "txt", "html", "docx" ou "ambos"
    """
    cifras = []
    driver = None

    print(f"\n🎸 Processando {len(links)} link(s)...\n")
    print("⏳ Iniciando navegador (aguarde)...")

    try:
        # Criar driver uma única vez para reutilizar
        driver = criar_driver()
        print("✅ Navegador iniciado!\n")

        for i, link in enumerate(links, 1):
            print(f"[{i}/{len(links)}] Extraindo: {link}")
            titulo, artista, cifra, _ = extrair_cifra(link, driver)

            if titulo != "Erro":
                print(f"    ✅ {titulo} - {artista}")
                cifras.append((titulo, artista, cifra))
            else:
                print(f"    ❌ Erro ao processar o link")

    finally:
        # Fechar o driver ao final
        if driver:
            driver.quit()
            print("\n🔒 Navegador fechado.")

    if cifras:
        print(f"\n📝 Gerando documento(s)...")

        if formato in ["txt", "ambos"]:
            gerar_documento_txt(cifras)

        if formato in ["html", "ambos"]:
            gerar_documento_html(cifras)

        if formato in ["docx", "ambos"]:
            gerar_documento_docx(cifras)

        print(f"\n✅ Concluído! {len(cifras)} cifra(s) processada(s).")
    else:
        print("\n❌ Nenhuma cifra foi extraída com sucesso.")


def workflow_interativo(lista_musicas: List[str], formato: str = "docx") -> None:
    """
    Workflow interativo: busca cifras por nome, permite confirmar e transpor o tom.

    Args:
        lista_musicas: Lista de nomes de músicas a buscar
        formato: "txt", "html", "docx" ou "ambos"
    """
    cifras = []
    driver = None

    print(f"\n🎸 Iniciando workflow para {len(lista_musicas)} músicas\n")
    print("⏳ Iniciando navegador...")

    try:
        driver = criar_driver()
        print("✅ Navegador iniciado!\n")
        print("=" * 60)

        for i, nome_musica in enumerate(lista_musicas, 1):
            print(f"\n[{i}/{len(lista_musicas)}] 🔍 Buscando: \"{nome_musica}\"")

            url = buscar_url_cifraclub(nome_musica)

            if url:
                print(f"    → URL encontrada: {url}")
            else:
                print(f"    ⚠️ Não encontrada automaticamente.")
                url_manual = input("    Cole a URL manualmente (ou Enter para pular): ").strip()
                if not url_manual:
                    print(f"    ❌ Pulando '{nome_musica}'")
                    continue
                url = url_manual

            print(f"    → Extraindo cifra...")
            titulo, artista, cifra, tom = extrair_cifra(url, driver)

            if titulo == "Erro":
                print(f"    ❌ Erro ao extrair cifra")
                continue

            # Mostrar preview
            print(f"\n{'─'*60}")
            print(f"  🎵 {titulo} — {artista}")
            print(f"  Tom original: {tom}")
            print(f"{'─'*60}")
            linhas = cifra.strip().split('\n')
            for linha in linhas[:20]:
                print(f"  {linha}")
            if len(linhas) > 20:
                print(f"  ... (+{len(linhas)-20} linhas)")
            print(f"{'─'*60}")

            # Confirmação
            confirmar = input(f"\n  ✅ Esta é a cifra correta? (s/n) [Enter = sim]: ").strip().lower()
            if confirmar == 'n':
                url_manual = input("  Cole a URL correta (ou Enter para pular): ").strip()
                if not url_manual:
                    print(f"  ❌ Pulando '{nome_musica}'")
                    continue
                titulo, artista, cifra, tom = extrair_cifra(url_manual, driver)
                if titulo == "Erro":
                    print(f"  ❌ Erro ao extrair. Pulando.")
                    continue

            # Transposição de tom
            print(f"\n  🎸 Tom atual: {tom}")
            print(f"  Tons disponíveis:")
            tom_limpo = tom.split('/')[0].strip()
            tom_norm = ENHARMONICOS.get(tom_limpo, tom_limpo)
            try:
                idx_atual = NOTAS_SHARP.index(tom_norm)
            except ValueError:
                idx_atual = -1

            print(f"    [0] Manter em {tom} (original)")
            for st in range(1, 12):
                if idx_atual >= 0:
                    novo = NOTAS_SHARP[(idx_atual + st) % 12]
                    sinal = f"+{st}"
                    print(f"    [{st}] {novo} ({sinal} semitom{'s' if st > 1 else ''})")
                else:
                    print(f"    [{st}] +{st} semitons")

            escolha = input(f"\n  Escolha o tom (0-11) ou semitons (+/-) [Enter = 0]: ").strip()

            semitons = 0
            if escolha and escolha != '0':
                try:
                    val = int(escolha)
                    if 0 <= val <= 11:
                        semitons = val
                    else:
                        semitons = val  # semitons direto
                except ValueError:
                    print(f"  ⚠️ Entrada inválida, mantendo tom original")

            if semitons != 0:
                cifra = transpor_cifra(cifra, semitons)
                novo_tom = calcular_novo_tom(tom, semitons) if idx_atual >= 0 else f"{tom}+{semitons}"
                print(f"  🎵 Transposto para: {novo_tom}")
            else:
                print(f"  🎵 Tom mantido: {tom}")

            cifras.append((titulo, artista, cifra))
            print(f"  ✅ Adicionado!")

    finally:
        if driver:
            driver.quit()
            print("\n🔒 Navegador fechado.")

    if cifras:
        print(f"\n{'='*60}")
        print(f"📝 Gerando documento(s) com {len(cifras)} música(s)...")
        if formato in ["txt", "ambos"]:
            gerar_documento_txt(cifras)
        if formato in ["html", "ambos"]:
            gerar_documento_html(cifras)
        if formato in ["docx", "ambos"]:
            gerar_documento_docx(cifras)
        print(f"✅ Concluído!")
    else:
        print("\n❌ Nenhuma cifra processada.")


def main():
    """
    Função principal — usa o workflow interativo por nome de música.
    """
    musicas = [
        "Eis-me Aqui Senhor Católicas",
        "Enquanto Eu Te Adoro Flávio Vitor",
        "Santo Ministério Água Viva",
        # Adicione mais músicas aqui
    ]

    # Formato: "docx", "txt", "html" ou "ambos"
    workflow_interativo(musicas, formato="docx")


if __name__ == "__main__":
    main()

