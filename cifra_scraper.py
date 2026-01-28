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


def extrair_cifra(url: str, driver=None) -> Tuple[str, str, str]:
    """
    Extrai o título, artista e cifra de uma página do Cifra Club.
    Usa Selenium para aguardar o carregamento dinâmico do tom (key).

    Args:
        url: URL da página do Cifra Club
        driver: Instância do Selenium WebDriver (opcional)

    Returns:
        Tupla com (titulo, artista, cifra)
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

        return titulo, artista, cifra

    except Exception as e:
        return "Erro", "Erro", f"Erro ao acessar a página: {str(e)}"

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
            titulo, artista, cifra = extrair_cifra(link, driver)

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


def main():
    """
    Função principal - exemplo de uso.
    """
    # Lista de links do Cifra Club para processar
    links = [
        "https://www.cifraclub.com.br/catolicas/eis-me-aqui-senhor/",
        "https://www.cifraclub.com.br/flavio-vitor-jr/enquanto-eu-te-adoro-3/#key=3",
        "https://www.cifraclub.com.br/adriana/guardioes/#font=19",
        "https://www.cifraclub.com.br/comunidade-catolica-shalom/muito-perdoais/#key=3",
        "https://www.cifraclub.com.br/comunidade-catolica-shalom/gloria-na-danca-da-vida/",
        "https://www.cifraclub.com.br/banda-capella/aleluia/simplificada.html",
        "https://www.cifraclub.com.br/simone-medeiros/voce-aceita/#font=16",
        "https://www.cifraclub.com.br/ministerio-amor-e-adoracao/pao-e-vinho/simplificada.html",
        "https://www.cifraclub.com.br/ministerio-agua-viva/santo/",
        "https://www.cifraclub.com.br/frei-gilson/cordeiro/#font=16",
        "https://www.cifraclub.com.br/toca-de-assis/rumo-ao-altar/#font=16",
        "https://www.cifraclub.com.br/frei-gilson/minha-familia-e-uma-bencao/#font=19&key=7",
    ]

    # Processar os links e gerar documentos
    # Opções de formato: "txt", "html", "docx" ou "ambos"
    processar_links(links, formato="docx")


if __name__ == "__main__":
    main()

