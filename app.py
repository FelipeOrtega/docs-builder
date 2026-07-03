"""
Aplicação desktop PySide6 para geração de cifras — Wizard de 4 etapas.
"""

import sys
import os
from datetime import datetime

from PySide6.QtWidgets import (
    QApplication, QMainWindow, QWidget, QStackedWidget,
    QVBoxLayout, QHBoxLayout, QLabel, QPushButton,
    QTextEdit, QPlainTextEdit, QProgressBar, QScrollArea,
    QFrame, QComboBox, QLineEdit, QFileDialog, QSizePolicy,
    QSpacerItem,
)
from PySide6.QtCore import Qt, QThread, Signal, QSize
from PySide6.QtGui import QFont, QDesktopServices
from PySide6.QtCore import QUrl

from cifra_scraper import (
    criar_driver, buscar_url_cifraclub, extrair_cifra,
    gerar_documento_docx, transpor_cifra, transpor_acorde,
    NOTAS_SHARP, ENHARMONICOS,
)

# ---------------------------------------------------------------------------
# Estilos globais
# ---------------------------------------------------------------------------
QSS = """
QMainWindow, QWidget#root {
    background-color: #1e1e2e;
    color: #cdd6f4;
}

QWidget {
    background-color: #1e1e2e;
    color: #cdd6f4;
    font-family: "Segoe UI", "Ubuntu", sans-serif;
    font-size: 14px;
}

QLabel#titulo_etapa {
    font-size: 22px;
    font-weight: bold;
    color: #FF7700;
    padding-bottom: 6px;
}

QLabel#subtitulo {
    font-size: 13px;
    color: #a6adc8;
}

QTextEdit, QPlainTextEdit, QLineEdit {
    background-color: #313244;
    color: #cdd6f4;
    border: 1px solid #45475a;
    border-radius: 6px;
    padding: 6px;
    selection-background-color: #FF7700;
}

QTextEdit:focus, QPlainTextEdit:focus, QLineEdit:focus {
    border: 1px solid #FF7700;
}

QPushButton {
    background-color: #FF7700;
    color: #1e1e2e;
    border: none;
    border-radius: 6px;
    padding: 8px 22px;
    font-weight: bold;
    font-size: 14px;
}

QPushButton:hover {
    background-color: #FF9933;
}

QPushButton:pressed {
    background-color: #CC5500;
}

QPushButton:disabled {
    background-color: #45475a;
    color: #6c7086;
}

QPushButton#btn_secundario {
    background-color: #313244;
    color: #cdd6f4;
    border: 1px solid #45475a;
}

QPushButton#btn_secundario:hover {
    background-color: #45475a;
}

QPushButton#btn_remover {
    background-color: #f38ba8;
    color: #1e1e2e;
}

QPushButton#btn_remover:hover {
    background-color: #f5a9b8;
}

QPushButton#btn_confirmar {
    background-color: #a6e3a1;
    color: #1e1e2e;
}

QPushButton#btn_confirmar:hover {
    background-color: #b9f0b4;
}

QProgressBar {
    border: 1px solid #45475a;
    border-radius: 6px;
    text-align: center;
    background-color: #313244;
    color: #cdd6f4;
    height: 22px;
}

QProgressBar::chunk {
    background-color: #FF7700;
    border-radius: 5px;
}

QComboBox {
    background-color: #313244;
    color: #cdd6f4;
    border: 1px solid #45475a;
    border-radius: 6px;
    padding: 4px 10px;
    min-width: 80px;
}

QComboBox:focus {
    border: 1px solid #FF7700;
}

QComboBox QAbstractItemView {
    background-color: #313244;
    color: #cdd6f4;
    selection-background-color: #FF7700;
    selection-color: #1e1e2e;
    border: 1px solid #45475a;
}

QScrollArea {
    background-color: #1e1e2e;
    border: none;
}

QScrollBar:vertical {
    background: #313244;
    width: 10px;
    border-radius: 5px;
}

QScrollBar::handle:vertical {
    background: #585b70;
    border-radius: 5px;
    min-height: 20px;
}

QScrollBar::add-line:vertical, QScrollBar::sub-line:vertical {
    height: 0px;
}

QFrame#card {
    background-color: #313244;
    border: 1px solid #45475a;
    border-radius: 10px;
    padding: 10px;
}

QFrame#card_confirmado {
    background-color: #2a3d2a;
    border: 1px solid #a6e3a1;
    border-radius: 10px;
    padding: 10px;
}

QLabel#badge_tom {
    background-color: #FF7700;
    color: #1e1e2e;
    border-radius: 8px;
    padding: 2px 10px;
    font-weight: bold;
    font-size: 13px;
}

QLabel#label_semitons {
    color: #a6e3a1;
    font-size: 13px;
    font-weight: bold;
}
"""


# ---------------------------------------------------------------------------
# Thread de busca
# ---------------------------------------------------------------------------
class TrabalhadorBusca(QThread):
    progresso = Signal(str)
    cifra_encontrada = Signal(dict)
    concluido = Signal()
    erro = Signal(str)

    def __init__(self, lista_musicas: list[str]):
        super().__init__()
        self.lista_musicas = lista_musicas
        self._cancelado = False

    def cancelar(self):
        self._cancelado = True

    def run(self):
        driver = None
        try:
            self.progresso.emit("Iniciando navegador…")
            driver = criar_driver()

            for musica in self.lista_musicas:
                if self._cancelado:
                    break

                self.progresso.emit(f"Buscando: {musica}…")

                url = buscar_url_cifraclub(musica)
                if not url:
                    self.erro.emit(f"Não encontrado: {musica}")
                    continue

                self.progresso.emit(f"Extraindo cifra: {musica}…")
                titulo, artista, cifra, tom = extrair_cifra(url, driver)

                if titulo == "Erro":
                    self.erro.emit(f"Erro ao extrair: {musica}")
                    continue

                self.cifra_encontrada.emit({
                    "nome_buscado": musica,
                    "titulo": titulo,
                    "artista": artista,
                    "cifra": cifra,
                    "tom": tom,
                    "url": url,
                })

        except Exception as e:
            self.erro.emit(f"Erro inesperado: {str(e)}")
        finally:
            if driver:
                try:
                    driver.quit()
                except Exception:
                    pass
            self.concluido.emit()


# ---------------------------------------------------------------------------
# Etapa 1 — Entrada de músicas
# ---------------------------------------------------------------------------
class Etapa1Widget(QWidget):
    busca_iniciada = Signal(list)

    def __init__(self):
        super().__init__()
        self._trabalhador: TrabalhadorBusca | None = None
        self._resultados: list[dict] = []
        self._setup_ui()

    def _setup_ui(self):
        layout = QVBoxLayout(self)
        layout.setSpacing(14)
        layout.setContentsMargins(30, 20, 30, 20)

        titulo = QLabel("Informe as Músicas")
        titulo.setObjectName("titulo_etapa")
        layout.addWidget(titulo)

        sub = QLabel("Cole a lista de músicas (uma por linha). Pode incluir o nome do artista.")
        sub.setObjectName("subtitulo")
        sub.setWordWrap(True)
        layout.addWidget(sub)

        self.text_musicas = QTextEdit()
        self.text_musicas.setPlaceholderText(
            "Ex:\nBohemian Rhapsody Queen\nHotel California Eagles\nBlack Beatles Rae Sremmurd"
        )
        self.text_musicas.setMinimumHeight(160)
        layout.addWidget(self.text_musicas)

        btn_row = QHBoxLayout()
        self.btn_buscar = QPushButton("🔍 Buscar Cifras")
        self.btn_buscar.setMinimumHeight(42)
        self.btn_buscar.clicked.connect(self._iniciar_busca)
        btn_row.addStretch()
        btn_row.addWidget(self.btn_buscar)
        layout.addLayout(btn_row)

        self.barra = QProgressBar()
        self.barra.setRange(0, 0)  # indeterminate
        self.barra.setVisible(False)
        layout.addWidget(self.barra)

        self.label_status = QLabel("")
        self.label_status.setObjectName("subtitulo")
        self.label_status.setWordWrap(True)
        layout.addWidget(self.label_status)

        layout.addStretch()

    def _iniciar_busca(self):
        texto = self.text_musicas.toPlainText().strip()
        if not texto:
            self.label_status.setText("⚠️ Informe ao menos uma música.")
            return

        musicas = [l.strip() for l in texto.splitlines() if l.strip()]
        self._resultados = []
        self.btn_buscar.setEnabled(False)
        self.barra.setVisible(True)
        self.label_status.setText("Iniciando…")

        self._trabalhador = TrabalhadorBusca(musicas)
        self._trabalhador.progresso.connect(self._on_progresso)
        self._trabalhador.cifra_encontrada.connect(self._on_cifra)
        self._trabalhador.erro.connect(self._on_erro)
        self._trabalhador.concluido.connect(self._on_concluido)
        self._trabalhador.start()

    def _on_progresso(self, msg: str):
        self.label_status.setText(msg)

    def _on_cifra(self, dado: dict):
        self._resultados.append(dado)

    def _on_erro(self, msg: str):
        self.label_status.setText(f"⚠️ {msg}")

    def _on_concluido(self):
        self.barra.setVisible(False)
        self.btn_buscar.setEnabled(True)
        if self._resultados:
            self.label_status.setText(
                f"✅ {len(self._resultados)} cifra(s) encontrada(s). Avançando…"
            )
            self.busca_iniciada.emit(self._resultados)
        else:
            self.label_status.setText("❌ Nenhuma cifra encontrada. Tente outros nomes.")

    def resetar(self):
        self.text_musicas.clear()
        self.label_status.setText("")
        self.barra.setVisible(False)
        self.btn_buscar.setEnabled(True)
        self._resultados = []


# ---------------------------------------------------------------------------
# Card de música — Etapa 2
# ---------------------------------------------------------------------------
class CardCifra(QFrame):
    confirmado = Signal(dict)
    removido = Signal()

    def __init__(self, dado: dict):
        super().__init__()
        self.setObjectName("card")
        self.dado = dict(dado)
        self._confirmado = False
        self._setup_ui()

    def _setup_ui(self):
        layout = QVBoxLayout(self)
        layout.setSpacing(8)
        layout.setContentsMargins(14, 14, 14, 14)

        # Cabeçalho
        header = QHBoxLayout()
        nome_label = QLabel(f"<b>{self.dado['titulo']}</b> — {self.dado['artista']}")
        nome_label.setStyleSheet("font-size: 15px; color: #cdd6f4;")
        header.addWidget(nome_label)
        header.addStretch()
        tom_label = QLabel(f"Tom: {self.dado['tom']}")
        tom_label.setObjectName("badge_tom")
        header.addWidget(tom_label)
        layout.addLayout(header)

        # URL
        url_layout = QHBoxLayout()
        url_label = QLabel("URL:")
        url_label.setStyleSheet("color: #a6adc8; font-size: 12px;")
        url_layout.addWidget(url_label)
        self.url_edit = QLineEdit(self.dado["url"])
        self.url_edit.setStyleSheet("font-size: 12px;")
        self.url_edit.setPlaceholderText("Cole uma URL alternativa aqui…")
        url_layout.addWidget(self.url_edit)
        layout.addLayout(url_layout)

        # Preview cifra
        preview_label = QLabel("Preview (primeiras 15 linhas):")
        preview_label.setStyleSheet("color: #a6adc8; font-size: 12px;")
        layout.addWidget(preview_label)

        linhas_preview = self.dado["cifra"].split("\n")[:15]
        preview_txt = "\n".join(linhas_preview)
        self.preview = QPlainTextEdit(preview_txt)
        self.preview.setReadOnly(True)
        self.preview.setMaximumHeight(130)
        self.preview.setFont(QFont("Courier New", 11))
        layout.addWidget(self.preview)

        # Botões
        btn_row = QHBoxLayout()
        btn_row.addStretch()
        self.btn_confirmar = QPushButton("✅ Confirmar")
        self.btn_confirmar.setObjectName("btn_confirmar")
        self.btn_confirmar.clicked.connect(self._confirmar)
        btn_row.addWidget(self.btn_confirmar)
        self.btn_remover = QPushButton("❌ Remover")
        self.btn_remover.setObjectName("btn_remover")
        self.btn_remover.clicked.connect(self.removido.emit)
        btn_row.addWidget(self.btn_remover)
        layout.addLayout(btn_row)

    def _confirmar(self):
        self._confirmado = True
        self.dado["url"] = self.url_edit.text().strip() or self.dado["url"]
        self.setObjectName("card_confirmado")
        self.setStyleSheet("")  # força re-apply do QSS pelo nome
        self.btn_confirmar.setEnabled(False)
        self.btn_remover.setEnabled(False)
        self.confirmado.emit(self.dado)

    def esta_confirmado(self) -> bool:
        return self._confirmado


# ---------------------------------------------------------------------------
# Etapa 2 — Confirmar cifras
# ---------------------------------------------------------------------------
class Etapa2Widget(QWidget):
    proximo_clicado = Signal(list)

    def __init__(self):
        super().__init__()
        self._cards: list[CardCifra] = []
        self._confirmados: list[dict] = []
        self._setup_ui()

    def _setup_ui(self):
        outer = QVBoxLayout(self)
        outer.setSpacing(10)
        outer.setContentsMargins(30, 20, 30, 20)

        titulo = QLabel("Confirme as Cifras Encontradas")
        titulo.setObjectName("titulo_etapa")
        outer.addWidget(titulo)

        sub = QLabel(
            "Verifique cada cifra encontrada. Confirme as corretas ou forneça uma URL alternativa."
        )
        sub.setObjectName("subtitulo")
        sub.setWordWrap(True)
        outer.addWidget(sub)

        # Área rolável para os cards
        self.scroll = QScrollArea()
        self.scroll.setWidgetResizable(True)
        self.scroll.setHorizontalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAlwaysOff)
        self.cards_container = QWidget()
        self.cards_layout = QVBoxLayout(self.cards_container)
        self.cards_layout.setSpacing(12)
        self.cards_layout.setContentsMargins(0, 0, 0, 0)
        self.cards_layout.addStretch()
        self.scroll.setWidget(self.cards_container)
        outer.addWidget(self.scroll, stretch=1)

        btn_row = QHBoxLayout()
        btn_row.addStretch()
        self.btn_proximo = QPushButton("Próximo →")
        self.btn_proximo.setEnabled(False)
        self.btn_proximo.setMinimumHeight(42)
        self.btn_proximo.clicked.connect(self._avancar)
        btn_row.addWidget(self.btn_proximo)
        outer.addLayout(btn_row)

    def carregar(self, dados: list[dict]):
        # Limpar cards anteriores
        for card in self._cards:
            card.setParent(None)
        self._cards.clear()
        self._confirmados.clear()
        self.btn_proximo.setEnabled(False)

        # Remove stretch temporariamente
        stretch_item = self.cards_layout.takeAt(self.cards_layout.count() - 1)

        for dado in dados:
            card = CardCifra(dado)
            card.confirmado.connect(self._on_confirmado)
            card.removido.connect(lambda c=card: self._remover_card(c))
            self._cards.append(card)
            self.cards_layout.addWidget(card)

        self.cards_layout.addStretch()

    def _on_confirmado(self, dado: dict):
        self._confirmados.append(dado)
        self.btn_proximo.setEnabled(len(self._confirmados) > 0)

    def _remover_card(self, card: CardCifra):
        if card in self._cards:
            self._cards.remove(card)
        # Se estava confirmado, remover dos confirmados
        self._confirmados = [d for d in self._confirmados if d is not card.dado]
        card.setParent(None)
        self.btn_proximo.setEnabled(len(self._confirmados) > 0)

    def _avancar(self):
        if self._confirmados:
            self.proximo_clicado.emit(list(self._confirmados))


# ---------------------------------------------------------------------------
# Card de tom — Etapa 3
# ---------------------------------------------------------------------------
class CardTom(QFrame):
    def __init__(self, dado: dict):
        super().__init__()
        self.setObjectName("card")
        self.dado = dict(dado)
        self._tom_original = dado["tom"]
        # Normalizar enharmonicos
        tom_limpo = self._tom_original.split("/")[0].rstrip("m").strip()
        tom_limpo = ENHARMONICOS.get(tom_limpo, tom_limpo)
        self._idx_original = NOTAS_SHARP.index(tom_limpo) if tom_limpo in NOTAS_SHARP else 0
        self._setup_ui()

    def _setup_ui(self):
        layout = QVBoxLayout(self)
        layout.setSpacing(8)
        layout.setContentsMargins(14, 14, 14, 14)

        header = QHBoxLayout()
        nome = QLabel(f"<b>{self.dado['titulo']}</b> — {self.dado['artista']}")
        nome.setStyleSheet("font-size: 15px;")
        header.addWidget(nome)
        header.addStretch()
        self.badge = QLabel(f"Tom: {self._tom_original}")
        self.badge.setObjectName("badge_tom")
        header.addWidget(self.badge)
        layout.addLayout(header)

        controles = QHBoxLayout()
        controles.addWidget(QLabel("Novo tom:"))
        self.combo = QComboBox()
        self.combo.addItems(NOTAS_SHARP)
        # Selecionar o tom original
        idx = self._idx_original
        self.combo.setCurrentIndex(idx)
        self.combo.currentIndexChanged.connect(self._on_tom_mudou)
        controles.addWidget(self.combo)

        self.label_semitons = QLabel("")
        self.label_semitons.setObjectName("label_semitons")
        controles.addWidget(self.label_semitons)
        controles.addStretch()
        layout.addLayout(controles)

    def _on_tom_mudou(self, idx: int):
        semitons = (idx - self._idx_original) % 12
        if semitons == 0:
            self.label_semitons.setText("")
            self.badge.setText(f"Tom: {self._tom_original}")
        else:
            sinal = "+" if semitons <= 6 else "-"
            dist = semitons if semitons <= 6 else 12 - semitons
            self.label_semitons.setText(f"{sinal}{dist} semitom(s)")
            novo_tom = NOTAS_SHARP[idx]
            self.badge.setText(f"Tom: {novo_tom}")

    def obter_dado_transposto(self) -> dict:
        idx = self.combo.currentIndex()
        semitons = (idx - self._idx_original) % 12
        cifra_transposta = transpor_cifra(self.dado["cifra"], semitons)
        resultado = dict(self.dado)
        resultado["cifra"] = cifra_transposta
        resultado["tom"] = NOTAS_SHARP[idx]
        return resultado


# ---------------------------------------------------------------------------
# Etapa 3 — Definir tons
# ---------------------------------------------------------------------------
class Etapa3Widget(QWidget):
    gerar_clicado = Signal(list)

    def __init__(self):
        super().__init__()
        self._cards: list[CardTom] = []
        self._setup_ui()

    def _setup_ui(self):
        outer = QVBoxLayout(self)
        outer.setSpacing(10)
        outer.setContentsMargins(30, 20, 30, 20)

        titulo = QLabel("Defina o Tom de Cada Música")
        titulo.setObjectName("titulo_etapa")
        outer.addWidget(titulo)

        sub = QLabel("Escolha o tom desejado para cada música. O deslocamento em semitons é calculado automaticamente.")
        sub.setObjectName("subtitulo")
        sub.setWordWrap(True)
        outer.addWidget(sub)

        self.scroll = QScrollArea()
        self.scroll.setWidgetResizable(True)
        self.scroll.setHorizontalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAlwaysOff)
        self.container = QWidget()
        self.cards_layout = QVBoxLayout(self.container)
        self.cards_layout.setSpacing(12)
        self.cards_layout.setContentsMargins(0, 0, 0, 0)
        self.cards_layout.addStretch()
        self.scroll.setWidget(self.container)
        outer.addWidget(self.scroll, stretch=1)

        btn_row = QHBoxLayout()
        btn_row.addStretch()
        self.btn_gerar = QPushButton("📄 Gerar Documento")
        self.btn_gerar.setMinimumHeight(42)
        self.btn_gerar.clicked.connect(self._gerar)
        btn_row.addWidget(self.btn_gerar)
        outer.addLayout(btn_row)

    def carregar(self, confirmados: list[dict]):
        for card in self._cards:
            card.setParent(None)
        self._cards.clear()

        stretch = self.cards_layout.takeAt(self.cards_layout.count() - 1)

        for dado in confirmados:
            card = CardTom(dado)
            self._cards.append(card)
            self.cards_layout.addWidget(card)

        self.cards_layout.addStretch()

    def _gerar(self):
        dados = [c.obter_dado_transposto() for c in self._cards]
        self.gerar_clicado.emit(dados)


# ---------------------------------------------------------------------------
# Etapa 4 — Resultado
# ---------------------------------------------------------------------------
class Etapa4Widget(QWidget):
    reiniciar_clicado = Signal()

    def __init__(self):
        super().__init__()
        self._caminho_arquivo = ""
        self._setup_ui()

    def _setup_ui(self):
        layout = QVBoxLayout(self)
        layout.setSpacing(16)
        layout.setContentsMargins(30, 30, 30, 30)

        titulo = QLabel("🎉 Documento Gerado!")
        titulo.setObjectName("titulo_etapa")
        titulo.setAlignment(Qt.AlignmentFlag.AlignCenter)
        layout.addWidget(titulo)

        self.label_resumo = QLabel("")
        self.label_resumo.setObjectName("subtitulo")
        self.label_resumo.setWordWrap(True)
        self.label_resumo.setAlignment(Qt.AlignmentFlag.AlignCenter)
        layout.addWidget(self.label_resumo)

        self.lista_widget = QPlainTextEdit()
        self.lista_widget.setReadOnly(True)
        self.lista_widget.setMaximumHeight(200)
        layout.addWidget(self.lista_widget)

        self.label_caminho = QLabel("")
        self.label_caminho.setWordWrap(True)
        self.label_caminho.setStyleSheet("color: #a6e3a1; font-size: 13px;")
        self.label_caminho.setAlignment(Qt.AlignmentFlag.AlignCenter)
        layout.addWidget(self.label_caminho)

        btn_row = QHBoxLayout()
        btn_row.addStretch()
        self.btn_abrir = QPushButton("📂 Abrir Documento")
        self.btn_abrir.clicked.connect(self._abrir)
        btn_row.addWidget(self.btn_abrir)
        self.btn_nova = QPushButton("🔄 Nova Lista")
        self.btn_nova.setObjectName("btn_secundario")
        self.btn_nova.clicked.connect(self.reiniciar_clicado.emit)
        btn_row.addWidget(self.btn_nova)
        btn_row.addStretch()
        layout.addLayout(btn_row)

        layout.addStretch()

    def mostrar(self, caminho: str, dados: list[dict]):
        self._caminho_arquivo = caminho
        self.label_resumo.setText(f"{len(dados)} música(s) incluída(s) no documento.")
        linhas = [f"  {i+1}. {d['titulo']} — {d['artista']}  (Tom: {d['tom']})"
                  for i, d in enumerate(dados)]
        self.lista_widget.setPlainText("\n".join(linhas))
        self.label_caminho.setText(f"📁 {caminho}")

    def _abrir(self):
        if self._caminho_arquivo and os.path.exists(self._caminho_arquivo):
            QDesktopServices.openUrl(QUrl.fromLocalFile(self._caminho_arquivo))


# ---------------------------------------------------------------------------
# Janela principal
# ---------------------------------------------------------------------------
class MainWindow(QMainWindow):
    def __init__(self):
        super().__init__()
        self.setWindowTitle("🎸 Gerador de Cifras")
        self.setMinimumSize(820, 650)
        self._confirmados: list[dict] = []
        self._setup_ui()

    def _setup_ui(self):
        central = QWidget()
        central.setObjectName("root")
        self.setCentralWidget(central)

        main_layout = QVBoxLayout(central)
        main_layout.setContentsMargins(0, 0, 0, 0)
        main_layout.setSpacing(0)

        # Barra de progresso de etapas
        self.barra_etapas = self._criar_barra_etapas()
        main_layout.addWidget(self.barra_etapas)

        # Stack de etapas
        self.stack = QStackedWidget()
        self.etapa1 = Etapa1Widget()
        self.etapa2 = Etapa2Widget()
        self.etapa3 = Etapa3Widget()
        self.etapa4 = Etapa4Widget()

        self.stack.addWidget(self.etapa1)
        self.stack.addWidget(self.etapa2)
        self.stack.addWidget(self.etapa3)
        self.stack.addWidget(self.etapa4)
        main_layout.addWidget(self.stack)

        # Conexões
        self.etapa1.busca_iniciada.connect(self._ir_etapa2)
        self.etapa2.proximo_clicado.connect(self._ir_etapa3)
        self.etapa3.gerar_clicado.connect(self._gerar_e_ir_etapa4)
        self.etapa4.reiniciar_clicado.connect(self._reiniciar)

    def _criar_barra_etapas(self) -> QWidget:
        widget = QWidget()
        widget.setStyleSheet("background-color: #181825; border-bottom: 1px solid #45475a;")
        widget.setFixedHeight(52)
        layout = QHBoxLayout(widget)
        layout.setContentsMargins(20, 0, 20, 0)

        etapas = ["1. Músicas", "2. Confirmar", "3. Tons", "4. Documento"]
        self._labels_etapas: list[QLabel] = []
        for i, nome in enumerate(etapas):
            lbl = QLabel(nome)
            lbl.setAlignment(Qt.AlignmentFlag.AlignCenter)
            lbl.setFixedWidth(130)
            lbl.setStyleSheet("color: #585b70; font-size: 13px; font-weight: bold;")
            self._labels_etapas.append(lbl)
            layout.addWidget(lbl)
            if i < len(etapas) - 1:
                sep = QLabel("›")
                sep.setStyleSheet("color: #45475a; font-size: 18px;")
                layout.addWidget(sep)

        layout.addStretch()
        self._atualizar_barra(0)
        return widget

    def _atualizar_barra(self, idx_ativo: int):
        for i, lbl in enumerate(self._labels_etapas):
            if i == idx_ativo:
                lbl.setStyleSheet("color: #FF7700; font-size: 13px; font-weight: bold;")
            elif i < idx_ativo:
                lbl.setStyleSheet("color: #a6e3a1; font-size: 13px; font-weight: bold;")
            else:
                lbl.setStyleSheet("color: #585b70; font-size: 13px; font-weight: bold;")

    def _ir_etapa2(self, dados: list[dict]):
        self.etapa2.carregar(dados)
        self.stack.setCurrentIndex(1)
        self._atualizar_barra(1)

    def _ir_etapa3(self, confirmados: list[dict]):
        self._confirmados = confirmados
        self.etapa3.carregar(confirmados)
        self.stack.setCurrentIndex(2)
        self._atualizar_barra(2)

    def _gerar_e_ir_etapa4(self, dados: list[dict]):
        # Perguntar onde salvar
        timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        nome_padrao = os.path.join(
            os.path.expanduser("~"), f"cifras_{timestamp}.docx"
        )
        caminho, _ = QFileDialog.getSaveFileName(
            self,
            "Salvar documento",
            nome_padrao,
            "Documentos Word (*.docx)",
        )
        if not caminho:
            return  # usuário cancelou

        # Montar lista de tuplas para gerar_documento_docx
        cifras_para_doc = [(d["titulo"], d["artista"], d["cifra"]) for d in dados]
        try:
            gerar_documento_docx(cifras_para_doc, caminho)
        except Exception as e:
            self.etapa3.btn_gerar.setEnabled(True)
            from PySide6.QtWidgets import QMessageBox
            QMessageBox.critical(self, "Erro", f"Falha ao gerar documento:\n{e}")
            return

        self.etapa4.mostrar(caminho, dados)
        self.stack.setCurrentIndex(3)
        self._atualizar_barra(3)

    def _reiniciar(self):
        self.etapa1.resetar()
        self.stack.setCurrentIndex(0)
        self._atualizar_barra(0)


# ---------------------------------------------------------------------------
# Ponto de entrada
# ---------------------------------------------------------------------------
if __name__ == "__main__":
    app = QApplication(sys.argv)
    app.setStyleSheet(QSS)
    window = MainWindow()
    window.show()
    sys.exit(app.exec())
