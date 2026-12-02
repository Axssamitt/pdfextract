#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Extrator Profissional de PDF → CSV/XLSX com OCR
================================================
Ferramenta gráfica para extração estruturada de dados tabulares de PDFs,
com suporte a OCR para PDFs escaneados, definição visual de zonas de
extração, filtros inteligentes e exportação para múltiplos formatos.

Autor: Baseado em colx.py original
Licença: Livre para uso e modificação
"""

from __future__ import annotations

import sys
import os
import csv
import logging
import importlib.util
import re
import subprocess
from dataclasses import dataclass, field
from typing import Optional, List, Tuple, Pattern

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s [%(levelname)s] %(message)s",
    datefmt="%H:%M:%S",
)
logger = logging.getLogger("colx")

APP_NAME = "Extrator PDF → CSV/XLSX"
APP_VERSION = "3.1.2"
WINDOW_CONFIG_SIZE = (560, 640)
WINDOW_SELECTOR_SIZE = (1200, 850)
CANVAS_MAX_WIDTH = 1400
RENDER_DPI = 300
OCR_DPI = 300
DEFAULT_X_TOLERANCE = 3
DEFAULT_Y_TOLERANCE = 3
DEFAULT_LINE_GROUP_TOLERANCE = 5
HOVER_THRESHOLD = 10
MIN_DRAG_SIZE = 5

COLOR_COLUNA = "red"
COLOR_LIMITE_Y = "blue"
COLOR_EXCLUSAO = "darkorange"
COLOR_CABECALHO = "green"
COLOR_HOVER = "orange"
COLOR_BG_SCROLL = "#e0e0e0"
COLOR_BTN_PRIMARY = "#2e7d32"

DEPENDENCIAS = {
    "PyQt6": "PyQt6 (Interface gráfica)",
    "pdfplumber": "pdfplumber (Leitura de PDF)",
    "PIL": "Pillow (Renderização de imagem)",
}
DEPENDENCIAS_OCR = {"pytesseract": "pytesseract (OCR)"}


def verificar_dependencias() -> bool:
    faltando = [
        nome_pip
        for modulo, nome_pip in DEPENDENCIAS.items()
        if importlib.util.find_spec(modulo.split()[0]) is None
    ]
    if faltando:
        print("\n[ERRO] Dependências ausentes:\n")
        for dep in faltando:
            print(f"  • {dep}")
        print("\nComo resolver:\n  pip install PyQt6 pdfplumber pillow openpyxl")
        return False
    return True


def verificar_openpyxl() -> bool:
    if importlib.util.find_spec("openpyxl") is None:
        logger.error("openpyxl não encontrado — necessário para exportar XLSX.")
        return False
    return True


def verificar_ocr() -> bool:
    """Verifica se pytesseract + binário Tesseract estão disponíveis."""
    if importlib.util.find_spec("pytesseract") is None:
        logger.warning("pytesseract não instalado (pip install pytesseract)")
        return False
    try:
        import pytesseract
        # Garante que o binário empacotado/instalado está apontado (Windows)
        if sys.platform == "win32":
            caminho_padrao = r"C:\Program Files\Tesseract-OCR\tesseract.exe"
            if os.path.isfile(caminho_padrao) and not pytesseract.pytesseract.tesseract_cmd:
                pytesseract.pytesseract.tesseract_cmd = caminho_padrao
        pytesseract.get_tesseract_version()
        return True
    except Exception as e:
        logger.warning(f"Tesseract OCR não encontrado no sistema: {e}")
        return False


def instalar_tesseract_windows() -> bool:
    """
    Instala o Tesseract OCR via winget (Windows).
    Sem detecção de SO — chamada direta. Se executada no Linux,
    winget não será encontrado e a mensagem orienta instalação manual.
    """
    try:
        # Verifica se winget existe
        try:
            check = subprocess.run(
                ["where", "winget"], capture_output=True, text=True, timeout=10
            )
        except FileNotFoundError:
            check = None
        if check is None or check.returncode != 0:
            QMessageBox.warning(
                None, "winget não encontrado",
                "O winget não foi encontrado neste sistema.\n\n"
                "━━━ Windows ━━━\n"
                "Atualize o Windows ou instale manualmente:\n"
                "  https://github.com/UB-Mannheim/tesseract/wiki\n\n"
                "━━━ Linux ━━━\n"
                "  sudo apt install tesseract-ocr tesseract-ocr-por"
            )
            return False

        cmd = [
            "winget", "install", "-e",
            "--id", "tesseract-ocr.tesseract",
            "--silent",
            "--accept-package-agreements",
            "--accept-source-agreements",
        ]
        logger.info("Executando: %s", " ".join(cmd))
        resultado = subprocess.run(
            cmd, capture_output=True, text=True, timeout=600
        )

        if resultado.returncode != 0:
            logger.error("winget falhou: %s", resultado.stderr)
            QMessageBox.critical(
                None, "Falha na instalação",
                f"O winget retornou erro:\n\n{resultado.stderr[:800]}\n\n"
                "Alternativa: instale manualmente por\n"
                "  https://github.com/UB-Mannheim/tesseract/wiki"
            )
            return False

        # winget NÃO adiciona ao PATH — aponta pytesseract para o caminho padrão
        caminho_padrao = r"C:\Program Files\Tesseract-OCR\tesseract.exe"
        if os.path.isfile(caminho_padrao):
            import pytesseract
            pytesseract.pytesseract.tesseract_cmd = caminho_padrao
            logger.info("Tesseract configurado em: %s", caminho_padrao)
        else:
            logger.warning(
                "Tesseract instalado, mas binário não encontrado em %s",
                caminho_padrao,
            )

        return True

    except subprocess.TimeoutExpired:
        QMessageBox.warning(
            None, "Timeout",
            "A instalação demorou mais de 10 minutos e foi abortada."
        )
        return False
    except Exception as e:
        logger.exception("Erro inesperado ao instalar Tesseract")
        QMessageBox.critical(None, "Erro", f"Erro inesperado:\n{e}")
        return False


if not verificar_dependencias():
    sys.exit(1)

from PyQt6.QtWidgets import (
    QApplication, QWidget, QDialog, QVBoxLayout, QHBoxLayout,
    QLabel, QLineEdit, QPushButton, QRadioButton, QButtonGroup,
    QCheckBox, QFileDialog, QMessageBox, QScrollArea, QListWidget,
    QProgressBar, QGroupBox, QSpinBox, QFrame,
)
from PyQt6.QtGui import (
    QPixmap, QPainter, QColor, QPen, QBrush, QFont, QImage, QGuiApplication,
)
from PyQt6.QtCore import Qt, QPoint, QRect, QThread, pyqtSignal
import pdfplumber
from PIL import Image

# ----------------------------------------------------------------------
# Regex de datas
# ----------------------------------------------------------------------
REGEX_DATA_AUTO = re.compile(
    r'^(?:\d{1,2}[/.\-]\d{1,2}(?:[/.\-]\d{2,4})?'
    r'|\d{1,2}\s+(?:seg|ter|qua|qui|sex|s[áa]b|dom)\b'
    r'|\d{1,2}\s+de\s+\S+'
    r'|\d{1,2}\s*[-–—]'
    r'|\d{1,2}(?=\s|$))',
    re.IGNORECASE | re.UNICODE,
)


def _corpo_mascara(mascara: str) -> str:
    regex = re.escape(mascara)
    regex = re.sub(r'[dD]{2}', r'\d{2}', regex)
    regex = re.sub(r'[yY]{4}|[aA]{4}', r'\d{4}', regex)
    regex = re.sub(r'[yY]{2}|[aA]{2}', r'\d{2}', regex)
    regex = re.sub(r'[mM]{4}', r'[a-zA-ZáàâãéèêíïóôõúüçÇÁÀÂÃÉÈÊÍÏÓÔÕÚÜ]{4,}', regex)
    regex = re.sub(r'[mM]{3}', r'[a-zA-ZáàâãéèêíïóôõúüçÇÁÀÂÃÉÈÊÍÏÓÔÕÚÜ]{3}', regex)
    regex = re.sub(r'[mM]{2}', r'\d{2}', regex)
    return regex


def converter_mascaras_para_regex(mascaras_str: str) -> Optional[Pattern]:
    partes = [m.strip() for m in re.split(r'[,;]', mascaras_str) if m.strip()]
    if not partes:
        return None
    if len(partes) == 1:
        return re.compile(r'^' + _corpo_mascara(partes[0]))
    corpos = [_corpo_mascara(m) for m in partes]
    return re.compile(r'^(?:' + '|'.join(corpos) + ')')


def parse_paginas(pag_str: str) -> Tuple[int, int]:
    pag_inicio, pag_fim = 1, 999999
    pag_str = (pag_str or "").strip()
    if pag_str and pag_str.lower() != "1-end":
        if "-" in pag_str:
            partes = pag_str.split("-")
            pag_inicio = int(partes[0])
            if partes[1].lower() != "end" and partes[1] != "":
                pag_fim = int(partes[1])
        else:
            pag_inicio = pag_fim = int(pag_str)
    return pag_inicio, pag_fim


def inferir_formato(caminho: str) -> str:
    return "xlsx" if caminho.lower().endswith(".xlsx") else "csv"


def garantir_extensao(caminho: str, formato: str) -> str:
    ext = ".xlsx" if formato == "xlsx" else ".csv"
    if caminho.lower().endswith(ext):
        return caminho
    for outra in (".csv", ".xlsx"):
        if caminho.lower().endswith(outra):
            caminho = caminho[: -len(outra)]
    return caminho + ext


# ----------------------------------------------------------------------
# Helpers de coluna
# ----------------------------------------------------------------------
def _word_esta_cortado(word: dict, limites_x: List[float]) -> bool:
    x0, x1 = word["x0"], word["x1"]
    return any(x0 < x < x1 for x in limites_x)


def _coluna_por_overlap(word: dict, limites: List[float]) -> int:
    x0, x1 = word["x0"], word["x1"]
    melhor_col, melhor_ov = 0, -1.0
    for i in range(len(limites) - 1):
        esq, drt = limites[i], limites[i + 1]
        ov = min(x1, drt) - max(x0, esq)
        if ov > melhor_ov:
            melhor_ov = ov
            melhor_col = i
    return melhor_col


# ----------------------------------------------------------------------
# Data classes
# ----------------------------------------------------------------------
@dataclass
class ExtracaoConfig:
    pdf_path: str
    output_path: str
    pag_inicio: int
    pag_fim: int
    regex_data: Optional[Pattern]
    formato: str
    usar_ocr: str = "auto"
    x_tolerance: int = DEFAULT_X_TOLERANCE
    y_tolerance: int = DEFAULT_Y_TOLERANCE
    line_group_tolerance: int = DEFAULT_LINE_GROUP_TOLERANCE


@dataclass
class MarcasVisuais:
    linhas_v: List[Tuple[float, float]] = field(default_factory=list)
    linhas_h: List[Tuple[float, float]] = field(default_factory=list)
    exclusoes: List[Tuple[QRect, QRect]] = field(default_factory=list)
    cabecalho: Optional[Tuple[QRect, QRect]] = None


# ----------------------------------------------------------------------
# OCR
# ----------------------------------------------------------------------
def pagina_tem_texto(pagina, min_caracteres: int = 50) -> bool:
    try:
        texto = pagina.extract_text()
        return texto is not None and len(texto.strip()) >= min_caracteres
    except Exception:
        return False


def extrair_texto_ocr(pagina, dpi: int = OCR_DPI) -> List[dict]:
    try:
        import pytesseract
        pil_img = pagina.to_image(resolution=dpi).original
        pil_img = pil_img.convert("L")

        # Fallback de idioma: por → eng (winget instala só inglês)
        try:
            langs = pytesseract.get_languages(config="")
            idioma = "por" if "por" in langs else ("eng" if "eng" in langs else "eng")
        except Exception:
            idioma = "por"

        dados_ocr = pytesseract.image_to_data(
            pil_img, output_type=pytesseract.Output.DICT, lang=idioma
        )

        palavras = []
        escala = pagina.width / pil_img.width
        for i in range(len(dados_ocr["text"])):
            texto = dados_ocr["text"][i].strip()
            if not texto:
                continue
            x0 = dados_ocr["left"][i]
            top = dados_ocr["top"][i]
            width = dados_ocr["width"][i]
            height = dados_ocr["height"][i]
            palavras.append({
                "text": texto,
                "x0": x0 * escala,
                "x1": (x0 + width) * escala,
                "top": top * escala,
                "bottom": (top + height) * escala,
            })
        return palavras
    except Exception as e:
        logger.error(f"Erro no OCR: {e}")
        return []


# ----------------------------------------------------------------------
# ConfigDialog
# ----------------------------------------------------------------------
class ConfigDialog(QDialog):
    def __init__(self) -> None:
        super().__init__()
        self.setWindowTitle(f"{APP_NAME} - Configuração")
        self.setFixedSize(*WINDOW_CONFIG_SIZE)
        self.resultado: Optional[ExtracaoConfig] = None
        self._init_ui()

    def _init_ui(self) -> None:
        layout = QVBoxLayout(self)
        layout.addWidget(QLabel("<b>Configure a extração antes de escolher as colunas:</b>"))

        grp_arq = QGroupBox("Arquivos")
        lay_arq = QVBoxLayout(grp_arq)

        h_pdf = QHBoxLayout()
        h_pdf.addWidget(QLabel("PDF de entrada:"))
        self.txt_pdf = QLineEdit()
        h_pdf.addWidget(self.txt_pdf)
        btn_pdf = QPushButton("Procurar...")
        btn_pdf.clicked.connect(self._escolher_pdf)
        h_pdf.addWidget(btn_pdf)
        lay_arq.addLayout(h_pdf)

        h_out = QHBoxLayout()
        h_out.addWidget(QLabel("Arquivo de saída:"))
        self.txt_out = QLineEdit()
        h_out.addWidget(self.txt_out)
        btn_out = QPushButton("Salvar como...")
        btn_out.clicked.connect(self._escolher_saida)
        h_out.addWidget(btn_out)
        lay_arq.addLayout(h_out)

        h_fmt = QHBoxLayout()
        h_fmt.addWidget(QLabel("Formato:"))
        self.rb_csv = QRadioButton("CSV (separado por ;)")
        self.rb_xlsx = QRadioButton("XLSX (Excel)")
        self.rb_csv.setChecked(True)
        self.rb_csv.toggled.connect(self._on_formato_change)
        h_fmt.addWidget(self.rb_csv)
        h_fmt.addWidget(self.rb_xlsx)
        h_fmt.addStretch()
        lay_arq.addLayout(h_fmt)
        layout.addWidget(grp_arq)

        grp_pag = QGroupBox("Intervalo de Páginas")
        lay_pag = QHBoxLayout(grp_pag)
        self.txt_pag = QLineEdit("1-end")
        self.txt_pag.setFixedWidth(120)
        lay_pag.addWidget(QLabel("Páginas:"))
        lay_pag.addWidget(self.txt_pag)
        lay_pag.addWidget(QLabel("(Ex.: 1-end, 5-30 ou 7)"))
        lay_pag.addStretch()
        layout.addWidget(grp_pag)

        grp_ocr = QGroupBox("Reconhecimento de Texto (OCR)")
        lay_ocr = QVBoxLayout(grp_ocr)
        self.rb_ocr_auto = QRadioButton("Automático (detecta PDFs escaneados)")
        self.rb_ocr_forcar = QRadioButton("Forçar OCR (sempre usar)")
        self.rb_ocr_nunca = QRadioButton("Nunca usar OCR (apenas texto selecionável)")
        self.rb_ocr_auto.setChecked(True)
        lay_ocr.addWidget(self.rb_ocr_auto)
        lay_ocr.addWidget(self.rb_ocr_forcar)
        lay_ocr.addWidget(self.rb_ocr_nunca)

        self.lbl_ocr_status = QLabel()
        lay_ocr.addWidget(self.lbl_ocr_status)

        self.btn_instalar_ocr = QPushButton("⬇ Instalar Tesseract automaticamente (Windows)")
        self.btn_instalar_ocr.setStyleSheet(
            "padding: 6px 12px; font-weight: bold; background-color: #1976d2; color: white;"
        )
        self.btn_instalar_ocr.clicked.connect(self._instalar_ocr_click)
        lay_ocr.addWidget(self.btn_instalar_ocr)

        # chama o "atualizar status" DEPOIS de criar todos os widgets
        self._atualizar_status_ocr()
        layout.addWidget(grp_ocr)

        grp_data = QGroupBox("Filtro de Linhas por Data")
        lay_data = QVBoxLayout(grp_data)
        self.chk_filtro = QCheckBox("Filtrar linhas que iniciem com data")
        self.chk_filtro.toggled.connect(self._toggle_filtro)
        lay_data.addWidget(self.chk_filtro)
        h_data = QHBoxLayout()
        h_data.addWidget(QLabel("Máscara(s):"))
        self.txt_data = QLineEdit("dd/mm/aaaa")
        self.txt_data.setEnabled(False)
        h_data.addWidget(self.txt_data)
        lay_data.addLayout(h_data)
        self.chk_auto = QCheckBox("Detecção automática (01, 01 qua, 01/01/2010…)")
        self.chk_auto.setEnabled(False)
        self.chk_auto.toggled.connect(self._toggle_filtro)
        lay_data.addWidget(self.chk_auto)
        layout.addWidget(grp_data)

        grp_adv = QGroupBox("Parâmetros Avançados")
        lay_adv = QHBoxLayout(grp_adv)
        lay_adv.addWidget(QLabel("Tol. X (palavras):"))
        self.sp_xtol = QSpinBox()
        self.sp_xtol.setRange(1, 20)
        self.sp_xtol.setValue(DEFAULT_X_TOLERANCE)
        lay_adv.addWidget(self.sp_xtol)
        lay_adv.addWidget(QLabel("Tol. Y (palavras):"))
        self.sp_ytol = QSpinBox()
        self.sp_ytol.setRange(1, 20)
        self.sp_ytol.setValue(DEFAULT_Y_TOLERANCE)
        lay_adv.addWidget(self.sp_ytol)
        lay_adv.addWidget(QLabel("Tol. Linhas:"))
        self.sp_ltol = QSpinBox()
        self.sp_ltol.setRange(1, 20)
        self.sp_ltol.setValue(DEFAULT_LINE_GROUP_TOLERANCE)
        lay_adv.addWidget(self.sp_ltol)
        lay_adv.addStretch()
        layout.addWidget(grp_adv)

        layout.addStretch()

        h_btn = QHBoxLayout()
        btn_cancel = QPushButton("Cancelar")
        btn_cancel.clicked.connect(self.reject)
        btn_ok = QPushButton("▶ Iniciar")
        btn_ok.clicked.connect(self._iniciar)
        btn_ok.setStyleSheet(
            f"background-color: {COLOR_BTN_PRIMARY}; color: white; "
            "font-weight: bold; padding: 6px 24px;"
        )
        h_btn.addStretch()
        h_btn.addWidget(btn_cancel)
        h_btn.addWidget(btn_ok)
        layout.addLayout(h_btn)

    # --- OCR: status e instalação ---
    def _atualizar_status_ocr(self) -> None:
        if verificar_ocr():
            self.lbl_ocr_status.setText("✓ OCR disponível (Tesseract instalado)")
            self.lbl_ocr_status.setStyleSheet("color: green;")
            self.btn_instalar_ocr.setVisible(False)
            self.rb_ocr_auto.setEnabled(True)
            self.rb_ocr_forcar.setEnabled(True)
        else:
            self.lbl_ocr_status.setText(
                "⚠ OCR não disponível.\n"
                "  • Windows: clique no botão abaixo para instalar automaticamente\n"
                "  • Linux:   sudo apt install tesseract-ocr tesseract-ocr-por"
            )
            self.lbl_ocr_status.setStyleSheet("color: orange;")
            self.btn_instalar_ocr.setVisible(True)
            self.rb_ocr_forcar.setEnabled(False)
            self.rb_ocr_auto.setEnabled(False)
            self.rb_ocr_nunca.setChecked(True)

    def _instalar_ocr_click(self) -> None:
        resp = QMessageBox.question(
            self, "Instalar Tesseract",
            "Isso executará:\n\n"
            "  winget install -e --id tesseract-ocr.tesseract --silent\n\n"
            "A instalação pode levar alguns minutos e requer conexão.\n\n"
            "Deseja continuar?",
            QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No
        )
        if resp != QMessageBox.StandardButton.Yes:
            return

        QGuiApplication.setOverrideCursor(Qt.CursorShape.WaitCursor)
        self.btn_instalar_ocr.setEnabled(False)
        self.btn_instalar_ocr.setText("⏳ Instalando... (aguarde)")
        QApplication.processEvents()

        sucesso = instalar_tesseract_windows()

        QGuiApplication.restoreOverrideCursor()
        self.btn_instalar_ocr.setEnabled(True)
        self.btn_instalar_ocr.setText("⬇ Instalar Tesseract automaticamente (Windows)")

        if sucesso:
            self._mostrar_info_pos_instalacao()
            self._atualizar_status_ocr()

    def _mostrar_info_pos_instalacao(self) -> None:
        QMessageBox.information(
            self, "Tesseract instalado — configure o idioma",
            "Tesseract instalado com sucesso!\n\n"
            "━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━\n"
            " LOCALIZAÇÃO DO BINÁRIO\n"
            "━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━\n"
            "  C:\\Program Files\\Tesseract-OCR\\tesseract.exe\n\n"
            "O pytesseract já foi configurado para esse caminho.\n\n"
            "━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━\n"
            " IDIOMA PORTUGUÊS (ATENÇÃO)\n"
            "━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━\n"
            "O winget instala APENAS o idioma inglês.\n"
            "Para adicionar português:\n\n"
            "1. Baixe o arquivo:\n"
            "   https://github.com/tesseract-ocr/tessdata/raw/main/por.traineddata\n\n"
            "2. Copie para:\n"
            "   C:\\Program Files\\Tesseract-OCR\\tessdata\\\n\n"
            "3. Verifique no terminal:\n"
            "   tesseract --version\n"
            "   tesseract --list-langs\n\n"
            "━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━\n"
            " ALTERNATIVA (instalador oficial)\n"
            "━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━\n"
            "  https://github.com/UB-Mannheim/tesseract/wiki\n"
            "  (marque 'Portuguese' na tela de componentes)\n\n"
            "O programa detecta automaticamente o idioma\n"
            "disponível (por/eng), sem quebrar."
        )

    # --- resto dos métodos do ConfigDialog ---
    def _toggle_filtro(self) -> None:
        ativo = self.chk_filtro.isChecked()
        self.chk_auto.setEnabled(ativo)
        self.txt_data.setEnabled(ativo and not self.chk_auto.isChecked())

    def _on_formato_change(self) -> None:
        caminho = self.txt_out.text().strip()
        if caminho:
            fmt = "xlsx" if self.rb_xlsx.isChecked() else "csv"
            self.txt_out.setText(garantir_extensao(caminho, fmt))

    def _escolher_pdf(self) -> None:
        inicial = os.path.expanduser("~/Downloads")
        if not os.path.isdir(inicial):
            inicial = ""
        caminho, _ = QFileDialog.getOpenFileName(
            self, "Selecione o PDF", inicial,
            "Arquivos PDF (*.pdf);;Todos os arquivos (*)",
        )
        if caminho:
            self.txt_pdf.setText(caminho)
            if not self.txt_out.text():
                base, _ = os.path.splitext(caminho)
                ext = ".xlsx" if self.rb_xlsx.isChecked() else ".csv"
                self.txt_out.setText(base + ext)

    def _escolher_saida(self) -> None:
        fmt = "xlsx" if self.rb_xlsx.isChecked() else "csv"
        filtro = "Planilha Excel (*.xlsx)" if fmt == "xlsx" else "Arquivos CSV (*.csv)"
        caminho, _ = QFileDialog.getSaveFileName(
            self, f"Salvar {fmt.upper()} como...", "", filtro
        )
        if caminho:
            self.txt_out.setText(garantir_extensao(caminho, fmt))

    def _iniciar(self) -> None:
        pdf = self.txt_pdf.text().strip()
        out = self.txt_out.text().strip()
        pag = self.txt_pag.text().strip()
        fmt = "xlsx" if self.rb_xlsx.isChecked() else "csv"

        if not pdf or not os.path.exists(pdf):
            QMessageBox.critical(self, "Erro", "Selecione um arquivo PDF válido.")
            return
        if not out:
            QMessageBox.critical(self, "Erro", "Informe o arquivo de saída.")
            return
        if fmt == "xlsx" and not verificar_openpyxl():
            QMessageBox.critical(
                self, "Erro",
                "Instale o openpyxl para exportar XLSX:\n  pip install openpyxl",
            )
            return

        usar_ocr = "auto"
        if self.rb_ocr_forcar.isChecked():
            usar_ocr = "forcar"
            if not verificar_ocr():
                QMessageBox.critical(
                    self, "Erro",
                    "OCR forçado mas não disponível.\n"
                    "Instale pytesseract e Tesseract OCR.",
                )
                return
        elif self.rb_ocr_auto.isChecked():
            usar_ocr = "auto"
        else:
            usar_ocr = "nunca"

        try:
            p_ini, p_fim = parse_paginas(pag)
        except ValueError:
            QMessageBox.critical(self, "Erro", "Intervalo de páginas inválido.")
            return

        regex_data = None
        if self.chk_filtro.isChecked():
            if self.chk_auto.isChecked():
                regex_data = REGEX_DATA_AUTO
            else:
                mascaras = self.txt_data.text().strip()
                regex_data = converter_mascaras_para_regex(mascaras)
                if not regex_data:
                    QMessageBox.critical(self, "Erro", "Máscara de data inválida.")
                    return

        self.resultado = ExtracaoConfig(
            pdf_path=pdf,
            output_path=out,
            pag_inicio=p_ini,
            pag_fim=p_fim,
            regex_data=regex_data,
            formato=fmt,
            usar_ocr=usar_ocr,
            x_tolerance=self.sp_xtol.value(),
            y_tolerance=self.sp_ytol.value(),
            line_group_tolerance=self.sp_ltol.value(),
        )
        self.accept()


# ----------------------------------------------------------------------
# ColumnOrderDialog
# ----------------------------------------------------------------------
class ColumnOrderDialog(QDialog):
    def __init__(self, nomes: List[str]) -> None:
        super().__init__()
        self.setWindowTitle("Definir Ordem das Colunas")
        self.setFixedSize(320, 420)
        self.resultado: Optional[List[str]] = None
        self._init_ui(nomes)

    def _init_ui(self, nomes: List[str]) -> None:
        layout = QVBoxLayout(self)
        layout.addWidget(QLabel("A primeira da lista será a Coluna 1:"))
        self.lista = QListWidget()
        for nome in nomes:
            self.lista.addItem(nome)
        layout.addWidget(self.lista)
        h_btn = QHBoxLayout()
        btn_up = QPushButton("↑ Subir")
        btn_up.clicked.connect(self._subir)
        btn_down = QPushButton("↓ Descer")
        btn_down.clicked.connect(self._descer)
        h_btn.addWidget(btn_up)
        h_btn.addWidget(btn_down)
        layout.addLayout(h_btn)
        h_ok = QHBoxLayout()
        btn_ok = QPushButton("Confirmar")
        btn_ok.clicked.connect(self._confirmar)
        btn_cancel = QPushButton("Cancelar")
        btn_cancel.clicked.connect(self.reject)
        h_ok.addWidget(btn_cancel)
        h_ok.addWidget(btn_ok)
        layout.addLayout(h_ok)

    def _subir(self) -> None:
        row = self.lista.currentRow()
        if row > 0:
            item = self.lista.takeItem(row)
            self.lista.insertItem(row - 1, item)
            self.lista.setCurrentRow(row - 1)

    def _descer(self) -> None:
        row = self.lista.currentRow()
        if row < self.lista.count() - 1:
            item = self.lista.takeItem(row)
            self.lista.insertItem(row + 1, item)
            self.lista.setCurrentRow(row + 1)

    def _confirmar(self) -> None:
        self.resultado = [
            self.lista.item(i).text() for i in range(self.lista.count())
        ]
        self.accept()


# ----------------------------------------------------------------------
# PDFCanvas (preview corrigido)
# ----------------------------------------------------------------------
class PDFCanvas(QWidget):
    mudou = pyqtSignal()

    def __init__(self, pixmap: QPixmap, fator_escala: float, parent=None) -> None:
        super().__init__(parent)
        self.pixmap = pixmap
        self.fator_escala = fator_escala
        self.setFixedSize(pixmap.size())
        self.setMouseTracking(True)

        self.linhas_v: List[Tuple[float, float]] = []
        self.linhas_h: List[Tuple[float, float]] = []
        self.exclusoes: List[Tuple[QRect, QRect]] = []
        self.cabecalho: Optional[Tuple[QRect, QRect]] = None

        self.modo = "vertical"
        self.hover_item = None
        self._drag_inicio: Optional[QPoint] = None
        self._drag_atual: Optional[QPoint] = None

    def paintEvent(self, event) -> None:
        painter = QPainter(self)
        painter.drawPixmap(0, 0, self.pixmap)
        painter.setRenderHint(QPainter.RenderHint.Antialiasing)

        for i, (x_c, _) in enumerate(self.linhas_v):
            cor = COLOR_HOVER if (self.modo == "vertical" and self.hover_item == i) else COLOR_COLUNA
            esp = 4 if self.hover_item == i else 2
            painter.setPen(QPen(QColor(cor), esp))
            painter.drawLine(int(x_c), 0, int(x_c), self.height())

        for i, (y_c, _) in enumerate(self.linhas_h):
            cor = "cyan" if (self.modo == "horizontal" and self.hover_item == i) else COLOR_LIMITE_Y
            esp = 4 if self.hover_item == i else 2
            painter.setPen(QPen(QColor(cor), esp))
            painter.drawLine(0, int(y_c), self.width(), int(y_c))

        for i, (rect_c, _) in enumerate(self.exclusoes):
            if self.modo == "exclusao" and self.hover_item == i:
                painter.setPen(QPen(QColor("red"), 3))
                painter.setBrush(QBrush(QColor(255, 0, 0, 50)))
            else:
                painter.setPen(QPen(QColor(COLOR_EXCLUSAO), 2))
                painter.setBrush(QBrush(QColor(255, 200, 0, 50)))
            painter.drawRect(rect_c)

        if self.cabecalho:
            rect_c, _ = self.cabecalho
            if self.modo == "cabecalho" and self.hover_item == "header":
                painter.setPen(QPen(QColor("red"), 3))
                painter.setBrush(QBrush(QColor(0, 255, 0, 80)))
            else:
                painter.setPen(QPen(QColor(COLOR_CABECALHO), 2))
                painter.setBrush(QBrush(QColor(144, 238, 144, 80)))
            painter.drawRect(rect_c)

        # Preview durante o drag (corrigido)
        if self._drag_inicio and self._drag_atual:
            rect = QRect(self._drag_inicio, self._drag_atual).normalized()
            cor_nome = COLOR_EXCLUSAO if self.modo == "exclusao" else COLOR_CABECALHO
            pen_cor = QColor(cor_nome)
            fill_cor = QColor(cor_nome)
            fill_cor.setAlpha(80)
            painter.setPen(QPen(pen_cor, 2, Qt.PenStyle.DashLine))
            painter.setBrush(QBrush(fill_cor))
            painter.drawRect(rect)

        if self.linhas_v:
            xs = [0] + [x for x, _ in self.linhas_v] + [self.width()]
            painter.setFont(QFont("Arial", 10, QFont.Weight.Bold))
            for i in range(len(xs) - 1):
                centro = (xs[i] + xs[i + 1]) // 2
                painter.setPen(QPen(QColor("black"), 1))
                painter.setBrush(QBrush(QColor("white")))
                painter.drawRect(centro - 14, 5, 28, 22)
                painter.setPen(QPen(QColor("blue"), 1))
                painter.drawText(
                    QRect(centro - 14, 5, 28, 22),
                    Qt.AlignmentFlag.AlignCenter,
                    str(i + 1),
                )

    def mousePressEvent(self, event) -> None:
        pos = event.pos()
        x, y = pos.x(), pos.y()
        if self.modo == "vertical":
            self._toggle_vertical(x)
        elif self.modo == "horizontal":
            self._toggle_horizontal(y)
        elif self.modo == "exclusao":
            for i, (rect_c, _) in enumerate(self.exclusoes):
                if rect_c.contains(pos):
                    self.exclusoes.pop(i)
                    self.update()
                    self.mudou.emit()
                    return
            self._drag_inicio = pos
            self._drag_atual = pos
            self.setCursor(Qt.CursorShape.CrossCursor)
        elif self.modo == "cabecalho":
            if self.cabecalho and self.cabecalho[0].contains(pos):
                self.cabecalho = None
                self.update()
                self.mudou.emit()
                return
            self._drag_inicio = pos
            self._drag_atual = pos
            self.setCursor(Qt.CursorShape.CrossCursor)

    def mouseMoveEvent(self, event) -> None:
        pos = event.pos()
        if self._drag_inicio:
            self._drag_atual = pos
            self.update()
            return
        self.hover_item = None
        if self.modo == "vertical":
            for i, (x, _) in enumerate(self.linhas_v):
                if abs(x - pos.x()) < HOVER_THRESHOLD:
                    self.hover_item = i
                    break
        elif self.modo == "horizontal":
            for i, (y, _) in enumerate(self.linhas_h):
                if abs(y - pos.y()) < HOVER_THRESHOLD:
                    self.hover_item = i
                    break
        elif self.modo == "exclusao":
            for i, (rect, _) in enumerate(self.exclusoes):
                if rect.contains(pos):
                    self.hover_item = i
                    break
        elif self.modo == "cabecalho" and self.cabecalho:
            if self.cabecalho[0].contains(pos):
                self.hover_item = "header"
        self.update()

    def mouseReleaseEvent(self, event) -> None:
        if not self._drag_inicio:
            return
        rect_c = QRect(self._drag_inicio, event.pos()).normalized()
        self._drag_inicio = None
        self._drag_atual = None
        self.unsetCursor()
        if rect_c.width() < MIN_DRAG_SIZE or rect_c.height() < MIN_DRAG_SIZE:
            self.update()
            return
        rect_p = QRect(
            int(rect_c.x() * self.fator_escala),
            int(rect_c.y() * self.fator_escala),
            int(rect_c.width() * self.fator_escala),
            int(rect_c.height() * self.fator_escala),
        )
        if self.modo == "exclusao":
            self.exclusoes.append((rect_c, rect_p))
        elif self.modo == "cabecalho":
            self.cabecalho = (rect_c, rect_p)
        self.update()
        self.mudou.emit()

    def _toggle_vertical(self, x: float) -> None:
        for i, (x_c, _) in enumerate(self.linhas_v):
            if abs(x_c - x) < HOVER_THRESHOLD:
                self.linhas_v.pop(i)
                self.update()
                self.mudou.emit()
                logger.info(f"│ Coluna removida em X_pdf={x * self.fator_escala:.2f}")
                return
        self.linhas_v.append((x, x * self.fator_escala))
        self.linhas_v.sort(key=lambda item: item[0])
        self.update()
        self.mudou.emit()
        logger.info(f"│ Coluna adicionada em X_pdf={x * self.fator_escala:.2f}")

    def _toggle_horizontal(self, y: float) -> None:
        for i, (y_c, _) in enumerate(self.linhas_h):
            if abs(y_c - y) < HOVER_THRESHOLD:
                self.linhas_h.pop(i)
                self.update()
                self.mudou.emit()
                logger.info(f"─ Limite Y removido em Y_pdf={y * self.fator_escala:.2f}")
                return
        self.linhas_h.append((y, y * self.fator_escala))
        self.linhas_h.sort(key=lambda item: item[0])
        self.update()
        self.mudou.emit()
        logger.info(f"─ Limite Y adicionado em Y_pdf={y * self.fator_escala:.2f}")

    def limpar(self) -> None:
        self.linhas_v.clear()
        self.linhas_h.clear()
        self.exclusoes.clear()
        self.cabecalho = None
        self.update()
        self.mudou.emit()


# ----------------------------------------------------------------------
# ExtracaoWorker
# ----------------------------------------------------------------------
class ExtracaoWorker(QThread):
    progresso = pyqtSignal(int, int)
    concluido = pyqtSignal(str, int)
    erro = pyqtSignal(str)

    def __init__(self, config: ExtracaoConfig, marcas: MarcasVisuais,
                 ordem_colunas: Optional[List[str]]) -> None:
        super().__init__()
        self.config = config
        self.marcas = marcas
        self.ordem_colunas = ordem_colunas

    def run(self) -> None:
        try:
            total = self._processar()
            self.concluido.emit(self.config.output_path, total)
        except Exception as e:
            logger.exception("Erro durante extração")
            self.erro.emit(str(e))

    def _processar(self) -> int:
        cfg = self.config
        marcas = self.marcas
        total_cortadas = 0

        if cfg.formato == "xlsx":
            from openpyxl import Workbook
            wb = Workbook(write_only=True)
            ws = wb.create_sheet(title="Extração")
            f_csv, escritor_csv = None, None
        else:
            f_csv = open(cfg.output_path, "w", newline="", encoding="utf-8")
            escritor_csv = csv.writer(f_csv, delimiter=";")
            wb, ws = None, None

        def escrever_linhas(linhas: List[List[str]]) -> None:
            if cfg.formato == "xlsx":
                for linha in linhas:
                    ws.append(linha)
            else:
                escritor_csv.writerows(linhas)

        limites_x_pdf = sorted(x for _, x in marcas.linhas_v)
        limites_y_pdf = sorted(y for _, y in marcas.linhas_h)
        exclusoes_pdf = [r for _, r in marcas.exclusoes]
        cab_pdf = marcas.cabecalho[1] if marcas.cabecalho else None

        try:
            with pdfplumber.open(cfg.pdf_path) as pdf:
                total_pags = len(pdf.pages)
                inicio = max(1, min(cfg.pag_inicio, total_pags))
                fim = max(inicio, min(cfg.pag_fim, total_pags))
                if len(limites_y_pdf) >= 2:
                    y_min, y_max = limites_y_pdf[0], limites_y_pdf[-1]
                else:
                    y_min, y_max = 0.0, float("inf")

                ultimo_cabecalho = ""
                cortadas_por_pag: dict[int, int] = {}

                for idx in range(inicio - 1, fim):
                    pagina = pdf.pages[idx]
                    self.progresso.emit(idx - (inicio - 1) + 1, fim - inicio + 1)

                    usar_ocr = (
                        cfg.usar_ocr == "forcar"
                        or (cfg.usar_ocr == "auto" and not pagina_tem_texto(pagina))
                    )
                    if usar_ocr:
                        logger.info(f"Página {idx + 1}: OCR")
                        palavras_pag = extrair_texto_ocr(pagina)
                    else:
                        palavras_pag = pagina.extract_words(
                            x_tolerance=cfg.x_tolerance,
                            y_tolerance=cfg.y_tolerance,
                        )

                    texto_cab = ""
                    if cab_pdf:
                        rx, ry = cab_pdf.x(), cab_pdf.y()
                        rw, rh = cab_pdf.width(), cab_pdf.height()
                        cab_words = [
                            w for w in palavras_pag
                            if rx <= (w["x0"] + w["x1"]) / 2 <= rx + rw
                            and ry <= (w["top"] + w["bottom"]) / 2 <= ry + rh
                        ]
                        if cab_words:
                            cab_words.sort(key=lambda w: (round(w["top"], 0), w["x0"]))
                            texto_cab = " ".join(w["text"] for w in cab_words).strip()

                    if texto_cab:
                        ultimo_cabecalho = texto_cab
                    elif cab_pdf:
                        texto_cab = ultimo_cabecalho

                    filtradas = []
                    for p in palavras_pag:
                        y_c = (p["top"] + p["bottom"]) / 2
                        x_c = (p["x0"] + p["x1"]) / 2
                        if not (y_min <= y_c <= y_max):
                            continue
                        if any(
                            e.x() <= x_c <= e.x() + e.width()
                            and e.y() <= y_c <= e.y() + e.height()
                            for e in exclusoes_pdf
                        ):
                            continue
                        if cab_pdf and (
                            cab_pdf.x() <= x_c <= cab_pdf.x() + cab_pdf.width()
                            and cab_pdf.y() <= y_c <= cab_pdf.y() + cab_pdf.height()
                        ):
                            continue
                        filtradas.append(p)

                    linhas_por_y: dict[float, list] = {}
                    tol = cfg.line_group_tolerance
                    for p in filtradas:
                        achou = False
                        for y_top in linhas_por_y:
                            if abs(y_top - p["top"]) < tol:
                                linhas_por_y[y_top].append(p)
                                achou = True
                                break
                        if not achou:
                            linhas_por_y[p["top"]] = [p]

                    largura = pagina.width
                    limites = [0.0] + limites_x_pdf + [largura]
                    dados_pag: List[List[str]] = []
                    cortadas_pag = 0

                    for y_top in sorted(linhas_por_y):
                        p_linha = sorted(linhas_por_y[y_top], key=lambda x: x["x0"])
                        txt = " ".join(p["text"] for p in p_linha).strip()
                        if cfg.regex_data and not cfg.regex_data.match(txt):
                            continue
                        if not txt:
                            continue

                        campos = [""] * (len(limites) - 1)
                        for p in p_linha:
                            if _word_esta_cortado(p, limites_x_pdf):
                                cortadas_pag += 1
                                logger.warning(
                                    f"Pág {idx + 1}: palavra '{p['text']}' "
                                    f"cruza divisória "
                                    f"(x0={p['x0']:.1f}, x1={p['x1']:.1f})"
                                )
                            col = _coluna_por_overlap(p, limites)
                            campos[col] += (
                                " " + p["text"] if campos[col] else p["text"]
                            )

                        linha = ([texto_cab] + campos) if cab_pdf else campos

                        if self.ordem_colunas:
                            dic = {}
                            if cab_pdf:
                                dic["◳ Cabeçalho (Dado Fixo)"] = texto_cab
                            for i, c in enumerate(campos):
                                dic[f"Coluna {i + 1}"] = c
                            linha = [dic[nome] for nome in self.ordem_colunas]

                        dados_pag.append(linha)

                    if cortadas_pag > 0:
                        cortadas_por_pag[idx + 1] = cortadas_pag
                        total_cortadas += cortadas_pag

                    if dados_pag:
                        escrever_linhas(dados_pag)
                        logger.info(
                            f"Página {idx + 1}: {len(dados_pag)} linha(s) gravada(s)"
                        )

                if cortadas_por_pag:
                    resumo = ", ".join(
                        f"p{p}={n}" for p, n in sorted(cortadas_por_pag.items())
                    )
                    logger.warning(
                        f"Total: {total_cortadas} palavra(s) cruzaram divisórias "
                        f"({resumo}). Ajuste as colunas se a separação estiver errada."
                    )

                if cfg.formato == "xlsx":
                    wb.save(cfg.output_path)
        finally:
            if f_csv:
                f_csv.close()

        return total_cortadas


# ----------------------------------------------------------------------
# PDFSelectorWindow
# ----------------------------------------------------------------------
class PDFSelectorWindow(QWidget):
    def __init__(self, config: ExtracaoConfig) -> None:
        super().__init__()
        self.config = config
        self.pdf_path = config.pdf_path
        self.pagina_atual = config.pag_inicio
        self.confirmado = False
        self.ordem_colunas: Optional[List[str]] = None
        self._marcas_pdf = {
            "linhas_v": [],
            "linhas_h": [],
            "exclusoes": [],
            "cabecalho": None,
        }
        self._palavras_cache: List[dict] = []
        self.setWindowTitle(f"{APP_NAME} - Seletor Visual")
        self.resize(*WINDOW_SELECTOR_SIZE)
        self._init_ui()
        self._carregar_pdf(self.pagina_atual)

    def _init_ui(self) -> None:
        layout = QVBoxLayout(self)
        h_top = QHBoxLayout()
        h_top.addWidget(QLabel("<b>Modo:</b>"))
        self.bg_modos = QButtonGroup(self)
        radios = [
            ("│ Coluna", "vertical"),
            ("─ Limite Y", "horizontal"),
            ("▭ Exclusão", "exclusao"),
            ("◳ Cabeçalho", "cabecalho"),
        ]
        for texto, val in radios:
            rb = QRadioButton(texto)
            self.bg_modos.addButton(rb)
            rb.toggled.connect(
                lambda checked, v=val: self._mudar_modo(v) if checked else None
            )
            h_top.addWidget(rb)
            if val == "vertical":
                rb.setChecked(True)
        h_top.addSpacing(20)
        h_top.addWidget(QLabel("|"))
        h_top.addSpacing(10)
        self.btn_prev = QPushButton("◀ Anterior")
        self.btn_prev.clicked.connect(self._pagina_anterior)
        self.lbl_pag = QLabel("Página 1")
        self.lbl_pag.setStyleSheet("font-weight: bold;")
        self.btn_next = QPushButton("Próxima ▶")
        self.btn_next.clicked.connect(self._proxima_pagina)
        h_top.addWidget(self.btn_prev)
        h_top.addWidget(self.lbl_pag)
        h_top.addWidget(self.btn_next)
        h_top.addStretch()
        layout.addLayout(h_top)

        self.scroll = QScrollArea()
        self.scroll.setWidgetResizable(True)
        self.scroll.setStyleSheet(f"background-color: {COLOR_BG_SCROLL};")
        layout.addWidget(self.scroll)

        self.progress_bar = QProgressBar()
        self.progress_bar.setVisible(False)
        self.progress_bar.setTextVisible(True)
        layout.addWidget(self.progress_bar)

        h_status = QHBoxLayout()
        self.lbl_status = QLabel("Nenhum elemento marcado")
        h_status.addWidget(self.lbl_status)
        h_status.addStretch()
        btn_clear = QPushButton("🗑 Limpar Tudo")
        btn_clear.clicked.connect(self._limpar_tudo)
        h_status.addWidget(btn_clear)
        btn_cancel = QPushButton("✖ Cancelar")
        btn_cancel.clicked.connect(self.reject)
        h_status.addWidget(btn_cancel)
        self.btn_extrair = QPushButton("✔ Iniciar Extração")
        self.btn_extrair.setStyleSheet(
            f"background-color: {COLOR_BTN_PRIMARY}; color: white; "
            "font-weight: bold; padding: 6px 20px;"
        )
        self.btn_extrair.clicked.connect(self._iniciar_extracao)
        h_status.addWidget(self.btn_extrair)
        layout.addLayout(h_status)

    def _mudar_modo(self, modo: str) -> None:
        if hasattr(self, "canvas"):
            self.canvas.modo = modo
            self.canvas.hover_item = None
            self.canvas.update()

    def _pagina_anterior(self) -> None:
        if self.pagina_atual > 1:
            self.pagina_atual -= 1
            self._carregar_pdf(self.pagina_atual)

    def _proxima_pagina(self) -> None:
        try:
            with pdfplumber.open(self.pdf_path) as pdf:
                total = len(pdf.pages)
        except Exception as e:
            logger.error(f"Erro ao verificar total de páginas: {e}")
            return
        if self.pagina_atual < total:
            self.pagina_atual += 1
            self._carregar_pdf(self.pagina_atual)

    def _sincronizar_estado(self) -> None:
        if not hasattr(self, "canvas"):
            return
        self._marcas_pdf["linhas_v"] = [pdf_x for _, pdf_x in self.canvas.linhas_v]
        self._marcas_pdf["linhas_h"] = [pdf_y for _, pdf_y in self.canvas.linhas_h]
        self._marcas_pdf["exclusoes"] = [
            (r.x(), r.y(), r.width(), r.height())
            for _, r in self.canvas.exclusoes
        ]
        if self.canvas.cabecalho:
            r = self.canvas.cabecalho[1]
            self._marcas_pdf["cabecalho"] = (r.x(), r.y(), r.width(), r.height())
        else:
            self._marcas_pdf["cabecalho"] = None

    def _restaurar_marcas(self) -> None:
        if not hasattr(self, "canvas"):
            return
        f = self.canvas.fator_escala
        for pdf_x in self._marcas_pdf["linhas_v"]:
            self.canvas.linhas_v.append((pdf_x / f, pdf_x))
        for pdf_y in self._marcas_pdf["linhas_h"]:
            self.canvas.linhas_h.append((pdf_y / f, pdf_y))
        for (px, py, pw, ph) in self._marcas_pdf["exclusoes"]:
            canvas_rect = QRect(int(px / f), int(py / f), int(pw / f), int(ph / f))
            pdf_rect = QRect(int(px), int(py), int(pw), int(ph))
            self.canvas.exclusoes.append((canvas_rect, pdf_rect))
        if self._marcas_pdf["cabecalho"]:
            px, py, pw, ph = self._marcas_pdf["cabecalho"]
            canvas_rect = QRect(int(px / f), int(py / f), int(pw / f), int(ph / f))
            pdf_rect = QRect(int(px), int(py), int(pw), int(ph))
            self.canvas.cabecalho = (canvas_rect, pdf_rect)
        self.canvas.update()

    def _on_canvas_mudou(self) -> None:
        self._sincronizar_estado()
        self._atualizar_status()

    def _contar_palavras_cortadas(self) -> int:
        if not self._palavras_cache or not self.canvas.linhas_v:
            return 0
        divisores = [pdf_x for _, pdf_x in self.canvas.linhas_v]
        return sum(
            1 for p in self._palavras_cache if _word_esta_cortado(p, divisores)
        )

    def _carregar_pdf(self, pagina: int) -> None:
        try:
            QGuiApplication.setOverrideCursor(Qt.CursorShape.WaitCursor)
            self.lbl_pag.setText(f"Carregando página {pagina}...")
            QApplication.processEvents()

            with pdfplumber.open(self.pdf_path) as pdf:
                total = len(pdf.pages)
                idx = max(0, min(pagina - 1, total - 1))
                page = pdf.pages[idx]

                pil_img = page.to_image(resolution=RENDER_DPI).original
                pil_img = pil_img.convert("RGBA")
                data = pil_img.tobytes("raw", "RGBA")
                qimg = QImage(
                    data, pil_img.width, pil_img.height,
                    QImage.Format.Format_RGBA8888,
                )
                pixmap = QPixmap.fromImage(qimg)
                pixmap.setDevicePixelRatio(1.0)
                if pil_img.width > CANVAS_MAX_WIDTH:
                    pixmap = pixmap.scaledToWidth(
                        CANVAS_MAX_WIDTH, Qt.TransformationMode.SmoothTransformation
                    )
                    pixmap.setDevicePixelRatio(1.0)

                fator = page.width / pixmap.width()
                try:
                    self._palavras_cache = page.extract_words(
                        x_tolerance=self.config.x_tolerance,
                        y_tolerance=self.config.y_tolerance,
                    )
                except Exception:
                    self._palavras_cache = []

                self.canvas = PDFCanvas(pixmap, fator)
                self._restaurar_marcas()
                self.canvas.mudou.connect(self._on_canvas_mudou)
                self.scroll.setWidget(self.canvas)

            self.lbl_pag.setText(f"Página {pagina} de {total}")
            self.btn_prev.setEnabled(pagina > 1)
            self.btn_next.setEnabled(pagina < total)
            self._atualizar_status()
        except Exception as e:
            logger.exception("Erro ao carregar PDF")
            QMessageBox.critical(self, "Erro", f"Erro ao carregar PDF:\n{e}")
            self.reject()
        finally:
            QGuiApplication.restoreOverrideCursor()

    def _atualizar_status(self) -> None:
        if not hasattr(self, "canvas"):
            return
        n_col = len(self.canvas.linhas_v) + 1
        n_lin = len(self.canvas.linhas_h)
        n_exc = len(self.canvas.exclusoes)
        tem_cab = self.canvas.cabecalho is not None
        n_cortadas = self._contar_palavras_cortadas()

        partes = []
        if self.canvas.linhas_v:
            partes.append(f"│ {n_col} col")
        if n_lin > 0:
            partes.append(f"─ {n_lin} limite(s) Y")
        if n_exc > 0:
            partes.append(f"▭ {n_exc} exclusão(ões)")
        if tem_cab:
            partes.append("◳ cabeçalho definido")
        if n_cortadas > 0:
            partes.append(f"⚠ {n_cortadas} palavra(s) cruzando divisórias")

        self.lbl_status.setText(
            " • ".join(partes) if partes else "Nenhum elemento marcado"
        )

    def _limpar_tudo(self) -> None:
        if QMessageBox.question(
            self, "Limpar", "Remover todas as marcações?"
        ) == QMessageBox.StandardButton.Yes:
            self.canvas.limpar()

    def _iniciar_extracao(self) -> None:
        self._sincronizar_estado()
        if not (
            self.canvas.linhas_v
            or self.canvas.linhas_h
            or self.canvas.exclusoes
            or self.canvas.cabecalho
        ):
            QMessageBox.warning(self, "Aviso", "Adicione pelo menos uma marcação.")
            return

        num_colunas = len(self.canvas.linhas_v) + 1
        nomes = []
        if self.canvas.cabecalho:
            nomes.append("◳ Cabeçalho (Dado Fixo)")
        for i in range(num_colunas):
            nomes.append(f"Coluna {i + 1}")

        if len(nomes) > 1:
            dlg = ColumnOrderDialog(nomes)
            if dlg.exec() == QDialog.DialogCode.Accepted:
                self.ordem_colunas = dlg.resultado
            else:
                return

        self._executar_extracao()

    def _executar_extracao(self) -> None:
        marcas = MarcasVisuais(
            linhas_v=list(self.canvas.linhas_v),
            linhas_h=list(self.canvas.linhas_h),
            exclusoes=list(self.canvas.exclusoes),
            cabecalho=self.canvas.cabecalho,
        )
        self.worker = ExtracaoWorker(self.config, marcas, self.ordem_colunas)
        self.worker.progresso.connect(self._on_progresso)
        self.worker.concluido.connect(self._on_concluido)
        self.worker.erro.connect(self._on_erro)
        total = self.config.pag_fim - self.config.pag_inicio + 1
        self.progress_bar.setMaximum(total)
        self.progress_bar.setValue(0)
        self.progress_bar.setVisible(True)
        self.btn_extrair.setEnabled(False)
        self.btn_extrair.setText("⏳ Processando...")
        self.worker.start()

    def _on_progresso(self, atual: int, total: int) -> None:
        self.progress_bar.setValue(atual)
        self.progress_bar.setFormat(f"Processando página {atual} de {total}...")

    def _on_concluido(self, caminho: str, num_cortadas: int) -> None:
        self.progress_bar.setVisible(False)
        self.confirmado = True
        msg = f"Extração concluída!\n\nSalvo em:\n{caminho}"
        if num_cortadas > 0:
            msg += (
                f"\n\n⚠ {num_cortadas} palavra(s) cruzaram divisórias de coluna. "
                f"Verifique o log ou reposicione as colunas se a separação "
                f"estiver incorreta."
            )
        QMessageBox.information(self, "Sucesso", msg)
        self.close()

    def _on_erro(self, mensagem: str) -> None:
        self.progress_bar.setVisible(False)
        self.btn_extrair.setEnabled(True)
        self.btn_extrair.setText("✔ Iniciar Extração")
        QMessageBox.critical(
            self, "Erro na Extração",
            f"Ocorreu um erro durante o processamento:\n\n{mensagem}",
        )

    def reject(self) -> None:
        self.confirmado = False
        self.close()

    def closeEvent(self, event) -> None:
        if not self.confirmado and (self.canvas.linhas_v or self.canvas.cabecalho):
            resp = QMessageBox.question(
                self, "Confirmar",
                "Existem marcações pendentes. Deseja iniciar a extração?",
            )
            if resp == QMessageBox.StandardButton.Yes:
                self._iniciar_extracao()
                if self.confirmado:
                    event.accept()
                else:
                    event.ignore()
                return
        event.accept()


# ----------------------------------------------------------------------
# Main
# ----------------------------------------------------------------------
def main() -> None:
    logger.info(f"Iniciando {APP_NAME} v{APP_VERSION}")
    app = QApplication(sys.argv)
    app.setApplicationName(APP_NAME)

    config_dialog = ConfigDialog()
    if config_dialog.exec() != QDialog.DialogCode.Accepted:
        logger.info("Configuração cancelada pelo usuário.")
        print("Cancelado.")
        return

    config = config_dialog.resultado
    assert config is not None

    seletor = PDFSelectorWindow(config)
    seletor.show()
    app.exec()

    if seletor.confirmado:
        logger.info("Extração concluída com sucesso.")
    else:
        logger.info("Processo cancelado pelo usuário.")
        print("Cancelado.")


if __name__ == "__main__":
    main()
