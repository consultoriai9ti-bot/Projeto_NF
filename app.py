from base64 import b64encode
from copy import copy
from datetime import datetime
from decimal import Decimal
from email.message import EmailMessage
from email.utils import parseaddr
from hashlib import sha256
from html import escape
from io import BytesIO
from pathlib import Path
from urllib.parse import urljoin, urlsplit
from uuid import uuid4
from xml.etree import ElementTree
from zipfile import ZipFile
import json
import re
import shutil
import subprocess
import sys
import tempfile
import unicodedata

import pymupdf as fitz
import streamlit as st
from bs4 import BeautifulSoup
import requests

ROOT = Path(__file__).resolve().parent
FILA = ROOT / 'dados' / 'entrada'
LOTE = ROOT / 'dados' / 'lote'
REMETENTE = 'wf@totvs.com.br'
ASSUNTO = 'Notas fiscais TOTVS para conferência'
USUARIOS = (3, 3, 6, 46, 10, 3, 4, 6, 2, 1, 6, 0, 6, 0, 20)


try:
    from openpyxl import load_workbook
except ModuleNotFoundError as erro:
    if erro.name not in {'openpyxl', 'et_xmlfile'}:
        raise
    sys.path.insert(0, str(Path(__file__).with_name('bibliotecas_excel.zip')))
    from openpyxl import load_workbook

DATA = r'\d{2}/\d{2}/\d{4}'
DATA_BOLETO = r'\d{2}/\d{2}/(?:\d{4}|\d{2})'
VALOR = r'(?:(?:\d{1,3}(?:\.\d{3})+|\d+),\d{2}|\d+\.\d{2})'
NUMERO = r'\d{1,24}'
MODELOS = {
    'Rateio ADM': ('modelo_adm.xlsx', 'Geral Usuários'),
    'Rateio TOTVS RM': ('modelo_rateio.xlsx', 'Totvs'),
    'Rateio TAE': ('modelo_tae.xlsx', 'Totvs'),
}


def leitura(pdf, forcar_ocr=False):
    with fitz.open(stream=pdf, filetype='pdf') as doc:
        if doc.needs_pass:
            raise ValueError('O PDF está protegido por senha.')
        partes = []
        for pagina in doc:
            texto = pagina.get_text(sort=True)
            if (forcar_ocr or not texto.strip()) and shutil.which('tesseract'):
                imagem = pagina.get_pixmap(dpi=240 if forcar_ocr else 180)
                try:
                    comando = ['tesseract', 'stdin', 'stdout']
                    if forcar_ocr:
                        comando.extend(['--psm', '6', '-c', 'preserve_interword_spaces=1'])
                    proc = subprocess.run(comando,
                                          input=imagem.tobytes('png'), capture_output=True, timeout=45)
                    if proc.returncode == 0 and proc.stdout.strip():
                        texto = proc.stdout.decode('utf8', errors='replace')
                except subprocess.TimeoutExpired:
                    pass
            partes.append(texto)
    return '\n'.join(partes)


def normalizar(texto):
    return ''.join(c for c in unicodedata.normalize('NFD', texto.lower()) if not unicodedata.combining(c))


def campo(texto, rotulos, formato):
    # Em tabelas de PDFs, o valor costuma ficar abaixo da respectiva coluna.
    linhas = normalizar(texto).splitlines()
    for rotulo in rotulos:
        achados = set()
        for i, linha in enumerate(linhas):
            for m in re.finditer(rotulo, linha):
                separador = r'[ \t:#º°().=-]*(?:\(?r\$\)?[ \t:]*)?'
                direto = re.match(separador + '(' + formato + r')(?![\d.,/])', linha[m.end():])
                if direto:
                    achados.add(direto[1])
                    continue
                for proxima in linhas[i+1:i+3]:
                    if not proxima.strip():
                        continue
