from datetime import datetime
from io import BytesIO
from pathlib import Path
import re
import shutil
import subprocess
import unicodedata

import pymupdf as fitz
try:
    from openpyxl import load_workbook
except ModuleNotFoundError as erro:
    if erro.name not in {'openpyxl', 'et_xmlfile'}:
        raise
    import sys
    sys.path.insert(0, str(Path(__file__).with_name('bibliotecas_excel.zip')))
    from openpyxl import load_workbook

DATA = r'\d{2}/\d{2}/\d{4}'
DATA_BOLETO = r'\d{2}/\d{2}/(?:\d{4}|\d{2})'
VALOR = r'(?:(?:\d{1,3}(?:\.\d{3})+|\d+),\d{2}|\d+\.\d{2})'
NUMERO = r'\d{1,24}'
MODELO = Path(__file__).with_name('modelo_rateio.xlsx')


def leitura(pdf, forcar_ocr=False):
    with fitz.open(stream=pdf, filetype='pdf') as doc:
        if doc.needs_pass:
            raise ValueError('O PDF está protegido por senha.')
        partes = []
        for pagina in doc:
            texto = pagina.get_text(sort=True)
            if (forcar_ocr or not texto.strip()) and shutil.which('tesseract'):
                imagem = pagina.get_pixmap(dpi=180)
                try:
                    proc = subprocess.run(['tesseract', 'stdin', 'stdout'],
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
                    limite = re.search(r'\s{2,}\S', linha[m.end():])
                    fim = m.end() + limite.end() - 1 if limite else len(proxima)
                    # A fonte proporcional desloca os valores em relação ao cabeçalho.
                    # Capture a célula inteira para nunca cortar dígitos à esquerda.
                    celulas = re.finditer(r'\S+(?:[ \t]\S+)*', proxima)
                    for celula in celulas:
                        if not max(0, m.start()-12) <= celula.start() < fim:
                            continue
                        horario = r'(?:\s+\d{2}:\d{2}(?::\d{2})?)?' if formato in (DATA, DATA_BOLETO) else ''
                        abaixo = re.fullmatch(r'(?:r\$\s*)?(' + formato + ')' + horario, celula[0].strip())
                        if abaixo:
                            achados.add(abaixo[1])
                    break
        if achados:
            return achados.pop() if len(achados) == 1 else ''
    return ''


def dados_nf(texto, corpo=''):
    numero = campo(texto, [r'numero\s+(?:da\s+)?(?:nf(?:s-?e|e)?|nota(?: fiscal)?)\b',
                            r'\b(?:nf(?:s?-?e)?|nota fiscal(?: eletronica)?)\s*(?:n[º°.]|numero|nro\.?)?', r'\bnumero\b'], NUMERO)
    emissao = campo(texto, [r'data e hora da emissao da nfs-?e', r'data (?:e (?:hora|horario) )?(?:da?e? )?emissao(?: da (?:nfs-e|nota))?', r'\bemissao\b'], DATA)
    valor = campo(texto, [r'valor da operacao\s*/\s*servicos?', r'valor total da (?:nota(?: fiscal)?|nf(?:s?-?e)?)',
                          r'valor (?:total )?da nfs-?e', r'valor (?:bruto )?do servico', r'total (?:da nota|dos servicos)', r'valor da operacao\s*/\s*servico(?:s)?', r'valor (?:total )?dos servicos', r'\bvalor total\b'], VALOR)
    return (numero or campo(corpo,[r'nota fiscal eletronica.{0,40}?numero'], NUMERO),
            emissao or campo(corpo,[r'emissao em'], DATA), valor)


def dados_boleto(texto):
    data = campo(texto,[r'(?:data (?:de |do )?)?vencimento\b'], DATA_BOLETO)
    if len(data) == 8:
        data = datetime.strptime(data, '%d/%m/%y').strftime('%d/%m/%Y')
    return (data,
            campo(texto,[r'valor (?:do )?(?:documento|titulo)', r'valor (?:do )?boleto', r'valor cobrado'], VALOR))


def planilha(nota, parcelas):
    wb = load_workbook(MODELO)
    aba = wb['Totvs']
    aba['B9'] = nota['numero']
    aba['B10'] = datetime.strptime(nota['emissao'], '%d/%m/%Y')
    aba['B10'].number_format = 'dd/mm/yyyy'
    aba['E10'] = float(nota['valor'])
    for linha in (10, *range(14,30)):
        aba[f'E{linha}'].number_format = '[$R$-416] #,##0.00'
    aba['A38'].number_format = 'dd/mm/yyyy'
    extras = max(0, len(parcelas)-3)
    if extras:
        aba.insert_rows(36, extras)
    for i, (vencimento, valor) in enumerate(parcelas, 1):
        linha = 32+i
        aba.merge_cells(start_row=linha, start_column=1, end_row=linha, end_column=5)
        aba.cell(linha, 1, f'Boleto {i} | Vencimento: {vencimento} | Valor: R$ {valor}')
    aba.print_area = f'A1:E{38+extras}'
    aba.sheet_properties.pageSetUpPr.fitToPage = True
    aba.page_setup.fitToWidth = 1
    aba.page_setup.fitToHeight = 0
    saida = BytesIO()
    wb.save(saida)
    return saida.getvalue()
