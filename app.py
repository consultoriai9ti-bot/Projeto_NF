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
    numero = campo(texto, [r'(?:numero|n[º°.]|nro\.?)\s*(?:da\s+)?fatura\b', r'\bfatura\s*(?:n(?:umero|ro\.?|[º°.])\s*)?', r'numero\s+(?:da\s+)?(?:nf(?:s-?e|e)?|nota(?: fiscal)?)\b',
                            r'\b(?:nf(?:s?-?e)?|nota fiscal(?: eletronica)?)\s*(?:n[º°.]|numero|nro\.?)?', r'\bnumero\b'], NUMERO)
    emissao = campo(texto, [r'data e hora da emissao da nfs-?e', r'data (?:e (?:hora|horario) )?(?:da?e? )?emissao(?: da (?:nfs-e|nota))?', r'\bemissao\b'], DATA)
    valor = campo(texto, [r'(?:valor\s+(?:total\s+)?(?:da\s+)?fatura|total\s+da\s+fatura)\b', r'valor da operacao\s*/\s*servicos?', r'valor total da (?:nota(?: fiscal)?|nf(?:s?-?e)?)',
                          r'valor (?:total )?da nfs-?e', r'valor (?:bruto )?do servico', r'total (?:da nota|dos servicos)', r'valor da operacao\s*/\s*servico(?:s)?', r'valor (?:total )?dos servicos', r'\bvalor total\b'], VALOR)
    # Na DANFSe, a competência e a emissão aparecem lado a lado.
    cabecalho = re.search(
        r'numero da nfs-e[^\n]+competencia da nfs-e[^\n]+data e hora da emissao da nfs-e[^\n]*\n'
        rf'[ \t]*({NUMERO})[ \t]+{DATA}[ \t]+({DATA})[ \t]+\d{{2}}:\d{{2}}',
        normalizar(texto),
    )
    if cabecalho:
        numero, emissao = cabecalho.groups()
    return (numero or campo(corpo,[r'nota fiscal eletronica.{0,40}?numero'], NUMERO),
            emissao or campo(corpo,[r'emissao em'], DATA), valor)


def dados_boleto(texto):
    data = campo(texto,[r'(?:data (?:de |do )?)?vencimento\b'], DATA_BOLETO)
    if len(data) == 8:
        data = datetime.strptime(data, '%d/%m/%y').strftime('%d/%m/%Y')
    valor = campo(texto, [r'valor (?:do )?(?:documento|titulo)', r'valor (?:do )?boleto', r'valor cobrado'], VALOR)
    if not valor:
        # O resumo do Asaas mostra valor nominal e multa em colunas vizinhas.
        resumo = re.search(r'(?im)^\s*vencimento[ \t]+valor[ \t]+apos o vencimento\s*'
                           + DATA_BOLETO + r'[ \t]+r\$\s*(' + VALOR + r')(?=\s|$)', normalizar(texto))
        if resumo:
            valor = resumo[1]
    return data, valor


def fornecedor_nf(texto):
    secao = re.search(r'prestador\s*/\s*fornecedor(.*?)(?:tomador\s*/|$)', texto, re.I | re.S)
    if secao:
        nome = re.search(r'nome\s*/\s*nome empresarial[^\n]*\n[ \t]*([^\n]+)', secao[1], re.I)
        if nome:
            return re.split(r'\s{2,}', nome[1].strip())[0]
    return ''


def planilha(nota, parcelas, tipo_rateio='Rateio TOTVS RM'):
    arquivo, nome_aba = MODELOS[tipo_rateio]
    wb = load_workbook(Path(__file__).with_name(arquivo))
    aba = wb[nome_aba]
    aba['B29'] = 'Total EC'
    if nota.get('fornecedor'):
        aba['B8'] = nota['fornecedor']
        aba['B8'].data_type = 's'
    aba['B9'] = nota['numero']
    aba['B10'] = datetime.strptime(nota['emissao'], '%d/%m/%Y')
    aba['B10'].number_format = 'dd/mm/yyyy'
    aba['E10'] = float(nota['valor'])
    for linha in (10, *range(14,30)):
        aba[f'E{linha}'].number_format = '[$R$-416] #,##0.00'
    aba['A38'].number_format = 'dd/mm/yyyy'
    for linha in (12, *range(14, 29)):
        for coluna in ('A', 'B'):
            celula = aba[f'{coluna}{linha}']
            fonte = copy(celula.font)
            fonte.sz = 8
            celula.font = fonte
            alinhamento = copy(celula.alignment)
            alinhamento.shrinkToFit = True
            celula.alignment = alinhamento
    aba.print_area = 'A1:E39'
    aba.sheet_properties.pageSetUpPr.fitToPage = True
    aba.page_setup.fitToWidth = 1
    aba.page_setup.fitToHeight = 0
    saida = BytesIO()
    wb.save(saida)
    return saida.getvalue()


def moeda(v):
    return f'{v:,.2f}'.replace(',', '_').replace('.', ',').replace('_', '.')


def valor_decimal(s):
    s = str(s).strip().removeprefix('R$').strip()
    if not re.fullmatch(r'(?:\d{1,3}(?:\.\d{3})+|\d+),\d{2}|\d+(?:\.\d{1,2})?', s):
        raise ValueError('Informe um valor como 1.959,22.')
    v = Decimal(s.replace('.', '').replace(',', '.') if ',' in s else s)
    if v <= 0:
        raise ValueError('O valor deve ser positivo.')
    return v


def rateio(v):
    cents = int(v * 100)
    total = sum(USUARIOS)
    parts = [q*cents//total for q in USUARIOS]
    order = sorted(range(len(parts)), key=lambda i: -(USUARIOS[i]*cents % total))
    for i in order[:cents-sum(parts)]:
        parts[i] += 1
    return [Decimal(c)/100 for c in parts]


def gerar_pdf(n, nf, boletos):
    with fitz.open() as out:
        for data in [nf, *boletos]:
            with fitz.open(stream=data, filetype='pdf') as src:
                if not src.is_pdf or src.needs_pass or not len(src):
                    raise ValueError('PDF inválido ou protegido.')
                out.insert_pdf(src)
        page = out.new_page(width=595.32, height=841.92)
        page.insert_image(page.rect, filename=str(ROOT/'modelo.png'))
        def campo(x, y, s, direita=False):
            size = 8
            if direita:
                x -= fitz.get_text_length(s, fontsize=size)
            page.insert_text((x, y), s, fontsize=size)
        campo(143, 165, n['numero'])
        campo(143, 180, n['emissao'])
        campo(501, 180, moeda(n['valor']), True)
        for i, v in enumerate(rateio(n['valor'])):
            campo(498, 237+i*14.27, moeda(v) if v else '-', True)
        campo(498, 451.2, moeda(n['valor']), True)
        campo(72, 580, datetime.now().strftime('%d/%m/%Y'))
        return out.tobytes(deflate=True)


def texto(data):
    with fitz.open(stream=data, filetype='pdf') as doc:
        if not doc.is_pdf or doc.needs_pass:
            raise ValueError('Documento inválido ou protegido.')
        return '\n'.join(page.get_text(sort=True) for page in doc)


def sugestoes(body, nf):
    return dados_nf(leitura(nf), body)


@st.cache_data(show_spinner=False, persist=False, ttl=900)
def sugestoes_sessao(sessao, pdf, boleto=False, corpo=''):
    def extrair(texto_pdf):
        return dados_boleto(texto_pdf) if boleto else dados_nf(texto_pdf, corpo)
    campos = extrair(leitura(pdf))
    if all(campos) or not shutil.which('tesseract'):
        return campos
    segunda_leitura = extrair(leitura(pdf, forcar_ocr=True))
    return tuple(original or alternativo for original, alternativo in zip(campos, segunda_leitura))


def quadro(notas):
    rows = ''.join('<tr>'+''.join('<td>'+escape(str(n[k]))+'</td>' for k in ('numero','emissao','vencimento','total','obs'))+'</tr>' for n in notas)
    return '<p>Prezados, seguem as notas fiscais TOTVS com os boletos e rateios.</p><table border="1"><tr><th>NF</th><th>Emissão</th><th>Vencimento(s)</th><th>Valor da NF</th><th>Observações</th></tr>'+rows+'</table>'


def eml(notas):
    m = EmailMessage()
    m['Subject'] = ASSUNTO
    m.set_content('Seguem as notas fiscais TOTVS, com boletos e rateios.')
    m.add_alternative(quadro(notas), subtype='html')
    for n in notas:
        p = LOTE/n['numero']/n.get('versao', '')/'documento.pdf'
        m.add_attachment(p.read_bytes(), maintype='application', subtype='pdf', filename=f"NF_{n['numero']}.pdf")
    return m.as_bytes()


def mensagem_valida(remetente, assunto):
    return parseaddr(remetente)[1].lower() == REMETENTE and bool(re.search(r'nota fiscal|faturamento', assunto, re.I))


def atomico(path, data):
    tmp = path.with_name('.' + uuid4().hex)
    try:
        tmp.write_bytes(data)
        tmp.replace(path)
    finally:
        tmp.unlink(missing_ok=True)


def tipo(s):
    if re.search(r'\bpix\b|\brps\b|guia de atendimento', s, re.I):
        return ''
    if re.search(r'boleto|parcela\s*\d+|recibo do (?:pagador|sacado)|ficha de compensa', s, re.I):
        return 'boleto'
    if re.search(r'danfse|danfs-e|danfe|nota fiscal|\bnfs?-?e?\b', s.replace('_',' '), re.I):
        return 'nf'
    return ''


def links(html):
    soup = BeautifulSoup(html, 'html.parser')
    result = []
    for a in soup.select('a[href]'):
        label = a.get_text(' ', strip=True)
        classe = tipo(label)
        if not classe and re.fullmatch(r'(?:clique\s+)?aqui', label, re.I):
            # O texto logo após cada âncora distingue NF, RPS e guia.
            trecho = ''
            for sibling in a.next_siblings:
                if getattr(sibling,'name',None) in ('a','br','p','div'):
                    break
                trecho += ' '+(sibling.get_text(' ',strip=True) if hasattr(sibling,'get_text') else str(sibling))
                if len(trecho)>180: break
            classe = tipo(trecho[:180])
        item = (classe, a['href'].strip())
        if classe and item not in result: result.append(item)
    return result


def baixar(url, nivel=0):
    hosts = (ROOT/'dominios.txt').read_text(encoding='utf8').lower().splitlines()
    for _ in range(5):
        u = urlsplit(url)
        if u.scheme!='https' or not u.hostname or u.username or u.password or u.port not in (443,None) or not any(u.hostname==h or u.hostname.endswith('.'+h) for h in hosts if h.strip()):
            raise ValueError('Confira o domínio do documento ('+str(u.hostname)+') e, se autorizado, inclua-o em dominios.txt.')
        with requests.get(url, allow_redirects=False, timeout=(8,25), stream=True) as r:
            if r.is_redirect:
                url=urljoin(url,r.headers['Location'])
                continue
            r.raise_for_status()
            buf=bytearray()
            for b in r.iter_content(65536):
                buf.extend(b)
                if len(buf)>35_000_000: raise ValueError('Documento excede 35 MB.')
            if bytes(buf[:1024]).find(b'%PDF-')>=0:
                texto(bytes(buf))
                return bytes(buf)
            if nivel==0:
                soup=BeautifulSoup(bytes(buf),'html.parser')
                candidatos=[a['href'] for a in soup.select('a[href]') if re.search(r'pdf|baixar|download|imprimir',a.get_text(' ',strip=True)+' '+a['href'],re.I)]
                if len(set(candidatos))==1:
                    return baixar(urljoin(url,candidatos[0]),1)
            raise ValueError('Página sem PDF direto. Abra o link no Outlook e carregue o PDF na conferência.')
    raise ValueError('Excesso de redirecionamentos.')


def importar_dados(uid, remetente, assunto, html, anexos):
    if not mensagem_valida(remetente, assunto): raise ValueError('O remetente ou assunto não corresponde a um faturamento da TOTVS.')
    pasta=FILA/sha256(uid.encode()).hexdigest()
    pasta.mkdir(parents=True,exist_ok=True)
    if (pasta/'pronto.json').exists(): return pasta
    body=BeautifulSoup(html,'html.parser').get_text(' ',strip=True)
    erros=[]
    grupos={'nf':[], 'boleto':[], 'outro':[]}
    def salvar(k,b):
        nome=k+'_'+sha256(b).hexdigest()[:20]+'.pdf'
        if nome not in grupos[k]:
            atomico(pasta/nome,b)
            grupos[k].append(nome)
    for nome,b in anexos:
        if not nome.lower().endswith('.pdf'): continue
        try:
            k=tipo(nome) or tipo(texto(b)[:1600]) or 'outro'
            salvar(k,b)
        except Exception as e: erros.append(str(e))
    destinos=links(html)
    for k in ('nf','boleto'):
        urls=[u for c,u in destinos if c==k]
        if grupos[k] and (k=='nf' or len(urls)<=1): continue
        for u in urls:
            cache=pasta/('link_'+sha256(u.encode()).hexdigest())
            try:
                b=cache.read_bytes() if cache.exists() else baixar(u)
                if not cache.exists(): atomico(cache,b)
                salvar(k,b)
            except Exception as e: erros.append(str(e))
    meta=dict(assunto=assunto,corpo=body,arquivos=grupos,avisos=erros)
    completo=len(grupos['nf'])==1 and bool(grupos['boleto']) and not erros and not grupos['outro']
    if completo:
        nf=(pasta/grupos['nf'][0]).read_bytes()
        num,emi,v=sugestoes(body,nf)
        if num and emi and v:
            n=dict(numero=num,emissao=emi,valor=valor_decimal(v),fornecedor=fornecedor_nf(texto(nf)))
            docs = [(pasta/p).read_bytes() for p in grupos['boleto']]
            parcelas = [dados_boleto(leitura(doc)) for doc in docs]
            if all(venc and val for venc, val in parcelas):
                try:
                    previa = unir([nf, *docs, excel_pdf(planilha(n, parcelas))])
                    atomico(pasta/'previa.pdf', previa)
                except (ValueError, OSError, subprocess.SubprocessError):
                    pass
    atomico(pasta/'mensagem.json',json.dumps(meta,ensure_ascii=False).encode())
    if completo: atomico(pasta/'pronto.json',b'{}')
    return pasta

def converter_planilha_linux(data):
    # O Calc exporta as abas visíveis. Restrinja a exportação à aba do rateio.
    with tempfile.TemporaryDirectory() as temp:
        pasta = Path(temp)
        planilha = pasta / 'rateio.xlsx'
        with ZipFile(BytesIO(data)) as original, ZipFile(planilha, 'w') as editado:
            for parte in original.infolist():
                conteudo = original.read(parte)
                if parte.filename == 'xl/workbook.xml':
                    xml = ElementTree.fromstring(conteudo)
                    abas = xml.findall('.//{*}sheets/{*}sheet')
                    if not abas:
                        raise ValueError('A planilha não contém abas.')
                    view = xml.find('.//{*}workbookView')
                    ativa = int(view.get('activeTab', '0')) if view is not None else 0
                    alvo = next((i for i, a in enumerate(abas) if a.get('name') == 'Geral Usuários'), ativa)
                    for i, aba in enumerate(abas):
                        aba.set('state', 'visible' if i == alvo else 'hidden')
                    if view is not None:
                        view.set('activeTab', str(alvo))
                        view.set('firstSheet', str(alvo))
                    conteudo = ElementTree.tostring(xml, encoding='utf-8', xml_declaration=True)
                editado.writestr(parte, conteudo)
        subprocess.run([shutil.which('libreoffice') or 'soffice', '-env:UserInstallation='+ (pasta/'perfil').as_uri(),
                        '--headless', '--convert-to', 'pdf:calc_pdf_Export', '--outdir',
                        str(pasta), str(planilha)], check=True, capture_output=True, timeout=90)
        pdf = planilha.with_suffix('.pdf')
        if not pdf.exists():
            raise ValueError('Não foi possível converter o rateio. Envie-o em PDF.')
        return pdf.read_bytes()

def excel_pdf(data):
    if sys.platform != 'win32':
        return converter_planilha_linux(data)
    import pythoncom
    from win32com.client import DispatchEx
    pythoncom.CoInitialize()
    try:
        with tempfile.TemporaryDirectory() as tmp:
            p=Path(tmp)/'rateio.xlsx'
            p.write_bytes(data)
            excel=DispatchEx('Excel.Application')
            try:
                excel.DisplayAlerts=False
                excel.AutomationSecurity=3
                wb=excel.Workbooks.Open(str(p),UpdateLinks=0,ReadOnly=True)
                sheet=next((s for s in wb.Worksheets if s.Name=='Geral Usuários'),wb.ActiveSheet)
                sheet.ExportAsFixedFormat(0,str(p.with_suffix('.pdf')))
                return p.with_suffix('.pdf').read_bytes()
            finally: excel.Quit()
    finally: pythoncom.CoUninitialize()


def unir(arquivos):
    with fitz.open() as out:
        for data in arquivos:
            with fitz.open(stream=data,filetype='pdf') as doc:
                if not doc.is_pdf or doc.needs_pass or not len(doc): raise ValueError('PDF inválido ou protegido.')
                out.insert_pdf(doc)
        return out.tobytes(deflate=True)


def anexar_msg(f):
    import extract_msg
    from io import BytesIO
    data=f.getvalue()
    with extract_msg.openMsg(BytesIO(data)) as msg:
        html=msg.htmlBody or msg.body or ''
        if isinstance(html,bytes):
            from bs4 import UnicodeDammit
            html=UnicodeDammit(html).unicode_markup or ''
        return importar_dados(sha256(data).hexdigest(),msg.sender or '',msg.subject or '',html,[(a.longFilename or a.shortFilename or '',a.data) for a in msg.attachments])


def incluir(n,pdf,xlsx=None):
    destino=LOTE/n['numero']
    with tempfile.TemporaryDirectory(dir=LOTE.parent) as tmp:
        new=Path(tmp)/'nota'
        new.mkdir()
        (new/'documento.pdf').write_bytes(pdf)
        if xlsx:
            (new/'rateio.xlsx').write_bytes(xlsx)
        (new/'nota.json').write_text(json.dumps(n),encoding='utf8')
        if destino.exists(): raise ValueError('Esta NF já está no lote.')
        new.rename(destino)



def cabecalho_fiscal():
    logo = b64encode((ROOT / 'ellenco_logo.svg').read_bytes()).decode('ascii')
    st.markdown(f"""
<style>
.ellenco-fiscal {{
    display: flex; align-items: stretch; overflow: hidden;
    background: #2a3f6c; border: 1px solid #2a3f6c;
    border-bottom: 4px solid #c73536; border-radius: 10px;
    margin-bottom: .7rem;
}}
.ellenco-marca {{
    display: grid; place-items: center; flex: 0 0 auto;
    background: #fff; padding: 1.1rem clamp(.8rem, 3vw, 2.4rem);
}}
.ellenco-marca img {{ display: block; width: clamp(88px, 15vw, 170px); height: auto; }}
.ellenco-fiscal h1 {{
    align-self: center; color: white; margin: 0; letter-spacing: -.025em;
    padding: 1rem clamp(.75rem, 3vw, 2.5rem);
    font-size: clamp(1.25rem, 3vw, 2.25rem); line-height: 1.15;
}}
</style>
<header class="ellenco-fiscal">
<div class="ellenco-marca"><img src="data:image/svg+xml;base64,{logo}" alt="Grupo Ellenco"></div>
<h1>Notas fiscais TOTVS</h1>
</header>
""", unsafe_allow_html=True)


def main():
    global FILA, LOTE
    st.set_page_config(page_title='Ellenco | Fiscal TOTVS', page_icon='📄', layout='wide')
    cabecalho_fiscal()
    if sys.platform != 'win32':
        if '_pasta_fiscal' not in st.session_state:
            st.session_state['_pasta_fiscal'] = tempfile.TemporaryDirectory(prefix='fiscal_')
        base = Path(st.session_state['_pasta_fiscal'].name)
        FILA, LOTE = base/'entrada', base/'lote'
        st.caption('Os documentos ficam nesta sessão. Baixe o lote antes de fechar a página.')
    LOTE.mkdir(parents=True, exist_ok=True)
    FILA.mkdir(parents=True, exist_ok=True)
    tipo_rateio = st.radio('Tipo de rateio', list(MODELOS), index=1, horizontal=True)
    modo=st.radio('Origem dos documentos',['Upload manual','E-mail da TOTVS'],horizontal=True)
    nf=None
    boletos=[]
    arquivo_rateio=None
    body=''
    if modo=='Upload manual':
        st.subheader('Vincular documentos')
        a,b,c=st.columns(3)
        f=a.file_uploader('1. NF ou fatura (com ou sem boleto no mesmo PDF)',type='pdf')
        bs=b.file_uploader('2. Boletos em arquivos separados',type='pdf',accept_multiple_files=True)
        with c.expander('Usar um rateio já preenchido (opcional)'):
            arquivo_rateio=st.file_uploader('Rateio alternativo',type=['pdf','xlsx'])
        nf=f.getvalue() if f else None
        boletos=[x.getvalue() for x in bs]
    else:
        st.subheader('Faturamentos recebidos')
        st.caption('Importe a mensagem original (.msg) para buscar os documentos da TOTVS.' if sys.platform != 'win32' else 'O monitor local do Outlook verifica a pasta selecionada a cada minuto.')
        if st.button('Atualizar lista'): st.rerun()
        with st.expander('Importar uma mensagem salva'):
            f=st.file_uploader('E-mail original',type='msg')
            if f and st.button('Importar mensagem'):
                try: anexar_msg(f);st.success('Mensagem processada.')
                except Exception as exc: st.error(str(exc))
        itens={p.parent:json.loads(p.read_text(encoding='utf8')) for p in sorted(FILA.glob('*/mensagem.json'),key=lambda p:p.stat().st_mtime,reverse=True)}
        if itens:
            pasta=st.selectbox('E-mail',list(itens),format_func=lambda p:itens[p]['assunto'])
            meta=itens[pasta]
            body=meta['corpo']
            for aviso in meta['avisos']: st.warning(aviso)
            g=meta['arquivos']
            nomes=g['nf']+g['boleto']+g['outro']
            if tipo_rateio == 'Rateio TOTVS RM' and (pasta/'previa.pdf').exists(): st.download_button('Baixar prévia automática para conferência',(pasta/'previa.pdf').read_bytes(),'Previa_TOTVS.pdf')
            escolha=st.selectbox('PDF da NF',['']+nomes,index=1 if g['nf'] else 0,key='n'+pasta.name)
            bs=st.multiselect('PDFs de boleto',nomes,default=g['boleto'],key='b'+pasta.name)
            nf=(pasta/escolha).read_bytes() if escolha else None
            boletos=[(pasta/x).read_bytes() for x in bs]
            with st.expander('Completar ou substituir os documentos'):
                f=st.file_uploader('Substituir NF',type='pdf',key='nf'+pasta.name)
                extras=st.file_uploader('Adicionar boletos',type='pdf',accept_multiple_files=True,key='bol'+pasta.name)
                if f: nf=f.getvalue()
                boletos.extend(x.getvalue() for x in extras)
        else: st.info('Importe um arquivo .msg ou selecione Upload manual.')

    gerar_unico = False
    if nf and not boletos:
        gerar_unico = st.button('Gerar rateio com boleto no mesmo PDF', type='primary')
    chave = None
    if nf and (boletos or gerar_unico):
        try:
            documentos = [nf, *boletos]
            if len(set(documentos)) != len(documentos):
                raise ValueError('O mesmo PDF foi selecionado mais de uma vez.')
            alternativo = arquivo_rateio.getvalue() if arquivo_rateio else None
            chave = sha256(b''.join(sha256(doc).digest() for doc in [*documentos, alternativo or b''])).hexdigest()
            origem_docs = chave
            selecionado = 'Rateio anexado' if alternativo else tipo_rateio
            chave = sha256((origem_docs + selecionado).encode()).hexdigest()
            if chave != st.session_state.get('removido'):
                sessao = st.session_state.setdefault('chave_leitura', uuid4().hex)
                num, emi, v = sugestoes_sessao(sessao, nf, corpo=body)
                parcelas = [sugestoes_sessao(sessao, doc, boleto=True) for doc in boletos]
                if gerar_unico:
                    vencimento, valor_boleto = sugestoes_sessao(sessao, nf, boleto=True)
                    if vencimento or valor_boleto:
                        parcelas.append((vencimento, valor_boleto))
                faltam = []
                if not re.fullmatch(r'\d{1,24}', num):
                    faltam.append('número da NF ou fatura')
                if not alternativo:
                    for nome, dado in [('emissão da NF ou fatura', emi), ('valor total da NF ou fatura', v)]:
                        if not dado:
                            faltam.append(nome)
                if faltam:
                    raise ValueError('A leitura automática não identificou: '+', '.join(faltam)+'. Envie o PDF original ou uma cópia mais legível.')
                registro = LOTE/num/'nota.json'
                existente = json.loads(registro.read_text(encoding='utf8')) if registro.exists() else {}
                mesma_origem = existente.get('documentos', existente.get('origem')) == origem_docs
                if existente and not mesma_origem:
                    st.warning(f'A NF {num} já está no lote com outros documentos. Para substituir, remova a versão anterior abaixo.')
                elif existente.get('origem') != chave:
                    with st.spinner('Gerando o rateio e reunindo os documentos…'):
                        valor = valor_decimal(v) if v else None
                        nota = dict(numero=num, emissao=emi, obs=selecionado, tipo_rateio=selecionado, documentos=origem_docs,
                                    vencimento=', '.join(d for d, _ in parcelas if d),
                                    total=moeda(valor) if valor else '', origem=chave)
                        xlsx = None
                        if alternativo:
                            if alternativo in documentos:
                                raise ValueError('O rateio alternativo é igual à NF ou ao boleto.')
                            complemento = excel_pdf(alternativo) if arquivo_rateio.name.lower().endswith('.xlsx') else alternativo
                        else:
                            nota['fornecedor'] = fornecedor_nf(texto(nf))
                            xlsx = planilha(dict(nota, valor=valor), parcelas, tipo_rateio)
                            complemento = excel_pdf(xlsx)
                        pdf = unir([*documentos, complemento])
                        if existente:
                            # Publica o novo par de arquivos antes de apontar o lote para ele.
                            pasta_nota = registro.parent
                            nota['versao'] = chave
                            pasta_versao = pasta_nota/chave
                            pasta_versao.mkdir(exist_ok=True)
                            atomico(pasta_versao/'documento.pdf', pdf)
                            if xlsx:
                                atomico(pasta_versao/'rateio.xlsx', xlsx)
                            atomico(registro, json.dumps(nota).encode())
                        else:
                            incluir(nota, pdf, xlsx)
                    st.success(f'Rateio da NF {num} disponível no lote.')
        except Exception as exc:
            st.error(str(exc))
    if chave != st.session_state.get('removido'):
        st.session_state.pop('removido', None)

    st.divider()
    st.subheader('Lote para o Fiscal')
    notas=[json.loads(p.read_text(encoding='utf8')) for p in sorted(LOTE.glob('*/nota.json'))]
    if notas:
        for n in notas:
            a,b=st.columns([4,1])
            pasta_nota = LOTE/n['numero']
            p = pasta_nota/n.get('versao', '')
            a.caption(n.get('tipo_rateio', 'Rateio TOTVS RM'))
            a.download_button('Baixar NF '+n['numero']+' com boleto e rateio',(p/'documento.pdf').read_bytes(),'NF_'+n['numero']+'.pdf','application/pdf')
            if b.button('Remover',key='del'+n['numero']):
                if chave and n.get('origem') == chave:
                    st.session_state['removido'] = chave
                shutil.rmtree(pasta_nota)
                st.rerun()
        if sys.platform == 'win32' and st.button('Abrir rascunho no Outlook'):
            try:
                from outlook import rascunho
                rascunho(notas)
            except Exception as exc: st.error(str(exc))
    else: st.caption('O lote aparecerá aqui após a leitura da NF e dos boletos.')


if __name__ == '__main__':
    main()



