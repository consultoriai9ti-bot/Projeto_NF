from datetime import datetime
from decimal import Decimal
from hashlib import sha256
import json
from pathlib import Path
import re
import shutil
import tempfile
import fitz
import streamlit as st
from core import FILA, LOTE, eml, gerar_pdf, moeda, sugestoes, valor_decimal
from entrada import importar_dados

st.set_page_config(page_title='Ellenco | Fiscal TOTVS',page_icon='📄',layout='wide')
st.title('Notas fiscais TOTVS')
LOTE.mkdir(parents=True,exist_ok=True)
FILA.mkdir(parents=True,exist_ok=True)


def excel_pdf(data):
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


def incluir(n,pdf):
    destino=LOTE/n['numero']
    with tempfile.TemporaryDirectory(dir=LOTE.parent) as tmp:
        new=Path(tmp)/'nota'
        new.mkdir()
        (new/'documento.pdf').write_bytes(pdf)
        (new/'nota.json').write_text(json.dumps(n),encoding='utf8')
        if destino.exists(): raise ValueError('Esta NF já está no lote.')
        new.rename(destino)


modo=st.radio('Origem dos documentos',['E-mail da TOTVS','Upload manual'],horizontal=True)
nf=None
boletos=[]
rateio=None
body=''
if modo=='Upload manual':
    st.subheader('Vincular documentos')
    a,b,c=st.columns(3)
    f=a.file_uploader('1. Nota fiscal',type='pdf')
    bs=b.file_uploader('2. Boleto(s), na ordem desejada',type='pdf',accept_multiple_files=True)
    rateio=c.file_uploader('3. Rateio preenchido',type=['pdf','xlsx'])
    nf=f.getvalue() if f else None
    boletos=[x.getvalue() for x in bs]
else:
    st.subheader('Faturamentos recebidos')
    st.caption('Abra Iniciar.bat no Windows para manter o monitor do Outlook em execução.')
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
        if (pasta/'previa.pdf').exists(): st.download_button('Baixar prévia automática para conferência',(pasta/'previa.pdf').read_bytes(),'Previa_TOTVS.pdf')
        escolha=st.selectbox('PDF da NF',['']+nomes,index=1 if g['nf'] else 0,key='n'+pasta.name)
        bs=st.multiselect('PDFs de boleto',nomes,default=g['boleto'],key='b'+pasta.name)
        nf=(pasta/escolha).read_bytes() if escolha else None
        boletos=[(pasta/x).read_bytes() for x in bs]
        with st.expander('Completar ou substituir os documentos'):
            f=st.file_uploader('Substituir NF',type='pdf',key='nf'+pasta.name)
            extras=st.file_uploader('Adicionar boletos',type='pdf',accept_multiple_files=True,key='bol'+pasta.name)
            if f: nf=f.getvalue()
            boletos.extend(x.getvalue() for x in extras)
    else: st.info('Aguardando e-mails do monitor. Você também pode importar um .msg ou usar o upload manual.')

if nf and boletos and (modo!='Upload manual' or rateio):
    try:
        if len(set([nf,*boletos]))!=len(boletos)+1: raise ValueError('O mesmo documento foi selecionado mais de uma vez.')
        manual=modo=='Upload manual'
        num,emi,v=sugestoes(body,nf)
        key=sha256(nf+b''.join(boletos)+(rateio.getvalue() if manual else b'')).hexdigest()
        with st.form(key):
            c1,c2,c3=st.columns(3)
            num=c1.text_input('Número da NF',num)
            emi=c2.text_input('Emissão (DD/MM/AAAA)',emi)
            v=c3.text_input('Valor total da NF'+(' (opcional)' if manual else ''),v)
            venc=st.text_input('Vencimento(s) do boleto (opcional)')
            obs=st.text_input('Observações','RM - Suporte e Manutenção')
            ok=st.checkbox('Conferi a nota e os documentos vinculados.')
            gerar=st.form_submit_button('Vincular e incluir no lote',type='primary')
        if gerar:
            if not ok or not re.fullmatch(r'\d{1,24}',num): raise ValueError('Confira os documentos e informe o número da NF.')
            if emi or not manual: datetime.strptime(emi,'%d/%m/%Y')
            valor=valor_decimal(v) if v or not manual else None
            n=dict(numero=num,emissao=emi,obs=obs,vencimento=venc,total=moeda(valor) if valor else '')
            if manual:
                r=rateio.getvalue()
                if rateio.name.lower().endswith('.xlsx'): r=excel_pdf(r)
                if r in [nf,*boletos]: raise ValueError('Selecione um rateio diferente da NF e dos boletos.')
                pdf=unir([nf,*boletos,r])
            else: pdf=gerar_pdf(dict(n,valor=valor),nf,boletos)
            incluir(n,pdf)
            st.success('NF '+num+' vinculada e disponível no lote.')
    except Exception as exc: st.error(str(exc))

st.divider()
st.subheader('Lote para o Fiscal')
notas=[json.loads(p.read_text(encoding='utf8')) for p in sorted(LOTE.glob('*/nota.json'))]
if notas:
    for n in notas:
        a,b=st.columns([4,1])
        p=LOTE/n['numero']
        a.download_button('Baixar NF '+n['numero']+' com boleto e rateio',(p/'documento.pdf').read_bytes(),'NF_'+n['numero']+'.pdf','application/pdf')
        if b.button('Remover',key='del'+n['numero']): shutil.rmtree(p);st.rerun()
    st.download_button('Baixar e-mail do lote (.eml)',eml(notas),'Envio_Fiscal_TOTVS.eml','message/rfc822')
    if st.button('Abrir rascunho no Outlook'):
        try:
            from outlook import rascunho
            rascunho(notas)
        except Exception as exc: st.error(str(exc))
else: st.caption('O lote aparecerá aqui após a conferência.')
