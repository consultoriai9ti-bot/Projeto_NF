import tempfile
from pathlib import Path
from app import ASSUNTO, LOTE, mensagem_valida, quadro
from app import importar_dados


def endereco(m):
    if m.SenderEmailType=='EX':
        return m.PropertyAccessor.GetProperty('http://schemas.microsoft.com/mapi/proptag/0x5D01001F')
    return m.SenderEmailAddress or ''


def receber(m):
    sender=endereco(m)
    if not mensagem_valida(sender,m.Subject or ''): return
    with tempfile.TemporaryDirectory() as tmp:
        anexos=[]
        for i in range(1,m.Attachments.Count+1):
            a=m.Attachments.Item(i)
            if a.FileName.lower().endswith('.pdf'):
                p=Path(tmp)/f'{i}.pdf'
                a.SaveAsFile(str(p))
                anexos.append((a.FileName,p.read_bytes()))
        return importar_dados(m.EntryID,sender,m.Subject,m.HTMLBody or '',anexos)


def rascunho(notas):
    import pythoncom
    from win32com.client import Dispatch
    pythoncom.CoInitialize()
    try:
        mail=Dispatch('Outlook.Application').CreateItem(0)
        mail.Subject=ASSUNTO
        mail.HTMLBody=quadro(notas)
        for n in notas: mail.Attachments.Add(str(LOTE/n['numero']/n.get('versao', '')/'documento.pdf'),1,1,'NF_'+n['numero']+'.pdf')
        mail.Display()
    finally: pythoncom.CoUninitialize()
