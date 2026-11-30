import json
import time
import traceback
from datetime import datetime,timedelta
from win32com.client import Dispatch
from app import ROOT
from outlook import receber
from app import atomico

config=ROOT/'dados'/'monitor.json'
config.parent.mkdir(exist_ok=True)
ns=Dispatch('Outlook.Application').GetNamespace('MAPI')
if config.exists(): cfg=json.loads(config.read_text())
else:
    pasta=ns.PickFolder()
    if pasta is None: raise SystemExit('Seleção cancelada.')
    cfg=dict(pasta=pasta.EntryID,store=pasta.StoreID,desde=(datetime.now()-timedelta(days=1)).isoformat())
    atomico(config,json.dumps(cfg).encode())
print('Monitor ativo. A primeira busca inclui as últimas 24 horas.',flush=True)
while True:
    try:
        ns=Dispatch('Outlook.Application').GetNamespace('MAPI')
        folder=ns.GetFolderFromID(cfg['pasta'],cfg['store'])
        inicio=datetime.fromisoformat(cfg['desde'])
        agora=datetime.now()
        items=folder.Items
        items.Sort('[ReceivedTime]',True)
        ok=True
        for msg in items:
            if msg.Class!=43: continue
            if msg.ReceivedTime.replace(tzinfo=None)<inicio: break
            try:
                if 'totvs' in str(msg.SenderName).lower() or 'totvs' in str(msg.SenderEmailAddress).lower():
                    pasta=receber(msg)
                    if pasta and not (pasta/'mensagem.json').exists(): ok=False
            except Exception:
                traceback.print_exc()
                ok=False
        if ok:
            cfg['desde']=(agora-timedelta(days=1)).isoformat()
            atomico(config,json.dumps(cfg).encode())
    except Exception: traceback.print_exc()
    time.sleep(60)
