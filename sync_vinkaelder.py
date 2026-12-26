#!/usr/bin/env python3
"""Vinkælder: hent Excel fra OneDrive og byg GitHub Pages app."""
import os, re, json, base64, hashlib
from io import BytesIO
from pathlib import Path
import requests
from PIL import Image
from openpyxl import load_workbook

CLIENT_ID = '227717bb-0901-4692-b993-a98ff4e40a7b'
DRIVE_ID = 'B4BE01C40AF4F776'
ITEM_ID = 'B4BE01C40AF4F776!saf743bd8c6974975b25dcc63f5e3ddad'
SCOPES = 'Files.Read offline_access'
TOKEN_URL = 'https://login.microsoftonline.com/9188040d-6c67-4c5b-b112-36a304b66dad/oauth2/v2.0/token'
GRAPH_CONTENT = f'https://graph.microsoft.com/v1.0/drives/{DRIVE_ID}/items/{ITEM_ID}/content'
COUNTRIES = {'FRANKRIG':'Frankrig','ITALIEN':'Italien','SPANIEN':'Spanien','TYSKLAND':'Tyskland','PORTUGAL':'Portugal','USA':'USA','CANADA':'Canada','ARGENTINA':'Argentina','AUSTRALIEN':'Australien','NEW ZEALAND':'New Zealand'}
HEADERS = {'vin':['vin'], 'producent':['producent'], 'klassifikation':['klassifikation / appelation','klassifikation / appellation','appellation'], 'placering':['hylde','placering'], 'type':['type'], 'aargang':['årgang','aargang'], 'antal':['antal'], 'drik':['drikkes','drikkevindue'], 'rating':['rating'], 'pris':['pris'], 'koeb':['købt','koeb']}

def get_access_token():
    refresh=os.environ.get('MS_REFRESH_TOKEN','').strip()
    if not refresh: raise SystemExit('MS_REFRESH_TOKEN mangler.')
    r=requests.post(TOKEN_URL,data={'client_id':CLIENT_ID,'grant_type':'refresh_token','refresh_token':refresh,'scope':SCOPES},timeout=60)
    if not r.ok: raise SystemExit(f'Microsoft-login kunne ikke fornyes: HTTP {r.status_code} {r.text[:300]}')
    return r.json()['access_token']

def download_workbook(token,target):
    r=requests.get(GRAPH_CONTENT,headers={'Authorization':f'Bearer {token}'},timeout=600)
    r.raise_for_status(); Path(target).write_bytes(r.content)
    print(f'Hentede {len(r.content):,} bytes fra OneDrive-masteren.')

def image_data_uri(img):
    pic=Image.open(BytesIO(img._data())); pic.seek(0); pic=pic.convert('RGB')
    pic.thumbnail((360,520),Image.Resampling.LANCZOS)
    out=BytesIO(); pic.save(out,'JPEG',quality=72,optimize=True)
    return 'data:image/jpeg;base64,'+base64.b64encode(out.getvalue()).decode('ascii')

def clean(v):
    return str(v).strip() if v is not None else ''

def extract_wines(xlsx):
    wb=load_workbook(xlsx,data_only=True)
    wines=[]; row_key={}
    for ws in wb.worksheets:
        base=ws.title.strip().upper()
        if base not in COUNTRIES: continue
        found={clean(ws.cell(2,c).value).casefold():c for c in range(1,min(ws.max_column,40)+1) if clean(ws.cell(2,c).value)}
        cols={key:next((found[n] for n in names if n in found),None) for key,names in HEADERS.items()}
        required=['vin','producent','aargang','antal']
        if any(cols[k] is None for k in required):
            raise ValueError(f'Arket {ws.title!r} mangler kolonner: {[k for k in required if cols[k] is None]}')
        def val(r,k): return ws.cell(r,cols[k]).value if cols[k] is not None else None
        region=''
        for r in range(3,ws.max_row+1):
            a=ws.cell(r,1).value
            name=val(r,'vin')
            if a and not name and clean(a).casefold()!='total': region=clean(a)
            if not name or clean(name).casefold()=='vin': continue
            try: qty=int(val(r,'antal'))
            except (ValueError,TypeError): continue
            if qty<=0: continue
            price=val(r,'pris')
            if not isinstance(price,(int,float)) or isinstance(price,bool): price=None
            wine={'id':len(wines)+1,'land':COUNTRIES[base],'region':region,
                  'producent':clean(val(r,'producent')),'vin':clean(name),
                  'klassifikation':clean(val(r,'klassifikation')),
                  'placering':clean(val(r,'placering')),'type':clean(val(r,'type')),
                  'aargang':val(r,'aargang'),'antal':qty,'drik':val(r,'drik'),
                  'rating':val(r,'rating'),'pris':price,
                  'pris_fl':price/qty if price is not None else None,
                  'koeb':val(r,'koeb'),'favorit':'Nej','snart':'Nej','tjek':'',
                  'kilde':ws.title,'raekke':r}
            wines.append(wine); row_key[(ws.title,r)]=wine
        print(f'{ws.title!r}: {sum(w["kilde"]==ws.title for w in wines)} vinposter')
    for ws in wb.worksheets:
        if ws.title.strip().upper() not in COUNTRIES: continue
        for img in ws._images:
            try: r=img.anchor._from.row+1
            except Exception: continue
            wine=row_key.get((ws.title,r))
            if wine:
                try: wine['label']=image_data_uri(img)
                except Exception as exc: print(f'Billede sprang over {ws.title} række {r}: {exc}')
    return wines

def update_html(wines,template,output):
    html=Path(template).read_text(encoding='utf-8')
    data=json.dumps(wines,ensure_ascii=False,separators=(',',':')).replace('</','<\\/')
    new,n=re.subn(r'const wines=\[.*?\];const \$=',lambda m:'const wines='+data+';const $=',html,count=1,flags=re.S)
    if n!=1: raise SystemExit('Kunne ikke finde appens datafelt i app_template.html')
    bottles=sum(w['antal'] for w in wines)
    total=sum(w['pris'] for w in wines if isinstance(w['pris'],(int,float)))
    new=re.sub(r'<b id="totalB">.*?</b>',f'<b id="totalB">{bottles}</b>',new,count=1)
    new=re.sub(r'<b>\d+</b><small>vinposter</small>',f'<b>{len(wines)}</b><small>vinposter</small>',new,count=1)
    formatted=f'{total:,.0f}'.replace(',','.')
    new=re.sub(r'<b>[\d.]+ kr\.</b><small>registreret pris</small>',f'<b>{formatted} kr.</b><small>registreret pris</small>',new,count=1)
    Path(output).write_text(new,encoding='utf-8')
    print(f'Byggede {output}: {len(wines)} vinposter, {bottles} flasker, {sum("label" in w for w in wines)} etiketter.')

if __name__=='__main__':
    xlsx='VINKARTOTEK.xlsx'
    token=get_access_token(); download_workbook(token,xlsx)
    wines=extract_wines(xlsx)
    if not wines: raise SystemExit('Ingen vinposter fundet; den eksisterende app blev ikke ændret.')
    update_html(wines,'app_template.html','index.html')
