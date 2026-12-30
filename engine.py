"""Persistent purchasing engine: three Excel sources, five-field CBD, SQLite archive."""
from __future__ import annotations
import hashlib, io, os, shutil, sqlite3, uuid
from datetime import datetime, timezone
from pathlib import Path
import pandas as pd
from openpyxl import load_workbook

ROOT=Path(os.environ.get('PURCHASING_DATA_DIR',Path(__file__).parent/'data')).resolve()
SOURCE_NAMES=('price_database.xlsx','numune_2026.xlsx','tedarikci_bazinda.xlsx')
CBD_COLUMNS=['Supplier Code','Material Code','Offered Unit Price','2026 Annual Volume','Tool Cost']

def db():
 ROOT.mkdir(parents=True,exist_ok=True)
 conn=sqlite3.connect(ROOT/'purchasing.sqlite3',timeout=30)
 conn.execute('PRAGMA foreign_keys=ON');conn.execute('PRAGMA journal_mode=WAL')
 conn.execute('''CREATE TABLE IF NOT EXISTS offers(id TEXT PRIMARY KEY, supplier TEXT NOT NULL, original_name TEXT, sha256 TEXT UNIQUE, archived_path TEXT NOT NULL, created_at TEXT NOT NULL, status TEXT NOT NULL DEFAULT 'PENDING')''')
 conn.execute('''CREATE TABLE IF NOT EXISTS offer_lines(id INTEGER PRIMARY KEY AUTOINCREMENT, offer_id TEXT NOT NULL REFERENCES offers(id), material TEXT NOT NULL, old_price REAL NOT NULL, offered_price REAL NOT NULL, annual_volume INTEGER NOT NULL, new_tool_cost REAL, old_tool_cost REAL NOT NULL, gross_saving REAL NOT NULL, net_saving REAL NOT NULL, pct_saving REAL NOT NULL, status TEXT NOT NULL DEFAULT 'PENDING')''')
 conn.execute('''CREATE TABLE IF NOT EXISTS audit(id INTEGER PRIMARY KEY AUTOINCREMENT, at TEXT, event TEXT, offer_id TEXT, detail TEXT)''')
 conn.commit();return conn

def initialize():
 (ROOT/'sources').mkdir(parents=True,exist_ok=True)
 (ROOT/'cbd_archive').mkdir(parents=True,exist_ok=True)
 seed=Path(__file__).parent/'data'/'sources'
 for name in SOURCE_NAMES:
  target=ROOT/'sources'/name
  if not target.exists():
   if (seed/name).resolve()!=target.resolve() and (seed/name).exists():shutil.copy2(seed/name,target)
   else:raise FileNotFoundError(f'Eksik temel dosya: {target}')
 with db():pass

def sources():
 initialize()
 return {name:pd.read_excel(ROOT/'sources'/name,engine='openpyxl') for name in SOURCE_NAMES}

def master():
 d=sources();p=d['price_database.xlsx'];n=d['numune_2026.xlsx'];v=d['tedarikci_bazinda.xlsx']
 key=['Material Code','Supplier Code']
 if p.duplicated(key).any() or n.duplicated(key).any():raise ValueError('Temel dosyalarda tekrarlanan malzeme/tedarikçi anahtarı')
 if set(map(tuple,p[key].values))!=set(map(tuple,n[key].values)):raise ValueError('Price Database ve Numune anahtarları uyuşmuyor')
 for col in ['Material Name','Material Type']:
  check=p[key+[col]].merge(n[key+[col]],on=key,suffixes=('_p','_n'))
  if not (check[col+'_p']==check[col+'_n']).all():raise ValueError(f'{col} tutarsız')
 check=p.merge(n,on=key,suffixes=('_p','_n'))
 if ((check['Current Unit Price']-check['Current Price']).abs()>0.00001).any():raise ValueError('Fiyatlar uyuşmuyor')
 if ((check['Tool Cost_p']-check['Tool Cost_n']).abs()>0.00001).any():raise ValueError('Tool cost uyuşmuyor')
 grouped=v.groupby(key,as_index=False)['Purchase Qty'].sum().rename(columns={'Purchase Qty':'Volume Check'})
 joined=p.merge(grouped,on=key,how='left')
 if joined['Volume Check'].isna().any() or (joined['Volume Check']!=joined['2026 Annual Volume']).any():raise ValueError('Aylık toplam ile yıllık alım uyuşmuyor')
 return p

def parse_cbd(data:bytes):
 if len(data)>12_000_000:raise ValueError('Dosya 12 MB sınırını aşıyor')
 try:df=pd.read_excel(io.BytesIO(data),sheet_name='CBD_OFFERS',engine='openpyxl')
 except Exception as e:raise ValueError('CBD_OFFERS sayfası okunamadı') from e
 if list(df.columns)!=CBD_COLUMNS:raise ValueError('CBD yalnızca sırasıyla şu 5 sütunu içermeli: '+', '.join(CBD_COLUMNS))
 if df.empty:raise ValueError('CBD boş')
 if df[['Supplier Code','Material Code','Offered Unit Price','2026 Annual Volume']].isna().any().any():raise ValueError('Zorunlu alan boş')
 df['Supplier Code']=df['Supplier Code'].astype(str).str.strip();df['Material Code']=df['Material Code'].astype(str).str.strip()
 if df['Supplier Code'].nunique()!=1:raise ValueError('Bir CBD yalnızca tek tedarikçiye ait olabilir')
 if df.duplicated(['Supplier Code','Material Code']).any():raise ValueError('Aynı CBD içinde tekrarlanan malzeme')
 for col in ['Offered Unit Price','2026 Annual Volume','Tool Cost']:
  df[col]=pd.to_numeric(df[col],errors='coerce')
 if df[['Offered Unit Price','2026 Annual Volume']].isna().any().any():raise ValueError('Geçersiz sayısal değer')
 if not df['Offered Unit Price'].between(1,20).all():raise ValueError('Teklif fiyatı 1–20 USD olmalı')
 if (df['2026 Annual Volume']<=0).any() or (df['2026 Annual Volume']%1!=0).any():raise ValueError('2026 hacmi pozitif tam sayı olmalı')
 if (df['Tool Cost'].dropna()<0).any():raise ValueError('Tool cost negatif olamaz')
 return df

def compare(data:bytes):
 df=parse_cbd(data);m=master();out=df.merge(m,on=['Supplier Code','Material Code'],how='left',validate='one_to_one',indicator=True)
 if (out['_merge']!='both').any():raise ValueError('Bilinmeyen malzeme/tedarikçi: '+', '.join(out.loc[out['_merge']!='both','Material Code']))
 if (out['2026 Annual Volume_x']!=out['2026 Annual Volume_y']).any():raise ValueError('CBD hacmi 2026 kaynak verisiyle uyuşmuyor')
 out['Gross Annual Saving']=(out['Current Unit Price']-out['Offered Unit Price'])*out['2026 Annual Volume_x']
 out['Net First-Year Saving']=out['Gross Annual Saving']-out['Tool Cost_x'].fillna(0)
 out['Net Saving %']=out['Net First-Year Saving']/(out['Current Unit Price']*out['2026 Annual Volume_x'])*100
 return out

def upload(data:bytes,filename:str):
 out=compare(data);digest=hashlib.sha256(data).hexdigest();supplier=out.iloc[0]['Supplier Code']
 conn=db()
 try:
  existing=conn.execute('SELECT id FROM offers WHERE sha256=?',(digest,)).fetchone()
  if existing:return existing[0],False
  offer_id=str(uuid.uuid4());stamp=datetime.now(timezone.utc).isoformat()
  folder=ROOT/'cbd_archive'/supplier;folder.mkdir(parents=True,exist_ok=True)
  path=folder/(offer_id+'.xlsx');path.write_bytes(data)
  try:
   with conn:
    conn.execute('INSERT INTO offers(id,supplier,original_name,sha256,archived_path,created_at) VALUES(?,?,?,?,?,?)',(offer_id,supplier,Path(filename).name,digest,str(path),stamp))
    for _,x in out.iterrows():
     conn.execute('''INSERT INTO offer_lines(offer_id,material,old_price,offered_price,annual_volume,new_tool_cost,old_tool_cost,gross_saving,net_saving,pct_saving) VALUES(?,?,?,?,?,?,?,?,?,?)''',(offer_id,x['Material Code'],float(x['Current Unit Price']),float(x['Offered Unit Price']),int(x['2026 Annual Volume_x']),None if pd.isna(x['Tool Cost_x']) else float(x['Tool Cost_x']),float(x['Tool Cost_y']),float(x['Gross Annual Saving']),float(x['Net First-Year Saving']),float(x['Net Saving %'])))
    conn.execute('INSERT INTO audit(at,event,offer_id,detail) VALUES(?,?,?,?)',(stamp,'UPLOAD',offer_id,filename))
  except Exception:
   path.unlink(missing_ok=True);raise
  # New offers remain pending; current approved prices and historical purchases are unchanged.
  return offer_id,True
 finally:conn.close()

def offers():
 conn=db()
 try:return pd.read_sql_query('SELECT * FROM offers ORDER BY created_at DESC',conn)
 finally:conn.close()

def lines():
 conn=db()
 try:return pd.read_sql_query('SELECT l.*,o.supplier,o.created_at FROM offer_lines l JOIN offers o ON o.id=l.offer_id ORDER BY o.created_at DESC',conn)
 finally:conn.close()

def archive_bytes(offer_id):
 conn=db()
 try:
  row=conn.execute('SELECT archived_path FROM offers WHERE id=?',(offer_id,)).fetchone()
  if not row:raise ValueError('Teklif bulunamadı')
  return Path(row[0]).read_bytes()
 finally:conn.close()

def approve_line(line_id:int):
 """Approve one line and synchronize current price in BOTH price and sample files; volumes stay historical."""
 conn=db()
 try:
  row=conn.execute('''SELECT l.id,l.material,l.offered_price,l.new_tool_cost,l.status,o.supplier,o.id FROM offer_lines l JOIN offers o ON l.offer_id=o.id WHERE l.id=?''',(line_id,)).fetchone()
  if not row:raise ValueError('Teklif satırı bulunamadı')
  _,material,new_price,new_tool,status,supplier,offer_id=row
  if status!='PENDING':raise ValueError('Teklif satırı daha önce işlenmiş')
  # reject stale approval if another offer changed the price after upload
  base=master();rec=base[(base['Material Code']==material)&(base['Supplier Code']==supplier)].iloc[0]
  old_at_upload=conn.execute('SELECT old_price FROM offer_lines WHERE id=?',(line_id,)).fetchone()[0]
  if abs(float(rec['Current Unit Price'])-old_at_upload)>0.0001:raise ValueError('Mevcut fiyat değişmiş; teklifi yeniden değerlendirin')
  files=[ROOT/'sources'/'price_database.xlsx',ROOT/'sources'/'numune_2026.xlsx']
  backups=[p.read_bytes() for p in files]
  try:
   for idx,p in enumerate(files):
    w=load_workbook(p);ws=w.active;headers=[c.value for c in ws[1]]
    for rr in range(2,ws.max_row+1):
     if ws.cell(rr,headers.index('Material Code')+1).value==material and ws.cell(rr,headers.index('Supplier Code')+1).value==supplier:
      ws.cell(rr,headers.index('Current Unit Price' if idx==0 else 'Current Price')+1).value=new_price
      if new_tool is not None:ws.cell(rr,headers.index('Tool Cost')+1).value=new_tool
      break
    else:raise ValueError('Kaynak Excel satırı bulunamadı')
    temp=p.with_suffix('.tmp.xlsx');w.save(temp);os.replace(temp,p)
   with conn:
    conn.execute("UPDATE offer_lines SET status='APPROVED' WHERE id=?",(line_id,))
    conn.execute("UPDATE offers SET status=CASE WHEN EXISTS(SELECT 1 FROM offer_lines WHERE offer_id=? AND status='PENDING') THEN 'PARTIAL' WHEN EXISTS(SELECT 1 FROM offer_lines WHERE offer_id=? AND status='REJECTED') THEN 'REVIEWED' ELSE 'APPROVED' END WHERE id=?",(offer_id,offer_id,offer_id))
    conn.execute('INSERT INTO audit(at,event,offer_id,detail) VALUES(?,?,?,?)',(datetime.now(timezone.utc).isoformat(),'APPROVE',offer_id,f'{material}/{supplier}'))
  except Exception:
   for p,b in zip(files,backups):p.write_bytes(b)
   raise
 finally:conn.close()

def reject_line(line_id):
 conn=db()
 try:
  with conn:
   row=conn.execute('SELECT offer_id,status FROM offer_lines WHERE id=?',(line_id,)).fetchone()
   if not row or row[1]!='PENDING':raise ValueError('Bekleyen teklif bulunamadı')
   conn.execute("UPDATE offer_lines SET status='REJECTED' WHERE id=?",(line_id,))
   conn.execute("UPDATE offers SET status=CASE WHEN EXISTS(SELECT 1 FROM offer_lines WHERE offer_id=? AND status='PENDING') THEN 'PARTIAL' ELSE 'REVIEWED' END WHERE id=?",(row[0],row[0]))
 finally:conn.close()
