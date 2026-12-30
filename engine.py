"""CBD offer history with immutable current-price baseline and append-only sample tracker."""
import hashlib,io,os,sqlite3,shutil
from pathlib import Path
from datetime import datetime,timezone
from openpyxl import load_workbook
import pandas as pd
BASE=Path(__file__).parent
DATA=Path(os.environ.get('PURCHASING_DATA_DIR',BASE/'data'))
FIELDS=['Supplier Code','Material Code','Offered Unit Price','2026 Annual Volume','Tool Cost']
NAMES=['price_database.xlsx','numune_2026.xlsx','tedarikci_bazinda.xlsx']
def init():
 (DATA/'sources').mkdir(parents=True,exist_ok=True);(DATA/'cbd_archive').mkdir(exist_ok=True)
 for n in NAMES:
  dst=DATA/'sources'/n;src=BASE/'data'/'sources'/n
  if not dst.exists():
   if src.resolve()!=dst.resolve() and src.exists():shutil.copy2(src,dst)
   elif not src.exists():raise FileNotFoundError(n)
 with db() as c:
  c.execute('CREATE TABLE IF NOT EXISTS offers(id INTEGER PRIMARY KEY AUTOINCREMENT, digest TEXT UNIQUE, number TEXT UNIQUE, supplier TEXT, filename TEXT, saved TEXT, status TEXT, created_at TEXT)')
  c.execute('CREATE TABLE IF NOT EXISTS lines(id INTEGER PRIMARY KEY AUTOINCREMENT, offer_id INTEGER, material TEXT, current REAL, offered REAL, volume INTEGER, tool REAL, gross REAL, net REAL, percent REAL, status TEXT)')
def db():
 DATA.mkdir(parents=True,exist_ok=True)
 c=sqlite3.connect(DATA/'offers.sqlite3',timeout=30);c.execute('PRAGMA foreign_keys=ON');return c
def sheets():
 init();return {n:pd.read_excel(DATA/'sources'/n,engine='openpyxl') for n in NAMES}
def current():
 d=sheets();p=d[NAMES[0]];n=d[NAMES[1]];v=d[NAMES[2]]
 n=n[n['Sample Status']=='APPROVED'];key=['Supplier Code','Material Code']
 if p.duplicated(key).any() or n.duplicated(key).any():raise ValueError('Onaylı ana kayıtlarda mükerrer anahtar')
 chk=p.merge(n,on=key,validate='one_to_one')
 if len(chk)!=len(p) or ((chk['Current Unit Price']-chk['Current Price']).abs()>0.0001).any():raise ValueError('Ana fiyatlar eşleşmiyor')
 return p
def parse(raw):
 if len(raw)>12000000:raise ValueError('Dosya çok büyük')
 try:
  book=pd.ExcelFile(io.BytesIO(raw),engine='openpyxl')
  candidates=[]
  for name in book.sheet_names:
   frame=pd.read_excel(book,sheet_name=name)
   frame.columns=[str(c).strip() for c in frame.columns]
   if list(frame.columns)==FIELDS:candidates.append((name,frame))
  if not candidates:raise ValueError('Gerekli 5 CBD sütununu içeren sayfa bulunamadı. Sayfalar: '+', '.join(book.sheet_names))
  preferred=[item for item in candidates if item[0].strip().upper().replace(' ','_')=='CBD_OFFERS']
  if len(candidates)>1 and len(preferred)!=1:raise ValueError('Birden fazla uygun CBD sayfası var; tek bir teklif sayfası bırakın.')
  d=(preferred[0] if preferred else candidates[0])[1]
 except ValueError:raise
 except Exception as exc:raise ValueError('CBD Excel dosyası okunamadı: '+str(exc)) from exc
 if list(d.columns)!=FIELDS:raise ValueError('CBD sadece beş alan içermeli: '+', '.join(FIELDS))
 if d.empty or d[['Supplier Code','Material Code','Offered Unit Price','2026 Annual Volume']].isna().any().any():raise ValueError('Zorunlu alan eksik')
 if d['Supplier Code'].nunique()!=1 or d.duplicated(['Supplier Code','Material Code']).any():raise ValueError('Tek tedarikçi ve benzersiz malzeme satırları gerekli')
 for col in FIELDS[2:]:d[col]=pd.to_numeric(d[col],errors='coerce')
 if d[['Offered Unit Price','2026 Annual Volume']].isna().any().any() or not d['Offered Unit Price'].between(1,20).all() or (d['2026 Annual Volume']<=0).any() or (d['2026 Annual Volume']%1!=0).any() or (d['Tool Cost'].dropna()<0).any():raise ValueError('Fiyat, hacim veya tool cost geçersiz')
 return d
def annual_volumes():
 """Actual 2026 supplier-material quantities derived exclusively from monthly purchases."""
 v=sheets()['tedarikci_bazinda.xlsx']
 v=v[pd.to_numeric(v['Year'],errors='coerce')==2026].copy()
 v['Purchase Qty']=pd.to_numeric(v['Purchase Qty'],errors='coerce')
 if v['Purchase Qty'].isna().any() or (v['Purchase Qty']<0).any():
  raise ValueError('Aylık alım kayıtlarında geçersiz miktar')
 if not v['Month'].between(1,12).all():raise ValueError('Geçersiz ay')
 return v.groupby(['Supplier Code','Material Code'],as_index=False)['Purchase Qty'].sum().rename(columns={'Purchase Qty':'Auto Annual Volume'})

def compare(raw):
 d=parse(raw);p=current();z=d.merge(p,on=['Supplier Code','Material Code'],how='left',indicator=True,suffixes=('_offer','_master'))
 if (z['_merge']!='both').any():raise ValueError('Bilinmeyen malzeme/tedarikçi')
 z=z.merge(annual_volumes(),on=['Supplier Code','Material Code'],how='left',validate='many_to_one')
 if z['Auto Annual Volume'].isna().any() or (z['Auto Annual Volume']<=0).any():raise ValueError('Kaynakta 2026 hacmi bulunamadı')
 z['CBD Volume Diff']=z['2026 Annual Volume_offer']-z['Auto Annual Volume']
 z['Gross Saving']=(z['Current Unit Price']-z['Offered Unit Price'])*z['Auto Annual Volume']
 z['Net Saving']=z['Gross Saving']-z['Tool Cost_offer'].fillna(0)
 z['Net %']=z['Net Saving']/(z['Current Unit Price']*z['Auto Annual Volume'])*100
 return z

def append_numune(z,number,filename,created):
 path=DATA/'sources'/'numune_2026.xlsx';w=load_workbook(path);ws=w.active;h=[c.value for c in ws[1]]
 for _,r in z.iterrows():
  rec={'Material Code':r['Material Code'],'Material Name':r['Material Name'],'Material Type':r['Material Type'],'Supplier Code':r['Supplier Code'],'Current Price':float(r['Offered Unit Price']),'Currency':'USD','Tool Cost':None if pd.isna(r['Tool Cost_offer']) else float(r['Tool Cost_offer']),'Tool Cost Currency':'USD','2026 Annual Purchase Qty':int(r['Auto Annual Volume']),'Sample Status':'NEW OFFER','Drawing No':f'DRW-{r["Material Code"]}','Tool Required':'YES' if pd.notna(r['Tool Cost_offer']) and r['Tool Cost_offer']>0 else 'NO','Remarks':'New CBD; not an approved purchase price','Offer Record No':number,'Offer Received At':created,'Offer File':filename,'Offer Status':'PENDING'}
  ws.append([rec.get(k) for k in h])
 ws.auto_filter.ref=ws.dimensions
 temp=path.with_suffix('.tmp.xlsx');w.save(temp);os.replace(temp,path)
def upload(raw,filename):
 z=compare(raw);digest=hashlib.sha256(raw).hexdigest();supplier=z.iloc[0]['Supplier Code'];created=datetime.now(timezone.utc).isoformat()
 with db() as c:
  found=c.execute('SELECT number FROM offers WHERE digest=?',(digest,)).fetchone()
  if found:return found[0],False
  cur=c.execute('INSERT INTO offers(digest,supplier,filename,saved,status,created_at) VALUES(?,?,?,?,?,?)',(digest,supplier,filename,'','PENDING',created));oid=cur.lastrowid
  number=f'CBD-{datetime.now(timezone.utc).year}-{oid:06d}'
  archive=DATA/'cbd_archive'/supplier;archive.mkdir(parents=True,exist_ok=True);path=archive/(number+'.xlsx');path.write_bytes(raw)
  try:
   append_numune(z,number,filename,created)
   c.execute('UPDATE offers SET number=?,saved=? WHERE id=?',(number,str(path),oid))
   for _,r in z.iterrows():c.execute('INSERT INTO lines(offer_id,material,current,offered,volume,tool,gross,net,percent,status) VALUES(?,?,?,?,?,?,?,?,?,?)',(oid,r['Material Code'],float(r['Current Unit Price']),float(r['Offered Unit Price']),int(r['Auto Annual Volume']),None if pd.isna(r['Tool Cost_offer']) else float(r['Tool Cost_offer']),float(r['Gross Saving']),float(r['Net Saving']),float(r['Net %']),'PENDING'))
  except Exception:path.unlink(missing_ok=True);raise
 return number,True
def offers():
 with db() as c:return pd.read_sql_query('SELECT * FROM offers ORDER BY id DESC',c)
def lines():
 with db() as c:return pd.read_sql_query('SELECT l.*,o.number,o.supplier FROM lines l JOIN offers o ON o.id=l.offer_id ORDER BY l.id DESC',c)
def approve(line_id):
 with db() as c:
  row=c.execute('SELECT l.offer_id,l.material,l.current,l.offered,l.tool,l.status,o.supplier,o.number FROM lines l JOIN offers o ON o.id=l.offer_id WHERE l.id=?',(line_id,)).fetchone()
  if not row or row[5]!='PENDING':raise ValueError('Bekleyen satır bulunamadı')
  oid,material,old,new,tool,_,supplier,number=row
  p=DATA/'sources'/'price_database.xlsx';n=DATA/'sources'/'numune_2026.xlsx';backup=[p.read_bytes(),n.read_bytes()]
  try:
   for path in [p,n]:
    w=load_workbook(path);ws=w.active;h=[x.value for x in ws[1]]
    for i in range(2,ws.max_row+1):
     if ws.cell(i,h.index('Material Code')+1).value==material and ws.cell(i,h.index('Supplier Code')+1).value==supplier and (path==p or ws.cell(i,h.index('Sample Status')+1).value=='APPROVED'):
      pricecol='Current Unit Price' if path==p else 'Current Price'
      if abs(ws.cell(i,h.index(pricecol)+1).value-old)>.001:raise ValueError('Mevcut fiyat değişmiş; eski teklif onaylanamaz')
      ws.cell(i,h.index(pricecol)+1).value=new
      if tool is not None:ws.cell(i,h.index('Tool Cost')+1).value=tool
      break
    tmp=path.with_suffix('.tmp.xlsx');w.save(tmp);os.replace(tmp,path)
   w=load_workbook(n);ws=w.active;h=[x.value for x in ws[1]]
   for i in range(2,ws.max_row+1):
    if ws.cell(i,h.index('Offer Record No')+1).value==number and ws.cell(i,h.index('Material Code')+1).value==material:ws.cell(i,h.index('Offer Status')+1).value='APPROVED'
   tmp=n.with_suffix('.tmp.xlsx');w.save(tmp);os.replace(tmp,n)
   c.execute("UPDATE lines SET status='APPROVED' WHERE id=?",(line_id,))
  except Exception:
   p.write_bytes(backup[0]);n.write_bytes(backup[1]);raise
