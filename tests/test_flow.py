import sys,tempfile,io
from pathlib import Path
sys.path.insert(0,str(Path(__file__).resolve().parents[1]))
import engine
from openpyxl import Workbook

def test_history():
 with tempfile.TemporaryDirectory() as tmp:
  engine.DATA=Path(tmp);engine.init();p=engine.current();r=p.iloc[0]
  def make(price):
   w=Workbook();s=w.active;s.title='CBD_OFFERS';s.append(engine.FIELDS)
   s.append([r['Supplier Code'],r['Material Code'],price,int(r['2026 Annual Volume']),None])
   b=io.BytesIO();w.save(b);return b.getvalue()
  d=make(max(1,float(r['Current Unit Price'])-.25));num,created=engine.upload(d,'one.xlsx');assert created
  assert engine.upload(d,'one.xlsx')==(num,False)
  d2=make(max(1,float(r['Current Unit Price'])-.35));num2,created=engine.upload(d2,'two.xlsx');assert created and num2!=num
  sample=engine.sheets()['numune_2026.xlsx'];assert len(sample)==len(p)+2
  assert list(sample.tail(2)['Offer Record No'])==[num,num2]
  assert engine.current().iloc[0]['Current Unit Price']==r['Current Unit Price']
  assert len(engine.offers())==2
  assert (engine.DATA/'cbd_archive'/r['Supplier Code']/(num+'.xlsx')).exists()

def test_cbd_volume_mismatch_uses_monthly_source():
 with tempfile.TemporaryDirectory() as tmp:
  engine.DATA=Path(tmp);engine.init();r=engine.current().iloc[0]
  w=Workbook();s=w.active;s.title='CBD_OFFERS';s.append(engine.FIELDS)
  s.append([r['Supplier Code'],r['Material Code'],max(1,float(r['Current Unit Price'])-.2),1,None])
  b=io.BytesIO();w.save(b)
  z=engine.compare(b.getvalue()).iloc[0]
  assert z['Auto Annual Volume']==r['2026 Annual Volume']
  assert z['CBD Volume Diff']==1-r['2026 Annual Volume']
  assert abs(z['Gross Saving']-(r['Current Unit Price']-z['Offered Unit Price'])*r['2026 Annual Volume'])<.01


def test_detect_cbd_sheet_by_columns():
 from openpyxl import load_workbook
 from pathlib import Path
 r=engine.current().iloc[0]
 sample=Workbook();sample.active.title='CBD Offers';sample.active.append(engine.FIELDS)
 sample.active.append([r['Supplier Code'],r['Material Code'],float(r['Current Unit Price']),int(r['2026 Annual Volume']),None])
 b=io.BytesIO();sample.save(b)
 d=engine.parse(b.getvalue())
 assert list(d.columns)==engine.FIELDS and len(d)==1
 w=Workbook();w.active.title='Instructions';w.active['A1']='Read me'
 s=w.create_sheet('Supplier quote');s.append(engine.FIELDS);s.append(list(d.iloc[0]))
 b=io.BytesIO();w.save(b)
 assert len(engine.parse(b.getvalue()))==1
 w.create_sheet('Second quote').append(engine.FIELDS)
 b=io.BytesIO();w.save(b)
 try:engine.parse(b.getvalue())
 except ValueError as exc:assert 'Birden fazla' in str(exc)
 else:assert False, 'Ambiguous CBD sheets must be rejected'
