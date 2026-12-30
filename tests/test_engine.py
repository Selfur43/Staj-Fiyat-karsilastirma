import os,sys,tempfile
from pathlib import Path
sys.path.insert(0,str(Path(__file__).resolve().parents[1]))
import engine

def test_upload_and_approve():
 with tempfile.TemporaryDirectory() as tmp:
  engine.ROOT=Path(tmp)
  engine.initialize()
  assert engine.master()['Material Code'].nunique()==55
  demo=Path(__file__).resolve().parents[3]/'Sade_CBD_SUP-01_Teklif_01.xlsx'
  # sample fixture is bundled independently in tests
  demo=Path(__file__).resolve().parent/'sample_cbd.xlsx'
  data=demo.read_bytes()
  result=engine.compare(data)
  assert len(result)>0
  oid,new=engine.upload(data,'demo.xlsx');assert new
  oid2,new2=engine.upload(data,'demo.xlsx');assert oid2==oid and not new2
  line=engine.lines().iloc[0]
  engine.approve_line(int(line.id))
  assert engine.lines().iloc[0].status=='APPROVED'
  assert len(engine.offers())==1
