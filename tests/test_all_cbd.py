import sys,tempfile
from pathlib import Path
sys.path.insert(0,str(Path(__file__).resolve().parents[1]))
import engine

def test_all_10_files():
 with tempfile.TemporaryDirectory() as tmp:
  engine.ROOT=Path(tmp);engine.initialize()
  fixtures=Path(__file__).resolve().parents[1]/'demo_cbd'
  files=sorted(fixtures.glob('*.xlsx'))
  assert len(files)==10
  for f in files:
   data=f.read_bytes();out=engine.compare(data)
   assert len(out)>0
   oid,created=engine.upload(data,f.name)
   assert created
  assert len(engine.offers())==10
  assert engine.lines().supplier.nunique()==5
