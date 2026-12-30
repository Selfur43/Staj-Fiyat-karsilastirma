from openpyxl import Workbook
from openpyxl.styles import Font,PatternFill
from pathlib import Path
import random
r=random.Random(2026);root=Path(__file__).parent/'data/sources';root.mkdir(parents=True,exist_ok=True)
ph=['Material Code','Material Name','Material Type','Supplier Code','Current Unit Price','Currency','Price Unit','Tool Cost','Tool Currency','Price Effective Date','2026 Annual Volume','Status']
nh=['Material Code','Material Name','Material Type','Supplier Code','Current Price','Currency','Tool Cost','Tool Cost Currency','2026 Annual Purchase Qty','Sample Status','Drawing No','Tool Required','Remarks','Offer Record No','Offer Received At','Offer File','Offer Status']
vh=['Year','Month','Material Code','Material Name','Material Type','Supplier Code','Purchase Qty','Unit','Current Unit Price','Currency','Monthly Spend','2026 Annual Supplier-Material Qty']
price=[];sample=[];vol=[]
spec=[('P','Metal piston',9,15,20),('PL','Piston plate',8,7,15),('C','Bolt',10,1,2.8),('N','Nut',5,1,2.5),('W','Washer',4,1,1.9),('R','Metal retaining ring',5,2,6),('F','Flange',5,6,13),('S','Steel sleeve',4,4,9),('B','Metal bracket',3,5,12),('V','Metal valve fitting',2,4,10)]
items=[(f'{p}{i:03d}',kind,lo,hi) for p,kind,n,lo,hi in spec for i in range(1,n+1)]
for idx,(code,kind,lo,hi) in enumerate(items):
 if idx<23:sup=['SUP-01','SUP-02' if idx%2 else 'SUP-03']
 elif idx<49:sup=['SUP-02'] if idx%2 else ['SUP-03']
 else:sup=['SUP-04' if idx%2 else 'SUP-05']
 annual=r.randrange(20000,70001,1000) if idx<49 else r.randrange(1500,5001,500)
 for j,s in enumerate(sup):
  q=int(annual*(.75 if j==0 else .25)) if len(sup)>1 else annual
  base=r.uniform(lo,hi);cost=round(min(20,max(1,base+r.uniform(-.4,.4))),2)
  tool=round(r.uniform(2500,8500),2) if kind in ['Metal piston','Piston plate','Flange','Steel sleeve'] and r.random()<.5 else 0
  price.append([code,code,kind,s,cost,'USD','PCS',tool,'USD','2026-01-01',q,'ACTIVE'])
  sample.append([code,code,kind,s,cost,'USD',tool,'USD',q,'APPROVED',f'DRW-{code}','YES' if tool else 'NO','SYNTHETIC BASE',None,None,None,None])
  monthly=[round(q*x/12) for x in [1,1,1,1,1,1,1,1,1,1,1,1]];monthly[-1]+=q-sum(monthly)
  for m,qty in enumerate(monthly,1):vol.append([2026,m,code,code,kind,s,qty,'PCS',cost,'USD',round(qty*cost,2),q])
assert len(items)==55
for name,head,rows in [('price_database.xlsx',ph,price),('numune_2026.xlsx',nh,sample),('tedarikci_bazinda.xlsx',vh,vol)]:
 w=Workbook();ws=w.active;ws.title=name[:-5].upper();ws.append(head)
 for row in rows:ws.append(row)
 ws.freeze_panes='A2';ws.auto_filter.ref=ws.dimensions
 for c in ws[1]:c.fill=PatternFill('solid',fgColor='17365D');c.font=Font(color='FFFFFF',bold=True)
 for j in range(1,len(head)+1):ws.column_dimensions[__import__('openpyxl').utils.get_column_letter(j)].width=23
 w.save(root/name)
print(len(price),len(sample),len(vol))
