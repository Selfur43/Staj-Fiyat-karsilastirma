import streamlit as st
import pandas as pd
import plotly.express as px
import engine
st.set_page_config(page_title='Purchasing Intelligence 2026',layout='wide')
st.title('Purchasing Intelligence · CBD teklif takibi')
try:engine.init();master=engine.current();offers=engine.offers();lines=engine.lines()
except Exception as e:st.error(str(e));st.stop()
page=st.sidebar.radio('Bölüm',['Dashboard','Yeni CBD','Numune 2026','3 Excel','CBD Arşivi','Teklif Onayı'])
if page=='Dashboard':
 a,b,c=st.columns(3);a.metric('Malzeme',master['Material Code'].nunique());b.metric('Tedarikçi',master['Supplier Code'].nunique());c.metric('CBD',len(offers))
 if not lines.empty:
  st.metric('Bekleyen net saving / zarar USD',f"{lines.loc[lines.status=='PENDING','net'].sum():,.2f}")
  st.plotly_chart(px.bar(lines,x='supplier',y='net',color='status',title='Teklif bazında net saving'),use_container_width=True)
 st.subheader('Ürün bazlı otomatik 2026 hacmi')
 material=st.selectbox('Material Code seç',sorted(master['Material Code'].unique()))
 selected=master[master['Material Code']==material].merge(engine.annual_volumes(),on=['Supplier Code','Material Code'],how='left')
 st.dataframe(selected[['Material Code','Material Type','Supplier Code','Current Unit Price','Auto Annual Volume','Tool Cost']],use_container_width=True,hide_index=True)
 st.caption('Hacimler Tedarikçi Bazında dosyasının 2026 Ocak-Aralık Purchase Qty toplamıdır.')
 st.dataframe(master,use_container_width=True)
elif page=='Yeni CBD':
 file=st.file_uploader('5 sütunlu CBD_OFFERS Excel',type='xlsx')
 if file:
  try:
   data=file.getvalue();result=engine.compare(data)
   st.dataframe(result[['Supplier Code','Material Code','Current Unit Price','Offered Unit Price','Auto Annual Volume','CBD Volume Diff','Tool Cost_offer','Gross Saving','Net Saving','Net %']],use_container_width=True)
   number,created=engine.upload(data,file.name)
   st.success(('Yeni teklif kaydedildi: ' if created else 'Bu dosya zaten kayıtlı: ')+number)
  except Exception as e:st.error(str(e))
elif page=='Numune 2026':st.dataframe(engine.sheets()['numune_2026.xlsx'],use_container_width=True)
elif page=='3 Excel':
 for name,df in engine.sheets().items():
  with st.expander(name):
   st.dataframe(df,use_container_width=True)
   st.download_button('İndir '+name,(engine.DATA/'sources'/name).read_bytes(),file_name=name,key=name)
elif page=='CBD Arşivi':
 if offers.empty:st.info('Henüz teklif yok')
 else:
  supplier=st.selectbox('Tedarikçi',sorted(offers.supplier.unique()))
  records=offers[offers.supplier==supplier]
  st.dataframe(records[['number','filename','created_at','status']],use_container_width=True)
  chosen=st.selectbox('CBD içeriğini aç',records.number.tolist())
  rec=records[records.number==chosen].iloc[0]
  data=__import__('pathlib').Path(rec.saved).read_bytes()
  st.dataframe(pd.read_excel(__import__('io').BytesIO(data),sheet_name='CBD_OFFERS'),use_container_width=True)
  st.download_button('Orijinal CBD indir',data,file_name=rec.filename)
else:
 st.dataframe(lines,use_container_width=True)
 if not lines.empty:
  pending=lines[lines.status=='PENDING']
  if not pending.empty:
   ident=st.selectbox('Onaylanacak satır',pending.id.tolist())
   if st.button('Onayla ve mevcut fiyatı güncelle'):
    try:engine.approve(ident);st.success('Fiyat onaylandı');st.rerun()
    except Exception as e:st.error(str(e))
