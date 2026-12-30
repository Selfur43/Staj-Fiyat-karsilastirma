import io
import pandas as pd
import plotly.express as px
import streamlit as st
import engine
st.set_page_config(page_title='Purchasing Intelligence | 2026',layout='wide',page_icon='📊')
st.markdown('''<style>.block-container{padding-top:1.6rem}.metric-card{background:#12233c;border-radius:12px;padding:12px;color:white}h1,h2,h3{color:#18345b}</style>''',unsafe_allow_html=True)
st.title('Purchasing Intelligence · 2026')
st.caption('3 temel Excel · 5 tedarikçi · CBD karşılaştırma ve kalıcı teklif arşivi · USD')
try:
 engine.initialize();p=engine.master();of=engine.offers();ln=engine.lines()
except Exception as e:
 st.error(f'Veri kaynakları açılamadı: {e}');st.stop()
page=st.sidebar.radio('Modüller',['📊 Dashboard','📥 CBD Yükle ve Karşılaştır','📋 Teklif Kararları','📁 3 Temel Excel','🗂️ Tedarikçi CBD Arşivi'])
if page.startswith('📊'):
 a,b,c,d=st.columns(4)
 a.metric('Benzersiz malzeme',p['Material Code'].nunique());b.metric('Tedarikçi',p['Supplier Code'].nunique())
 c.metric('2026 satın alma (adet)',f"{int(p['2026 Annual Volume'].sum()):,}")
 d.metric('Kayıtlı CBD',len(of))
 if not ln.empty:
  pending=ln[ln.status=='PENDING'];st.subheader('Tekliflerin yıllık finansal etkisi')
  c1,c2,c3=st.columns(3)
  c1.metric('Brüt potansiyel saving (USD)',f"{pending['gross_saving'].sum():,.0f}")
  c2.metric('İlk yıl net saving (USD)',f"{pending['net_saving'].sum():,.0f}")
  c3.metric('Potansiyel zarar satırı',int((pending.net_saving<0).sum()))
  if not pending.empty:
   g=pending.groupby('supplier',as_index=False)['net_saving'].sum()
   st.plotly_chart(px.bar(g,x='supplier',y='net_saving',color='net_saving',color_continuous_scale='RdYlGn',title='Tedarikçiye göre net saving / zarar (USD)'),use_container_width=True)
   st.dataframe(pending[['supplier','material','old_price','offered_price','annual_volume','new_tool_cost','gross_saving','net_saving','pct_saving']],use_container_width=True,hide_index=True)
 st.subheader('Mevcut satın alma dağılımı')
 g=p.groupby('Supplier Code',as_index=False)['2026 Annual Volume'].sum()
 st.plotly_chart(px.pie(g,names='Supplier Code',values='2026 Annual Volume',hole=.55,title='2026 alım hacmi · tedarikçi payı'),use_container_width=True)
elif page.startswith('📥'):
 st.subheader('Yeni CBD yükle')
 st.info('Tek CBD = tek tedarikçi. Sütunlar: Supplier Code, Material Code, Offered Unit Price, 2026 Annual Volume, Tool Cost (boş olabilir).')
 file=st.file_uploader('CBD Excel (.xlsx)',type=['xlsx'])
 if file:
  content=file.getvalue()
  try:
   result=engine.compare(content)
   view=result[['Supplier Code','Material Code','Material Type','Current Unit Price','Offered Unit Price','2026 Annual Volume_x','Tool Cost_x','Gross Annual Saving','Net First-Year Saving','Net Saving %']].rename(columns={'2026 Annual Volume_x':'2026 Annual Volume','Tool Cost_x':'New Tool Cost'})
   st.dataframe(view,use_container_width=True,hide_index=True)
   a,b,c=st.columns(3);a.metric('Brüt saving',f"${view['Gross Annual Saving'].sum():,.2f}");b.metric('İlk yıl net saving',f"${view['Net First-Year Saving'].sum():,.2f}");c.metric('Net saving oranı',f"{100*view['Net First-Year Saving'].sum()/(view['Current Unit Price']*view['2026 Annual Volume']).sum():.2f}%")
   oid,created=engine.upload(content,file.name)
   st.success('CBD otomatik arşivlendi: '+oid if created else 'Bu CBD daha önce arşivlenmiş: '+oid)
  except Exception as e:st.error(str(e))
elif page.startswith('📋'):
 st.subheader('Onay bekleyen teklif satırları')
 if ln.empty:st.info('Henüz CBD yüklenmedi.')
 else:
  st.dataframe(ln[['id','supplier','material','old_price','offered_price','annual_volume','new_tool_cost','net_saving','pct_saving','status']],use_container_width=True,hide_index=True)
  pending=ln[ln.status=='PENDING']
  if not pending.empty:
   ids=pending.id.astype(int).tolist()
   chosen=st.selectbox('Karar verilecek teklif satırı ID',ids)
   row=pending[pending.id==chosen].iloc[0]
   st.write(f"**{row.supplier} / {row.material}** · {row.old_price:.2f} → {row.offered_price:.2f} USD · Net: {row.net_saving:,.2f} USD")
   a,b=st.columns(2)
   if a.button('Fiyatı onayla ve temel Excel dosyalarını güncelle',type='primary'):
    try:engine.approve_line(int(chosen));st.success('Onaylandı. Price Database ve Numune 2026 güncellendi.');st.rerun()
    except Exception as e:st.error(str(e))
   if b.button('Teklifi reddet'):
    try:engine.reject_line(int(chosen));st.rerun()
    except Exception as e:st.error(str(e))
  st.caption('Onay yalnızca ilgili tedarikçi + malzeme fiyatını değiştirir. Gerçekleşmiş 2026 aylık satın alma kayıtları değiştirilmez.')
elif page.startswith('📁'):
 st.subheader('Kalıcı 3 Excel kaynağı')
 for name,frame in engine.sources().items():
  with st.expander(name,expanded=name=='price_database.xlsx'):
   st.dataframe(frame,use_container_width=True,hide_index=True)
   st.download_button('Güncel dosyayı indir: '+name,(engine.ROOT/'sources'/name).read_bytes(),file_name=name,mime='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',key=name)
else:
 st.subheader('Tedarikçi bazlı CBD arşivi')
 if of.empty:st.info('Henüz arşivlenmiş teklif yok.')
 else:
  supplier=st.selectbox('Tedarikçi',['Tümü']+sorted(of.supplier.unique().tolist()))
  show=of if supplier=='Tümü' else of[of.supplier==supplier]
  st.dataframe(show[['id','supplier','original_name','created_at','status']],use_container_width=True,hide_index=True)
  choice=st.selectbox('İndirilecek CBD',show.id.tolist(),format_func=lambda oid:show.loc[show.id==oid,'original_name'].iloc[0]+' · '+oid[:8])
  st.download_button('Orijinal CBD dosyasını indir',engine.archive_bytes(choice),file_name=show.loc[show.id==choice,'original_name'].iloc[0],mime='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')
