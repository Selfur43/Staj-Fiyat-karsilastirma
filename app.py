"""Interactive purchasing intelligence interface. All source data stays in engine.DATA."""
from pathlib import Path
import streamlit as st
import pandas as pd
import plotly.express as px
import plotly.graph_objects as go
import engine

st.set_page_config(page_title='Purchasing Intelligence | 2026',page_icon='📊',layout='wide',initial_sidebar_state='expanded')
st.markdown('''<style>
.stApp{background:#f3f6fb;color:#15233a}div[data-testid="stMetric"]{background:white;border:1px solid #e2e8f0;border-radius:14px;padding:17px;box-shadow:0 2px 10px #1834570d}
section[data-testid="stSidebar"]{background:#102a4b}section[data-testid="stSidebar"] *{color:#f1f5fa!important}
h1,h2,h3{color:#153a60!important}div[data-testid="stDataFrame"]{border-radius:12px;overflow:hidden}
.block-container{padding-top:1.4rem;max-width:1650px}.stButton button[kind="primary"]{background:#0b74ba;border-radius:9px}
</style>''',unsafe_allow_html=True)
COLORS=['#1678be','#16a085','#efaa3d','#745bd4','#de6771']

def chart(fig,key):
 fig.update_layout(template='plotly_white',font=dict(family='Arial',size=12,color='#24405e'),paper_bgcolor='rgba(0,0,0,0)',plot_bgcolor='rgba(0,0,0,0)',margin=dict(l=20,r=15,t=55,b=25),legend_title_text='')
 st.plotly_chart(fig,use_container_width=True,key=key)

def table(df,key,cols=None):
 view=df[cols].copy() if cols else df.copy()
 st.dataframe(view,use_container_width=True,hide_index=True,height=min(550,max(155,38*(len(view)+1))),key=key,
  column_config={c:st.column_config.NumberColumn(c,format='%.2f') for c in view.columns if c in ['Current Unit Price','Offered Unit Price','Gross Saving','Net Saving','Net %','net','Tool Cost','Tool Cost_offer','Current Spend']})

def csv_download(df,label,key):
 st.download_button(label,df.to_csv(index=False).encode('utf-8-sig'),file_name=f'{key}.csv',mime='text/csv',key='dl_'+key)

def filters(df,key,with_type=True):
 a,b,c=st.columns(3)
 suppliers=a.multiselect('Tedarikçi',sorted(df['Supplier Code'].dropna().unique()),key=key+'_sup')
 types=b.multiselect('Malzeme türü',sorted(df['Material Type'].dropna().unique()),key=key+'_type') if with_type else []
 materials=c.multiselect('Material Code',sorted(df['Material Code'].dropna().unique()),key=key+'_mat')
 x=df.copy()
 if suppliers:x=x[x['Supplier Code'].isin(suppliers)]
 if types:x=x[x['Material Type'].isin(types)]
 if materials:x=x[x['Material Code'].isin(materials)]
 return x

def base():
 p=engine.current().merge(engine.annual_volumes(),on=['Supplier Code','Material Code'],how='left')
 p['Auto Annual Volume']=p['Auto Annual Volume'].fillna(0)
 p['Current Spend']=p['Auto Annual Volume']*p['Current Unit Price']
 return p

def offer_lines(lines,master):
 if lines.empty:return pd.DataFrame()
 d=lines.merge(master[['Supplier Code','Material Code','Material Type','Auto Annual Volume']],left_on=['supplier','material'],right_on=['Supplier Code','Material Code'],how='left')
 d['Unit Delta']=d['current']-d['offered']
 d['Gross Saving']=d['gross'];d['Net Saving']=d['net'];d['Net %']=d['percent']
 d['Impact']=d['net'].map(lambda v:'Tasarruf' if v>0 else ('Zarar' if v<0 else 'Nötr'))
 return d

try:
 engine.init();master=base();offers=engine.offers();lines=engine.lines();history=offer_lines(lines,master)
except Exception as exc:st.error(f'Kaynak verileri açılamadı: {exc}');st.stop()

with st.sidebar:
 st.markdown('## ◈ PURCHASING INTELLIGENCE')
 st.caption('2026 • CBD & supplier analytics')
 page=st.radio('Çalışma alanı',['📊 Yönetim Paneli','⚖️ Fiyat Karşılaştırma','📥 Yeni CBD','📋 Numune 2026','🗂️ Kaynak Excel','📁 CBD Arşivi','✅ Teklif Onayı'])
 st.divider();st.caption('Veri kaynağı: 2026 aylık satın alma kayıtları')
st.title(page.split(' ',1)[1])
st.caption('Power BI tarzı etkileşimli satın alma analitiği • USD • Sentetik demo verileri')

if page.startswith('📊'):
 view=filters(master,'dash')
 spend=view['Current Spend'].sum();qty=view['Auto Annual Volume'].sum()
 relevant=history[history['Supplier Code'].isin(view['Supplier Code']) & history['Material Code'].isin(view['Material Code'])] if not history.empty else pd.DataFrame()
 pending=relevant[relevant.status=='PENDING'] if not relevant.empty else pd.DataFrame()
 # Offer values are scenario values: summing overlapping offers is not a realizable saving.
 k=st.columns(5)
 for slot,label,value in zip(k,['Mevcut yıllık harcama','2026 satın alma adedi','Malzeme','Tedarikçi','Bekleyen teklif satırı'],[f'${spend:,.0f}',f'{qty:,.0f}',view['Material Code'].nunique(),view['Supplier Code'].nunique(),len(pending)]):slot.metric(label,value)
 left,right=st.columns([1.25,1])
 with left:
  s=view.groupby('Supplier Code',as_index=False)['Current Spend'].sum()
  if not s.empty:chart(px.bar(s,x='Supplier Code',y='Current Spend',color='Supplier Code',color_discrete_sequence=COLORS,title='Tedarikçi bazında yıllık harcama',text_auto='.2s'),'spend_sup')
 with right:
  t=view.groupby('Material Type',as_index=False)['Current Spend'].sum()
  if not t.empty:chart(px.pie(t,names='Material Type',values='Current Spend',hole=.65,color_discrete_sequence=COLORS,title='Malzeme türüne göre harcama payı'),'spend_type')
 left,right=st.columns(2)
 with left:
  monthly=engine.sheets()['tedarikci_bazinda.xlsx'];monthly=monthly[(monthly.Year==2026)]
  keys=view[['Supplier Code','Material Code']].drop_duplicates()
  monthly=monthly.merge(keys,on=['Supplier Code','Material Code'])
  monthly=monthly.groupby('Month',as_index=False)['Monthly Spend'].sum()
  if not monthly.empty:chart(px.area(monthly,x='Month',y='Monthly Spend',markers=True,title='2026 aylık satın alma harcaması',color_discrete_sequence=COLORS),'monthly')
 with right:
  if not pending.empty:
   net=pending.groupby('supplier',as_index=False)['net'].sum()
   chart(px.bar(net,x='supplier',y='net',color='net',color_continuous_scale=['#d85b68','#f1f5f9','#149a7d'],title='Bekleyen tekliflerin toplam net etkisi (senaryo)'), 'pending')
  else:st.info('Henüz bekleyen CBD teklifi yok. Yeni CBD ekranından teklif yükleyebilirsin.')
 st.subheader('Mevcut fiyat ve yıllık hacim matrisi')
 table(view.sort_values('Current Spend',ascending=False),'matrix',['Material Code','Material Type','Supplier Code','Current Unit Price','Auto Annual Volume','Current Spend','Tool Cost'])
 csv_download(view,'Filtrelenmiş tabloyu CSV indir','dashboard_export')
 st.caption('Not: Bekleyen tekliflerin toplam etkisi, aynı malzemeye ait birden fazla teklif varsa birbirini dışlayan senaryoları birlikte içerebilir; gerçekleşebilir tasarruf değildir.')

elif page.startswith('⚖️'):
 st.subheader('Teklif bazında karşılaştırma ve karar matrisi')
 if history.empty:st.info('Karşılaştırma için önce CBD yükleyin.')
 else:
  x=history.copy()
  a,b,c,d=st.columns(4)
  su=a.multiselect('Tedarikçi',sorted(x.supplier.unique()),key='cmp_sup')
  ma=b.multiselect('Malzeme',sorted(x.material.unique()),key='cmp_mat')
  status=c.multiselect('Durum',sorted(x.status.unique()),key='cmp_stat')
  impact=d.multiselect('Etki',sorted(x.Impact.unique()),key='cmp_impact')
  if su:x=x[x.supplier.isin(su)]
  if ma:x=x[x.material.isin(ma)]
  if status:x=x[x.status.isin(status)]
  if impact:x=x[x.Impact.isin(impact)]
  a,b,c,d=st.columns(4)
  a.metric('Teklif satırı',len(x));b.metric('Tasarruf satırı',int((x.net>0).sum()));c.metric('Zarar satırı',int((x.net<0).sum()));d.metric('Net etki toplamı (senaryo)',f'${x.net.sum():,.0f}')
  left,right=st.columns(2)
  with left:
   if not x.empty:chart(px.bar(x,x='material',y='Net Saving',color='Impact',hover_data=['number','supplier','Auto Annual Volume'],color_discrete_map={'Tasarruf':'#159a7b','Zarar':'#d45d69','Nötr':'#8c9cae'},title='Malzeme bazında ilk yıl net etki'),'cmp_bar')
  with right:
   if not x.empty:
    fig=px.scatter(x,x='current',y='offered',size='Auto Annual Volume',color='Impact',hover_data=['supplier','material','number'],color_discrete_map={'Tasarruf':'#159a7b','Zarar':'#d45d69','Nötr':'#8c9cae'},title='Mevcut fiyat / teklif fiyatı')
    limit=max(x[['current','offered']].max())*1.05;fig.add_shape(type='line',x0=0,y0=0,x1=limit,y1=limit,line=dict(color='#8898aa',dash='dash'))
    chart(fig,'cmp_scatter')
  st.markdown('#### Detaylı karşılaştırma tablosu')
  cols=['number','supplier','material','Material Type','current','offered','Unit Delta','Auto Annual Volume','tool','Gross Saving','Net Saving','Net %','status','Impact']
  table(x.sort_values('Net Saving',ascending=False),'compare_grid',cols)
  csv_download(x[cols],'Karşılaştırma CSV indir','comparison_export')
  st.caption('Yıllık hacim doğrudan Tedarikçi Bazında 2026 aylık alımlarından gelir. Net tutar teklif edilen tool cost düşülerek hesaplanır. Aynı malzemeye ait alternatif teklifleri birlikte toplamayın.')

elif page.startswith('📥'):
 st.subheader('CBD yükle ve anında karşılaştır')
 uploaded=st.file_uploader('5 alanlı CBD Excel (sayfa adı otomatik algılanır)',type=['xlsx'])
 if uploaded:
  try:
   raw=uploaded.getvalue();z=engine.compare(raw)
   a,b,c,d=st.columns(4)
   a.metric('Malzeme satırı',len(z));b.metric('Brüt yıllık etki',f"${z['Gross Saving'].sum():,.2f}");c.metric('İlk yıl net etki',f"${z['Net Saving'].sum():,.2f}");d.metric('Hacim farkı olan satır',int((z['CBD Volume Diff']!=0).sum()))
   fig=go.Figure()
   fig.add_bar(name='Mevcut fiyat',x=z['Material Code'],y=z['Current Unit Price'],marker_color='#2d75b8')
   fig.add_bar(name='Yeni CBD',x=z['Material Code'],y=z['Offered Unit Price'],marker_color='#1b9e87')
   fig.update_layout(barmode='group',title='Malzeme bazında birim fiyat karşılaştırması',yaxis_title='USD / adet')
   chart(fig,'upload_prices')
   cols=['Supplier Code','Material Code','Current Unit Price','Offered Unit Price','Auto Annual Volume','CBD Volume Diff','Tool Cost_offer','Gross Saving','Net Saving','Net %']
   table(z,'preview',cols)
   st.warning('Kaydet butonu teklifin bütün satırlarını Numune 2026 sonuna ekler. Mevcut onaylı fiyatlar değişmez.')
   if st.button('Teklifi arşivle ve Numune 2026’ya ekle',type='primary'):
    number,created=engine.upload(raw,uploaded.name)
    st.success(('Kaydedildi: ' if created else 'Bu dosya daha önce kaydedilmiş: ')+number)
  except Exception as exc:st.error(str(exc))

elif page.startswith('📋'):
 d=engine.sheets()['numune_2026.xlsx']
 a,b=st.columns(2)
 suppliers=a.multiselect('Tedarikçi',sorted(d['Supplier Code'].dropna().unique()))
 statuses=b.multiselect('Numune durumu',sorted(d['Sample Status'].dropna().unique()))
 if suppliers:d=d[d['Supplier Code'].isin(suppliers)]
 if statuses:d=d[d['Sample Status'].isin(statuses)]
 st.metric('Görüntülenen kayıt',len(d));table(d,'sample');csv_download(d,'Numune görünümünü CSV indir','sample_export')

elif page.startswith('🗂️'):
 for name,df in engine.sheets().items():
  with st.expander(name,expanded=name=='price_database.xlsx'):
   st.metric('Kayıt',len(df));table(df,'src_'+name)
   st.download_button('Güncel Excel indir', (engine.DATA/'sources'/name).read_bytes(),file_name=name,key='source_'+name)

elif page.startswith('📁'):
 if offers.empty:st.info('Henüz arşivlenmiş teklif bulunmuyor.')
 else:
  a,b=st.columns(2)
  supplier=a.selectbox('Tedarikçi',sorted(offers.supplier.unique()))
  recs=offers[offers.supplier==supplier]
  chosen=b.selectbox('Teklif kayıt numarası',recs.number.tolist())
  table(recs[['number','filename','created_at','status']],'archive_records')
  rec=recs[recs.number==chosen].iloc[0];data=Path(rec.saved).read_bytes()
  st.subheader('Orijinal CBD içeriği');table(engine.parse(data),'archive_detail')
  st.download_button('Orijinal CBD Excel indir',data,file_name=rec.filename)

elif page.startswith('✅'):
 if lines.empty:st.info('Onay bekleyen teklif yok.')
 else:
  pending=lines[lines.status=='PENDING'];table(lines,'approval_all')
  if not pending.empty:
   ids=pending.id.tolist();ident=st.selectbox('Onaylanacak teklif satırı',ids)
   row=pending[pending.id==ident].iloc[0]
   st.info(f"{row['supplier']} / {row['material']} • Mevcut ${row['current']:.2f} → Yeni ${row['offered']:.2f} • İlk yıl net ${row['net']:,.2f}")
   st.warning('Onay işlemi mevcut fiyat kaydını değiştirir. Teklif geçmişi ve 2026 alım hacimleri korunur.')
   if st.button('Seçili satırı onayla',type='primary'):
    try:engine.approve(int(ident));st.success('Fiyat onaylandı');st.rerun()
    except Exception as exc:st.error(str(exc))
