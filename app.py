import io, math, zipfile
from pathlib import Path
import numpy as np
import pandas as pd
import plotly.graph_objects as go
import streamlit as st
from scipy.spatial import cKDTree
from scipy.interpolate import griddata

st.set_page_config(page_title='Rumaila | Water Injection Intelligence',layout='wide',page_icon='💧')
st.markdown('''<style>.stApp{background:#081525;color:#e8f3ff}div[data-testid="stMetric"]{background:#12283e;padding:12px;border:1px solid #294c65;border-radius:12px}h1,h2,h3{color:#bfeeea}.block-container{padding-top:1.4rem}</style>''',unsafe_allow_html=True)
ROOT=Path(__file__).parent
DEFAULT=ROOT/'Rumaila_2027_Integrated_WI_and_Coordinates.xlsx'
@st.cache_data(show_spinner=False)
def read_book(data):
 x=pd.ExcelFile(io.BytesIO(data)); return {name:pd.read_excel(x,sheet_name=name,header=0 if name in ['WellCorrds','All Locations','WI Capacity + Coordinates'] else 4) for name in x.sheet_names if name in ['WI Capacity + Coordinates','Activity Register','Mishrif NWD','US NWD','All Locations','WellCorrds']}
def normalize(book):
 wi=book['WI Capacity + Coordinates'].copy();wi.columns=wi.columns.str.strip()
 for c in ['Monthly Reservoir Target','Well Constrained Rate','Well X','Well Y']:
  wi[c]=pd.to_numeric(wi[c],errors='coerce')
 wi=wi.dropna(subset=['Well Name','Well X','Well Y'])
 wi['Difference']=wi['Well Constrained Rate']-wi['Monthly Reservoir Target']
 wi['Excess']=wi['Difference'].clip(lower=0);wi['Deficit']=(-wi['Difference']).clip(lower=0)
 coords=book.get('WellCorrds',pd.DataFrame()); lookup={}
 for _,r in coords.iterrows():
  name=str(r.get('UNIQUE_ID',''));base,_,suffix=name.rpartition('_')
  if base:lookup.setdefault(base.lower(),[]).append((suffix,r.get('X'),r.get('Y')))
 acts=[]
 if 'Activity Register' in book:
  a=book['Activity Register'];
  for _,r in a.iterrows():
   name=str(r.get('Well',''));x=pd.to_numeric(r.get('Surface X'),errors='coerce');y=pd.to_numeric(r.get('Surface Y'),errors='coerce')
   if pd.isna(x) or pd.isna(y) or name=='nan':continue
   typ=str(r.get('Activity','Unassigned'));opts=[]
   for suffix,cx,cy in lookup.get(name.lower(),[]):
    res={'MP':'Main Pay','Mish':'Mishrif','US':'Upper Shale'}.get(suffix)
    if res and pd.notna(cx) and pd.notna(cy):opts.append((math.hypot(x-cx,y-cy),res))
   opts.sort();res='Unassigned';confidence='Ambiguous / missing'
   if typ=='Drilling' and name.endswith('_MP'):res='Main Pay';confidence='Explicit'
   elif opts and len({o[1] for o in opts})==1:res=opts[0][1];confidence='Unique register reservoir'
   elif opts and opts[0][0]<100 and (len(opts)==1 or opts[1][0]>opts[0][0]+100):res=opts[0][1];confidence='Nearest coordinate'
   acts.append(dict(Name=name,Activity=typ,Reservoir=res,Confidence=confidence,X=x,Y=y,Date=pd.to_datetime(r.get('Date'),errors='coerce')))
 for sheet,res in [('Mishrif NWD','Mishrif'),('US NWD','Upper Shale')]:
  if sheet not in book:continue
  for _,r in book[sheet].iterrows():
   x=pd.to_numeric(r.get('Surface X'),errors='coerce');y=pd.to_numeric(r.get('Surface Y'),errors='coerce')
   if pd.notna(x) and pd.notna(y):acts.append(dict(Name=r.get('Target Name'),Activity='NWD '+str(r.get('Well Type','')),Reservoir=res,Confidence='Explicit',X=x,Y=y,Date=pd.to_datetime(r.get('Spud Date'),errors='coerce')))
 return wi,pd.DataFrame(acts)

st.title('💧 Rumaila | Water Injection Capacity Intelligence')
st.caption('2027 spatial activity alignment · Main Pay / Mishrif / Upper Shale · local projected XY (no assumed CRS)')
with st.sidebar:
 st.header('Data & GIS')
 uploaded=st.file_uploader('Integrated WI workbook',type='xlsx')
 shape_files=st.file_uploader('Optional boundaries (.zip shapefile, GeoJSON, GPKG)',type=['zip','geojson','json','gpkg'],accept_multiple_files=True)
 st.divider();reservoir=st.selectbox('Reservoir',['All','Main Pay','Mishrif','Upper Shale']);cps=st.selectbox('CPS',['All']+[f'CPS{i}' for i in range(1,8)])
 status=st.radio('Well status',['Online','All','Offline'],horizontal=True)
 types=st.multiselect('Activity types',['RWO','Rigless','Drilling','NWD'],default=['RWO','Rigless','Drilling','NWD'])
 radius=st.slider('Proximity radius (m)',250,5000,1500,250)
 show_wells=st.checkbox('Show injector markers',True);show_activities=st.checkbox('Show activities',True)
 show_contours=st.checkbox('Show IDW capacity contours',True);power=st.slider('IDW power',1.0,4.0,2.0,.5);influence=st.slider('IDW influence (m)',1000,10000,4000,500)
 show_labels=st.checkbox('Show well labels',False)
 st.caption('Coordinates are treated as local planar metres. Confirm units/CRS before distance-based decisions.')
try:
 data=uploaded.getvalue() if uploaded else DEFAULT.read_bytes();book=read_book(data);wi,acts=normalize(book)
except Exception as e:
 st.error(f'Unable to read workbook: {e}');st.stop()
# Boundaries: keep native XY; do not silently reproject
geoms=[]
if shape_files:
 try:
  import geopandas as gpd
  for f in shape_files:
   if f.name.lower().endswith(('.json','.geojson')):g=gpd.read_file(io.BytesIO(f.getvalue()))
   else:
    import tempfile
    with tempfile.TemporaryDirectory() as td:
     p=Path(td)/f.name;p.write_bytes(f.getvalue());g=gpd.read_file('zip://'+str(p) if f.name.endswith('.zip') else p)
   for geom in g.geometry:
    if geom is not None and geom.geom_type in ('Polygon','MultiPolygon'):geoms.extend(list(geom.geoms) if geom.geom_type=='MultiPolygon' else [geom])
 except Exception as e:st.warning(f'Boundary import failed: {e}')
if reservoir!='All':wi=wi[wi['Reservoir']==reservoir];acts=acts[acts['Reservoir']==reservoir]
if cps!='All':wi=wi[wi['CPS']==cps]
if status!='All':wi=wi[wi['Well Status']==status]
acts=acts[acts['Activity'].apply(lambda a:any(str(a).startswith(t) for t in types))]
wi=wi.copy();acts=acts.copy()
# Same-reservoir spatial proximity, not inferred technical benefit.
wi['Nearest Activity (m)']=np.nan;wi['Nearby Activities']=0;wi['Nearest Activity']=''
for res,group in wi.groupby('Reservoir'):
 a=acts[acts['Reservoir']==res]
 if a.empty:continue
 tree=cKDTree(a[['X','Y']].to_numpy(float));xy=group[['Well X','Well Y']].to_numpy(float)
 d,idx=tree.query(xy);wi.loc[group.index,'Nearest Activity (m)']=d
 wi.loc[group.index,'Nearby Activities']=[len(v) for v in tree.query_ball_point(xy,radius)]
 wi.loc[group.index,'Nearest Activity']=a.iloc[idx]['Name'].to_numpy()
wi['Alignment']=np.select([(wi['Deficit']>0)&(wi['Nearby Activities']>0),(wi['Deficit']>0)&(wi['Nearby Activities']==0),(wi['Excess']>0)&(wi['Nearby Activities']>0)],['Deficit + nearby activity','Unaddressed deficit','Excess + nearby activity'],default='Available capacity / neutral')

k=st.columns(6)
for box,label,value in zip(k,['Online/selected injectors','Gross excess','Gross deficit','Planned activities','Deficit wells without activity','Excess near activity'],[len(wi),wi['Excess'].sum(),wi['Deficit'].sum(),len(acts),len(wi[(wi['Deficit']>0)&(wi['Nearby Activities']==0)]),wi.loc[wi['Nearby Activities']>0,'Excess'].sum()]):box.metric(label,f'{value:,.0f}')

palette={'RWO':'#ffc06b','Rigless':'#ae95ff','Drilling':'#f2f5ff','NWD':'#52d7ed'}
def idw_grid(df,column):
 pts=df[df[column]>0];
 if len(pts)<2:return None
 xy=pts[['Well X','Well Y']].to_numpy(float);v=pts[column].to_numpy(float)
 span=max(np.ptp(xy[:,0]),np.ptp(xy[:,1]),1000);pad=span*.08
 xs=np.linspace(xy[:,0].min()-pad,xy[:,0].max()+pad,100);ys=np.linspace(xy[:,1].min()-pad,xy[:,1].max()+pad,100)
 gx,gy=np.meshgrid(xs,ys);grid=np.column_stack([gx.ravel(),gy.ravel()]);tree=cKDTree(xy);dist,ind=tree.query(grid,k=min(10,len(pts)))
 if dist.ndim==1:dist=dist[:,None];ind=ind[:,None]
 weights=1/np.maximum(dist,15)**power;z=(weights*v[ind]).sum(axis=1)/weights.sum(axis=1);z[dist[:,0]>influence]=np.nan
 return xs,ys,z.reshape(gx.shape)
def map_figure(kind):
 col='Excess' if kind=='Excess' else 'Deficit';color='#5be5ba' if kind=='Excess' else '#ff7885';fig=go.Figure()
 if show_contours:
  grid=idw_grid(wi,col)
  if grid:
   x,y,z=grid;fig.add_trace(go.Contour(x=x,y=y,z=z,colorscale='Tealgrn' if kind=='Excess' else 'YlOrRd',opacity=.53,contours=dict(showlabels=True),colorbar=dict(title=col,thickness=10),hovertemplate='Interpolated: %{z:,.0f}<extra></extra>'))
 for poly in geoms:
  x,y=poly.exterior.xy;fig.add_trace(go.Scatter(x=x,y=y,mode='lines',line=dict(color='#8bcddc',width=1.5),fill='toself',fillcolor='rgba(40,100,140,.06)',showlegend=False,hoverinfo='skip'))
 if show_wells:
  ww=wi[wi[col]>0]
  fig.add_trace(go.Scattergl(x=ww['Well X'],y=ww['Well Y'],mode='markers+text' if show_labels else 'markers',text=ww['Well Name'] if show_labels else None,textposition='top right',name=col,marker=dict(color=color,size=np.clip(5+np.sqrt(ww[col])/12,6,17),line=dict(color='#092339',width=1)),customdata=np.column_stack([ww['Well Name'],ww['Reservoir'],ww['CPS'],ww['Monthly Reservoir Target'],ww['Well Constrained Rate'],ww[col]]),hovertemplate='<b>%{customdata[0]}</b><br>%{customdata[1]} · %{customdata[2]}<br>Target: %{customdata[3]:,.0f}<br>Well constrained: %{customdata[4]:,.0f}<br>'+col+': %{customdata[5]:,.0f}<extra></extra>'))
 if show_activities:
  for t in types:
   aa=acts[acts['Activity'].str.startswith(t)]
   if aa.empty:continue
   fig.add_trace(go.Scattergl(x=aa.X,y=aa.Y,mode='markers',name=t,marker=dict(symbol={'RWO':'triangle-up','Rigless':'square','Drilling':'diamond','NWD':'star'}[t],size=10,color=palette[t],line=dict(color='#ffffff',width=1)),customdata=np.column_stack([aa.Name,aa.Reservoir,aa.Activity,aa.Confidence]),hovertemplate='<b>%{customdata[0]}</b><br>%{customdata[2]}<br>Reservoir: %{customdata[1]}<br>Source: %{customdata[3]}<extra></extra>'))
 fig.update_layout(template='plotly_dark',paper_bgcolor='#0b1c2d',plot_bgcolor='#0b1c2d',height=650,margin=dict(l=15,r=15,t=42,b=30),title=f'Injection Capacity {kind} · 2027 Activities',legend=dict(orientation='h',y=-.12),xaxis=dict(title='Local X',showgrid=True,gridcolor='#1a354c'),yaxis=dict(title='Local Y',scaleanchor='x',scaleratio=1,showgrid=True,gridcolor='#1a354c'))
 return fig

t1,t2,t3,t4=st.tabs(['🗺 Capacity maps','🎯 Activity alignment','📈 What-if scenarios','📋 Data quality & exports'])
with t1:
 c1,c2=st.columns(2);c1.plotly_chart(map_figure('Excess'),use_container_width=True);c2.plotly_chart(map_figure('Deficit'),use_container_width=True)
 st.info('Contour values are IDW estimates for visual screening only, not simulation outputs. Gross excess and gross deficit are not netted.')
with t2:
 st.subheader('Activity-to-capacity alignment')
 a=wi.groupby('Reservoir',dropna=False).agg(Injectors=('Well Name','count'),Excess=('Excess','sum'),Deficit=('Deficit','sum'),Nearby=('Nearby Activities',lambda x:(x>0).sum())).reset_index()
 st.dataframe(a,use_container_width=True,hide_index=True)
 c1,c2=st.columns(2)
 with c1:
  st.markdown('#### Unaddressed deficit candidates');st.dataframe(wi[(wi.Deficit>0)&(wi['Nearby Activities']==0)].sort_values('Deficit',ascending=False)[['Well Name','Reservoir','CPS','Deficit','Nearest Activity (m)']],hide_index=True,use_container_width=True)
 with c2:
  st.markdown('#### Activities near excess capacity');st.dataframe(wi[(wi.Excess>0)&(wi['Nearby Activities']>0)].sort_values('Excess',ascending=False)[['Well Name','Reservoir','CPS','Excess','Nearest Activity','Nearest Activity (m)']],hide_index=True,use_container_width=True)
 st.warning('Proximity is a screening indicator, not proof of capacity recovery, sweep improvement or activity suitability. Review activity objectives, injectivity and facility constraints.')
with t3:
 st.subheader('Well-level what-if')
 if wi.empty:st.info('No wells in filter')
 else:
  selected=st.selectbox('Injector',wi['Well Name'].tolist());p=wi[wi['Well Name']==selected].iloc[0]
  c1,c2,c3=st.columns(3)
  target=c1.number_input('Scenario monthly target',min_value=0.,value=float(p['Monthly Reservoir Target']),step=500.)
  cap=c2.number_input('Scenario well constrained rate',min_value=0.,value=float(p['Well Constrained Rate']),step=500.)
  impact=c3.number_input('Expected incremental capacity',min_value=0.,value=0.,step=500.)
  newcap=cap+impact;newdiff=newcap-target
  st.metric('Scenario excess',f'{max(0,newdiff):,.1f}',delta=f'{max(0,newdiff)-p.Excess:,.1f}');st.metric('Scenario deficit',f'{max(0,-newdiff):,.1f}',delta=f'{max(0,-newdiff)-p.Deficit:,.1f}')
  st.caption('Changes are hypothetical and do not overwrite the source workbook.')
with t4:
 st.subheader('Data quality')
 st.write('Duplicate injector names:',int(wi['Well Name'].duplicated().sum()))
 st.write('Activities with unassigned reservoir:',int((acts.Reservoir=='Unassigned').sum()))
 st.write('Missing target or well constrained rate:',int(wi[['Monthly Reservoir Target','Well Constrained Rate']].isna().any(axis=1).sum()))
 st.dataframe(acts[acts.Reservoir=='Unassigned'],use_container_width=True,hide_index=True)
 st.download_button('Download filtered WI analysis CSV',wi.to_csv(index=False).encode(),file_name='WI_capacity_alignment.csv',mime='text/csv')
 st.download_button('Download activity register CSV',acts.to_csv(index=False).encode(),file_name='activities_2027.csv',mime='text/csv')
 st.caption('No CRS transformation is performed. Shapefile coordinates must match the uploaded well coordinate system.')
