import io, math, json, zipfile
import numpy as np
import pandas as pd
import streamlit as st
import plotly.graph_objects as go
from scipy.spatial import cKDTree
st.set_page_config(page_title='Rumaila WI Intelligence',layout='wide',page_icon='💧')
st.title('💧 Rumaila | Water Injection Capacity & Activity Map')
st.caption('Upload your own Excel file. No data is preloaded or stored.')
with st.sidebar:
 st.header('Input files')
 upload=st.file_uploader('Browse integrated Excel workbook',type=['xlsx'],help='Select Rumaila_2027_Integrated_WI_and_Coordinates.xlsx')
 boundary=st.file_uploader('Optional GeoJSON boundary',type=['geojson','json'])
 st.divider()
 reservoir=st.selectbox('Reservoir',['All','Main Pay','Mishrif','Upper Shale'])
 cps=st.selectbox('CPS',['All']+[f'CPS{i}' for i in range(1,8)])
 status=st.selectbox('Well status',['Online','All','Offline'])
 radius=st.slider('Activity proximity radius (m)',250,5000,1500,250)
 show_activity=st.checkbox('Show activities',True)
 show_contours=st.checkbox('IDW contours',True)
 show_labels=st.checkbox('Well labels',False)
 types=st.multiselect('Activity types',['RWO','Rigless','Drilling','NWD'],default=['RWO','Rigless','Drilling','NWD'])
if upload is None:
 st.info('👈 Click **Browse files** in the sidebar and select your integrated Excel workbook to begin.')
 st.stop()
@st.cache_data(show_spinner=False)
def load(data):
 x=pd.ExcelFile(io.BytesIO(data))
 names=x.sheet_names
 if 'WI Capacity + Coordinates' not in names:raise ValueError('Sheet "WI Capacity + Coordinates" is missing.')
 wi=pd.read_excel(x,sheet_name='WI Capacity + Coordinates',header=0)
 acts=pd.read_excel(x,sheet_name='Activity Register',header=4) if 'Activity Register' in names else pd.DataFrame()
 coords=pd.read_excel(x,sheet_name='WellCorrds') if 'WellCorrds' in names else pd.DataFrame()
 nwd=[]
 for sheet,res in [('Mishrif NWD','Mishrif'),('US NWD','Upper Shale')]:
  if sheet not in names:continue
  t=pd.read_excel(x,sheet_name=sheet,header=4)
  for _,r in t.iterrows():
   if pd.notna(r.get('Target Name')):nwd.append({'Well':r.get('Target Name'),'Surface X':r.get('Surface X'),'Surface Y':r.get('Surface Y'),'Activity':'NWD','Reservoir':res})
 return wi,acts,coords,pd.DataFrame(nwd)
try:wi,activities,coords,nwd=load(upload.getvalue())
except Exception as e:st.error(f'Input error: {e}');st.stop()
required=['Well Name','Reservoir','CPS','Well Status','Monthly Reservoir Target','Well Constrained Rate','Well X','Well Y']
missing=[c for c in required if c not in wi.columns]
if missing:st.error('Missing columns: '+', '.join(missing));st.stop()
for c in ['Monthly Reservoir Target','Well Constrained Rate','Well X','Well Y']:wi[c]=pd.to_numeric(wi[c],errors='coerce')
wi=wi.dropna(subset=['Well X','Well Y','Monthly Reservoir Target','Well Constrained Rate']).copy()
wi['Difference']=wi['Well Constrained Rate']-wi['Monthly Reservoir Target'];wi['Excess']=wi.Difference.clip(lower=0);wi['Deficit']=(-wi.Difference).clip(lower=0)
lookup={}
if not coords.empty:
 for _,r in coords.iterrows():
  name=str(r.get('UNIQUE_ID',''));base,_,suffix=name.rpartition('_')
  if base:lookup.setdefault(base.lower(),set()).add(suffix)
a=[]
if not activities.empty:
 for _,r in activities.iterrows():
  name=str(r.get('Well',''));suffixes=lookup.get(name.lower(),set());poss={ {'MP':'Main Pay','Mish':'Mishrif','US':'Upper Shale'}.get(s) for s in suffixes };poss.discard(None)
  res=next(iter(poss)) if len(poss)==1 else 'Unassigned'
  if name.endswith('_MP'):res='Main Pay'
  a.append({'Well':name,'X':r.get('Surface X'),'Y':r.get('Surface Y'),'Activity':r.get('Activity'),'Reservoir':res})
if not nwd.empty:
 for _,r in nwd.iterrows():a.append({'Well':r['Well'],'X':r['Surface X'],'Y':r['Surface Y'],'Activity':'NWD','Reservoir':r['Reservoir']})
acts=pd.DataFrame(a,columns=['Well','X','Y','Activity','Reservoir'])
for c in ['X','Y']:acts[c]=pd.to_numeric(acts[c],errors='coerce')
acts=acts.dropna(subset=['X','Y'])
if reservoir!='All':wi=wi[wi.Reservoir==reservoir];acts=acts[acts.Reservoir==reservoir]
if cps!='All':wi=wi[wi.CPS==cps]
if status!='All':wi=wi[wi['Well Status']==status]
acts=acts[acts.Activity.astype(str).isin(types)]
wi=wi.copy();wi['Near Activity']=False;wi['Nearest Activity Distance']=np.nan
for res,sub in wi.groupby('Reservoir'):
 aa=acts[acts.Reservoir==res]
 if aa.empty:continue
 tree=cKDTree(aa[['X','Y']].to_numpy(float));d,_=tree.query(sub[['Well X','Well Y']].to_numpy(float));wi.loc[sub.index,'Near Activity']=d<=radius;wi.loc[sub.index,'Nearest Activity Distance']=d
k=st.columns(5)
for box,label,val in zip(k,['Injectors','Gross excess','Gross deficit','2027 activities','Deficit wells without activity'],[len(wi),wi.Excess.sum(),wi.Deficit.sum(),len(acts),len(wi[(wi.Deficit>0)&(~wi['Near Activity'])])]):box.metric(label,f'{val:,.0f}')
polygons=[]
if boundary:
 try:
  obj=json.loads(boundary.getvalue());features=obj.get('features',[obj]);
  for f in features:
   g=f.get('geometry',f)
   if g.get('type')=='Polygon':polygons.append(g['coordinates'])
   elif g.get('type')=='MultiPolygon':polygons.extend(g['coordinates'])
 except Exception as e:st.warning(f'Boundary issue: {e}')
def chart(metric):
 fig=go.Figure();sub=wi[wi[metric]>0];color='#4de2b5' if metric=='Excess' else '#ff6b78'
 if show_contours and len(sub)>2:
  xy=sub[['Well X','Well Y']].to_numpy(float);v=sub[metric].to_numpy(float);pad=2000
  xs=np.linspace(xy[:,0].min()-pad,xy[:,0].max()+pad,80);ys=np.linspace(xy[:,1].min()-pad,xy[:,1].max()+pad,80)
  xx,yy=np.meshgrid(xs,ys);tree=cKDTree(xy);d,idx=tree.query(np.column_stack([xx.ravel(),yy.ravel()]),k=min(8,len(sub)))
  if d.ndim==1:d=d[:,None];idx=idx[:,None]
  weight=1/np.maximum(d,20)**2;z=(weight*v[idx]).sum(axis=1)/weight.sum(axis=1);z[d[:,0]>4000]=np.nan
  fig.add_trace(go.Contour(x=xs,y=ys,z=z.reshape(xx.shape),colorscale='Tealgrn' if metric=='Excess' else 'YlOrRd',opacity=.5,contours=dict(showlabels=True),name='IDW'))
 for poly in polygons:
  for ring in poly:
   fig.add_trace(go.Scatter(x=[p[0] for p in ring],y=[p[1] for p in ring],mode='lines',line=dict(color='#8bcddc'),showlegend=False))
 fig.add_trace(go.Scatter(x=sub['Well X'],y=sub['Well Y'],mode='markers+text' if show_labels else 'markers',text=sub['Well Name'] if show_labels else None,textposition='top right',name='Injectors',marker=dict(size=np.clip(5+np.sqrt(sub[metric])/15,6,16),color=color),customdata=np.stack([sub['Well Name'],sub['Reservoir'],sub[metric]],axis=1),hovertemplate='%{customdata[0]}<br>%{customdata[1]}<br>'+metric+': %{customdata[2]}<extra></extra>'))
 if show_activity:
  for kind,symbol,col in [('RWO','triangle-up','#ffc76d'),('Rigless','square','#aa9afa'),('Drilling','diamond','#f4f6ff'),('NWD','star','#4ed9f0')]:
   t=acts[acts.Activity==kind]
   if len(t):fig.add_trace(go.Scatter(x=t.X,y=t.Y,mode='markers',name=kind,marker=dict(size=10,symbol=symbol,color=col,line=dict(width=1,color='white')),text=t.Well,hovertemplate='%{text}<extra>'+kind+'</extra>'))
 fig.update_layout(template='plotly_dark',title=f'{metric} Capacity + Planned Activities',height=620,paper_bgcolor='#0d2033',plot_bgcolor='#0d2033',xaxis_title='Local X',yaxis_title='Local Y',yaxis=dict(scaleanchor='x',scaleratio=1),margin=dict(l=20,r=20,t=50,b=30));return fig
left,right=st.columns(2)
with left:st.plotly_chart(chart('Excess'),use_container_width=True)
with right:st.plotly_chart(chart('Deficit'),use_container_width=True)
t1,t2=st.tabs(['Activity alignment','Data & export'])
with t1:
 st.subheader('Unaddressed deficit locations')
 st.dataframe(wi[(wi.Deficit>0)&(~wi['Near Activity'])].sort_values('Deficit',ascending=False)[['Well Name','Reservoir','CPS','Deficit','Nearest Activity Distance']],hide_index=True,use_container_width=True)
 st.subheader('Excess capacity near activities')
 st.dataframe(wi[(wi.Excess>0)&wi['Near Activity']].sort_values('Excess',ascending=False)[['Well Name','Reservoir','CPS','Excess','Nearest Activity Distance']],hide_index=True,use_container_width=True)
with t2:
 st.write('Unassigned activity reservoirs:',int((acts.Reservoir=='Unassigned').sum()))
 st.download_button('Export filtered wells CSV',wi.to_csv(index=False).encode(),file_name='WI_capacity.csv',mime='text/csv')
 st.download_button('Export activities CSV',acts.to_csv(index=False).encode(),file_name='WI_activities.csv',mime='text/csv')
st.caption('IDW is illustrative only. Spatial proximity does not establish technical activity effectiveness. Coordinates must share the same local projected system.')
