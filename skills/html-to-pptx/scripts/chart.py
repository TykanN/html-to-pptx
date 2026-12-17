"""Author native series, exact chart caches and one local workbook per chart."""
from office import *
from xlsxwriter import Workbook
from xlsxwriter.utility import xl_col_to_name
from io import BytesIO
def fn(n):return xl_col_to_name(n)
def fmt_number(v):
 return str(int(v)) if int(v)==v else format(v,'.16G')
def blank_sp(node):
 sp=sub(node,'c:spPr');fill(sp,None);stroke(sp,None);sub(sp,'a:effectLst')
 return sp
def sfref(root,ref,data,sz='str',formatcode='General'):
 ar=sub(root,'c:'+sz+'Ref');sub(ar,'c:f').text=ref
 cc=sub(ar,'c:'+sz+'Cache')
 if sz=='num':sub(cc,'c:formatCode').text=formatcode
 val(cc,'ptCount',len(data))
 for k,v in enumerate(data):
  if v is None:continue
  sub(sub(cc,'c:pt',idx=k),'c:v').text=fmt_number(v) if sz=='num' else v
def words(node,lab):
 t=sub(node,'c:txPr');sub(t,'a:bodyPr',wrap='none',lIns=0,tIns=0,rIns=0,bIns=0,anchor='ctr')
 sub(t,'a:lstStyle');pa=sub(t,'a:p');ppr=sub(pa,'a:pPr',algn='ctr',rtl=False)
 if lab.get('pitch'):sub(sub(ppr,'a:lnSpc'),'a:spcPts',val=cp(lab['pitch']))
 sub(ppr,'a:buNone')
 style(sub(ppr,'a:defRPr'),dict(t='',sz=lab.get('sz',12),b=lab.get('b',False),c=lab.get('c','#1A1A1A'),ls=lab.get('ls',0)))
 sub(pa,'a:endParaRPr',lang='ko-KR',sz=fs(lab.get('sz',12)))
def flags(node,show=True,ser=False):
 for k,v in [('showLegendKey',False),('showVal',show),('showCatName',False),('showSerName',ser),('showPercent',False),('showBubbleSize',False)]:val(node,k,v)
def labstyle(el,la,kind='bar',sep=None):
 sub(el,'c:numFmt',formatCode=la.get('fmt','General'),sourceLinked=False)
 blank_sp(el)
 words(el,la)
 if kind not in ('bubble','doughnut'):val(el,'dLblPos',la.get('pos',('r' if kind=='scatter' else 'ctr')))
 flags(el,kind!='bubble',la.get('ser',False))
 if kind=='bubble':get(el,'c:showBubbleSize').set('val','1')
 if la.get('ser'):sub(el,'c:separator').text=sep or ' '
def setlabels(ser,s,typ,frame):
 labels=sub(ser,'c:dLbls');la=deepcopy(s.get('lab'))
 if not la:val(labels,'delete',True);return
 la.setdefault('fmt',s.get('fmt','General'))
 if typ=='bubble':la['pos']='ctr'
 for k,pt in sorted(la.get('pts',{}).items(),key=lambda kv:int(kv[0])):
  if int(k)>=len(s['vals']) or int(k)<0:raise ValueError('Invalid chart point index')
  d=sub(labels,'c:dLbl');val(d,'idx',int(k))
  if pt=='del':val(d,'delete',True);continue
  if pt.get('dx') or pt.get('dy'):
   m=sub(sub(d,'c:layout'),'c:manualLayout')
   val(m,'x',fmt_number(pt.get('dx',0)/frame[2]));val(m,'y',fmt_number(pt.get('dy',0)/frame[3]))
  labstyle(d,{**la,**pt},typ)
 labstyle(labels,la,typ)
 val(labels,'showLeaderLines',False)
def color_series(el,s,t):
 sp=sub(el,'c:spPr')
 if t in ('line','scatter'):
  fill(sp,None);stroke(sp,dict(c=s['color'],w=s.get('lw',1.5)))
 else:
  fill(sp,None if s.get('nofill') else s.get('color'));stroke(sp,dict(c='#FFFFFF',w=.85) if t=='colstack100' else None)
 sub(sp,'a:effectLst')
 if t in ('line','scatter'):
  mark=sub(el,'c:marker');val(mark,'symbol','circle');val(mark,'size',max(2,min(72,round(s.get('ms',7)))))
  ms=sub(mark,'c:spPr');fill(ms,'#FFFFFF');stroke(ms,dict(c=s.get('color'),w=s.get('markerWidth',1.5)));sub(ms,'a:effectLst')
 if t=='bubble':val(el,'invertIfNegative',False)
 for k,cl in enumerate(s.get('pcolors',[])):
  if not cl:continue
  pt=sub(el,'c:dPt');val(pt,'idx',k)
  sp=sub(pt,'c:spPr');fill(sp,cl);stroke(sp,None);sub(sp,'a:effectLst')
def axis(plotarea,k,idx,ox,pos,rev,lo,hi,fmt='0%',mode='between'):
 ax=sub(plotarea,'c:'+k);val(ax,'axId',idx);s=sub(ax,'c:scaling')
 val(s,'orientation','maxMin' if rev else 'minMax')
 if hi is not None:val(s,'max',fmt_number(hi))
 if lo is not None:val(s,'min',fmt_number(lo))
 val(ax,'delete',1);val(ax,'axPos',pos)
 sub(ax,'c:numFmt',formatCode=fmt,sourceLinked=False)
 val(ax,'majorTickMark','none');val(ax,'minorTickMark','none');val(ax,'tickLblPos','none');blank_sp(ax)
 val(ax,'crossAx',ox);val(ax,'crosses','autoZero')
 if k=='catAx':
  val(ax,'auto',True);val(ax,'lblAlgn','ctr');val(ax,'lblOffset',100);val(ax,'noMultiLvlLbl',False)
 else:val(ax,'crossBetween',mode)
 return ax
def plotlayout(plot,box,sz,typ):
 x,y,w,h=box;X,Y,W,H=sz
 m=sub(sub(plot,'c:layout'),'c:manualLayout')
 val(m,'layoutTarget','inner')
 for t in 'xy':val(m,t+'Mode','edge')
 # HTML's fractional-pixel grid is rounded twice by the browser and by PPTX.
 # Out-of-range manual fractions make PowerPoint reset the plot to auto layout.
 def fit(a,t):
  if t<=0 or a+t<=0 or a>=1:raise ValueError('Plot outside native chart frame')
  a=0.0 if abs(a)<1e-7 else max(0,round(a,9))
  return a,round(min(t,1-a),9)
 u,f=fit((X-x)/w,W/w);v,g=fit((Y-y)/h,H/h)
 for k,z in zip('xywh',[u,v,f,g]):val(m,k,fmt_number(z))
def sheet(s):
 bio=BytesIO();wb=Workbook(bio,{'in_memory':True,'strings_to_formulas':False,'strings_to_urls':False})
 ws=wb.add_worksheet('Data');ws.freeze_panes(1,1)
 title=wb.add_format({'bold':True,'font_color':'#FFFFFF','bg_color':'#1D507D'})
 ss=s['series'];tp=s['type'];xy=tp in ['scatter','bubble']
 if xy:
  data=[('Category',s['cats'],'@'),('X',ss[0]['xvals'],'General'),(ss[0]['name'],ss[0]['vals'],ss[0].get('fmt','General'))]
  if tp=='bubble':data.append(('Size',ss[0]['sizes'],'General'))
 else:data=[('Category',s['cats'],'@')]+[(z['name'],z['vals'],z.get('fmt','General')) for z in ss]
 for j,(label,values,fmt) in enumerate(data):
  ws.set_column(j,j,min(55,max(18,len(label)*1.5,2*max(len(str(v)) for v in values))))
  ws.write_string(0,j,str(label),title)
  cell=wb.add_format({'num_format':fmt})
  for i,v in enumerate(values,1):
   if isinstance(v,str):ws.write_string(i,j,v,cell)
   elif v is not None:ws.write_number(i,j,v,cell)
 wb.close();out=BytesIO()
 with zipfile.ZipFile(bio) as z,zipfile.ZipFile(out,'w',zipfile.ZIP_DEFLATED) as output:
  for f in z.namelist():
   b=z.read(f)
   if f.startswith('xl/theme/') and f.endswith('.xml'):b=xml(strip_effects(parse(b)))
   output.writestr(f,b)
 return out.getvalue()

def chart_xml(stage,q,num):
 s=q['spec'];t=s['type'];ss=s['series'];cats=s['cats'];xy=t in ('bubble','scatter');pie=t in ('pie','doughnut');n=len(cats);box=q['box']
 grpname={'line':'lineChart','bubble':'bubbleChart','scatter':'scatterChart','pie':'pieChart','doughnut':'doughnutChart'}.get(t,'barChart')
 grp0=get(parse(stage),'c:chart/c:plotArea/c:'+grpname)
 if grp0 is None or len(find(grp0,'c:ser'))!=len(ss):raise ValueError('Native chart family or number of series changed')
 old=[deepcopy(u) for u in find(grp0,'c:ser')]
 cs=ET.Element(tag('c:chartSpace'),nsmap={k:ns[k] for k in ('c','a','r')})
 val(cs,'date1904',False);val(cs,'lang','ko-KR');val(cs,'roundedCorners',False);val(cs,'style',2)
 ch=sub(cs,'c:chart');val(ch,'autoTitleDeleted',True);plot=sub(ch,'c:plotArea')
 plotlayout(plot,box,s['plot'],t)
 grp=sub(plot,'c:'+grpname);hor=t.startswith('bar')
 if grpname=='barChart':val(grp,'barDir','bar' if hor else 'col');val(grp,'grouping','percentStacked' if t.endswith('100') else ('stacked' if 'stack' in t else 'clustered'))
 if grpname=='lineChart':val(grp,'grouping','standard')
 if grpname=='scatterChart':val(grp,'scatterStyle','lineMarker')
 val(grp,'varyColors',pie)
 for j,z in enumerate(ss):
  ser=old[j];ser.clear();grp.append(ser)
  val(ser,'idx',j);val(ser,'order',j)
  sn=z['name'];letter=fn(2 if xy else j+1)
  tx=sub(ser,'c:tx');sfref(tx,f'Data!${letter}$1',[sn])
  color_series(ser,z,t)
  setlabels(ser,z,t,box)
  def arr(key,letterx,values,fmt='General',data='num'):
   sfref(sub(ser,'c:'+key),f'Data!${letterx}$2:${letterx}$'+str(n+1),values,data,fmt)
  if xy:
   arr('xVal','B',z['xvals']);arr('yVal','C',z['vals'],z.get('fmt','General'))
   if t=='bubble':
    arr('bubbleSize','D',z['sizes']);val(ser,'bubble3D',False)
   else:val(ser,'smooth',False)
  else:
   arr('cat','A',cats,'General','str');arr('val',letter,z['vals'],z.get('fmt','General'))
   if t=='line':val(ser,'smooth',False)
 if grpname=='barChart':
  val(grp,'gapWidth',max(0,min(500,int(round(s.get('gap',0))))));val(grp,'overlap',round(s.get('overlap',0)))
 if t=='line':val(grp,'marker',True);val(grp,'smooth',False)
 if t=='bubble':
  val(grp,'bubbleScale',max(0,min(300,round(s.get('scale',100)))))
  val(grp,'showNegBubbles',False);val(grp,'sizeRepresents','area')
 if pie:
  val(grp,'firstSliceAng',int(s.get('firstSliceAng',0))%360)
  if t=='doughnut':val(grp,'holeSize',max(10,min(90,round(s.get('holeSize',55)))))
 else:
  ax1=100000+num*10;ax2=ax1+1;val(grp,'axId',ax1);val(grp,'axId',ax2)
  if xy:
   axis(plot,'valAx',ax1,ax2,'b',False,s['xmin'],s['xmax'],'General','midCat')
   axis(plot,'valAx',ax2,ax1,'l',False,s['min'],s['max'],'General','midCat')
  else:
   axis(plot,'catAx',ax1,ax2,'l' if hor else 'b',s.get('rev',False),None,None,'General')
   axis(plot,'valAx',ax2,ax1,'t' if hor else 'l',False,s.get('min',0),s['max'],'General',s.get('crossBetween','between'))
 blank_sp(plot);val(ch,'plotVisOnly',True);val(ch,'dispBlanksAs','gap');val(ch,'showDLblsOverMax',True)
 blank_sp(cs);words(cs,dict(sz=12,c='#1A1A1A'))
 ex=sub(cs,'c:externalData',**{'r:id':'rId1'});val(ex,'autoUpdate',False)
 return xml(cs),sheet(s)
