"""Native DrawingML finishing of measured shapes, tables and paragraphs."""
from pathlib import Path
import os,sys,re,zipfile,copy,json,io,uuid,math,hashlib,posixpath,unicodedata,functools
from collections import Counter,defaultdict
from lxml import etree as ET
from PIL import Image
from copy import deepcopy
ns=dict(p='http://schemas.openxmlformats.org/presentationml/2006/main',a='http://schemas.openxmlformats.org/drawingml/2006/main',c='http://schemas.openxmlformats.org/drawingml/2006/chart',r='http://schemas.openxmlformats.org/officeDocument/2006/relationships',rel='http://schemas.openxmlformats.org/package/2006/relationships',ct='http://schemas.openxmlformats.org/package/2006/content-types')
for k,v in ns.items():ET.register_namespace(k,v)
def tag(s):
 a,b=s.split(':');return '{%s}%s'%(ns[a],b)
def get(q,p):return q.find(p,ns)
def find(q,p):return q.findall(p,ns)
def xml(e):return ET.tostring(e,encoding='UTF-8',xml_declaration=True,standalone=True)
def parse(b):return ET.fromstring(b, ET.XMLParser(resolve_entities=False,no_network=True))
def setatt(el,**kw):
 for k,v in kw.items():
  if v is not None:el.set(tag(k) if ':' in k else k,str(int(v) if isinstance(v,bool) else v))
 return el
def new(s,**kw):return setatt(ET.Element(tag(s)),**kw)
def sub(el,s,**kw):return setatt(ET.SubElement(el,tag(s)),**kw)
def val(el,s,v):return sub(el,'c:'+s,val=v)
def local(q):return ET.QName(q.tag).localname
def emu(n):return str(round(n*9525))
def cp(n):return str(round(n*75))
def fs(n):return max(100,round(float(n or 12)*75))
def cx(s):
 s=(s or '#1A1A1A').strip('#').upper()
 if len(s)==3:s=''.join(c*2 for c in s)
 assert len(s)==6,s
 return s
def color(el,cl):return sub(el,'a:srgbClr',val=cx(cl))
def fill(el,cl):
 if cl is None or cl=='none':return sub(el,'a:noFill')
 return color(sub(el,'a:solidFill'),cl)
def stroke(el,l,kind='a:ln'):
 if not l or not l.get('w',1):
  x=sub(el,kind,w=0);sub(x,'a:noFill');return x
 x=sub(el,kind,w=emu(l['w']),cap='flat',cmpd='sng',algn='ctr')
 fill(x,l['c']);sub(x,'a:prstDash',val={'solid':'solid','dashed':'dash','dotted':'sysDot','dot':'sysDot','dash':'dash','dotdash':'dashDot'}.get(l.get('style'),'solid'))
 sub(x,'a:miter',lim=800000)
 return x
def xfrm(x,b):
 ox,oy,w,h=b
 x.clear()
 sub(x,'a:off',x=emu(ox),y=emu(oy));sub(x,'a:ext',cx=emu(w),cy=emu(h))
def geom(sp,q):
 x,y,w,h=q['box'];k=q['k'];g=q.get('geom')
 if k=='poly':
  u=sub(sp,'a:custGeom')
  for x0 in ('avLst','gdLst','ahLst','cxnLst'):sub(u,'a:'+x0)
  sub(u,'a:rect',l='l',t='t',r='r',b='b')
  path=sub(sub(u,'a:pathLst'),'a:path',w=emu(w),h=emu(h),fill='norm' if q.get('bg') or q.get('stops') else 'none',stroke=bool(q.get('line')),extrusionOk=False)
  cmd=q.get('cmds')
  if not cmd:cmd=[['M']+q['poly'][0]]+[['L']+a for a in q['poly'][1:]]+[['Z']]
  for op,*coords in cmd:
   part=sub(path,'a:'+{'M':'moveTo','L':'lnTo','Q':'quadBezTo','C':'cubicBezTo','Z':'close'}[op])
   for a,b in zip(coords[::2],coords[1::2]):sub(part,'a:pt',x=emu(a),y=emu(b))
  return
 typ='line' if k=='line' else (g or ('roundRect' if q.get('rad') else 'rect'))
 pr=sub(sp,'a:prstGeom',prst=typ);adj=sub(pr,'a:avLst')
 if typ=='roundRect':sub(adj,'a:gd',name='adj',fmla='val '+str(round(min(50000,100000*q.get('rad',1)/min(w,h)))))
 if typ=='line':
  x1,y1,x2,y2=q['pts']
  if (x2-x1)*(y2-y1)<0:get(sp,'a:xfrm').set('flipV','1')
def strip_effects(e):
 for a in list(e.xpath('//*[local-name()="outerShdw" or local-name()="innerShdw" or local-name()="prstShdw"]')):
  if a.getparent() is not None:a.getparent().remove(a)
 for a in e.iter(tag('a:effectRef')):a.set('idx','0')
 return e
LAT='Arial';EA='맑은 고딕'
def style(e,r,offset=0):
 size=r.get('sz',12);b=r.get('b',False);sp=r.get('sp',r.get('ls',0)+offset)
 setatt(e,lang='ko-KR',altLang='en-US',sz=fs(size),b=bool(b),i=bool(r.get('it')),u='sng' if r.get('u') else 'none',spc=cp(sp),kern=1200,baseline=30000 if r.get('sup') else 0,dirty=0)
 fill(e,r.get('c') or '#1A1A1A');sub(e,'a:latin',typeface=r.get('lat',LAT));sub(e,'a:ea',typeface=r.get('ea',EA));sub(e,'a:cs',typeface=LAT)
 return e
def cname(s):return s.strip().replace('\n',' ')[:190]

def populate(tx,q,w,h,table=False):
 ps=q.get('ps',[])
 if table and len(ps)>1 and not any(p.get('bullet') or p.get('after') or p.get('before') for p in ps) and len(set(p.get('lh') for p in ps))==1:
  # Single multi-line category per cell, preserving the intended hard breaks.
  ps=[{**u,'br':j>0} for j,u in enumerate(ps)]
 pad=q.get('pad',[0,0,0,0]);vert=q.get('va','ctr')
 tx.clear()
 attrs=dict(wrap='square' if q.get('wrap') else 'none',lIns=0,tIns=0,rIns=0,bIns=0,anchor=vert,anchorCtr=0,rtlCol=0,vert='horz',horzOverflow='overflow',vertOverflow='overflow',spcFirstLastPara=0)
 br=sub(tx,'a:bodyPr',**attrs);sub(br,'a:noAutofit')
 sub(tx,'a:lstStyle')
 if not ps or not any(a['runs'] for a in ps):
  p=sub(tx,'a:p');pr=sub(p,'a:pPr',algn='ctr');sub(pr,'a:buNone');sub(pr,'a:defRPr',sz=100);sub(p,'a:endParaRPr',sz=100,lang='ko-KR');return
 prev=None
 for ni,pp in enumerate(ps):
  rs=pp['runs']
  mx=max([r.get('sz',12) for r in rs] or [11])
  ai=pp.get('al',q.get('al','ctr'))
  if ai not in ['ctr','l','r','just']:ai='ctr'
  hang=pp.get('hang',0)
  indent=pp.get('margin',hang)
  if pp.get('br') and prev is not None:
   p=prev;sub(p,'a:br')
  else:
   p=sub(tx,'a:p');prev=p
   pr=sub(p,'a:pPr',algn=ai,marL=emu(indent),marR=0,indent=emu(-hang),lvl=0,rtl=False,eaLnBrk=bool(q.get('wrap')),latinLnBrk=False,fontAlgn='base',hangingPunct=False)
   lh=pp.get('lh')
   if lh:sub(sub(pr,'a:lnSpc'),'a:spcPts',val=cp(lh))
   else:sub(sub(pr,'a:lnSpc'),'a:spcPct',val=100000)
   sub(sub(pr,'a:spcBef'),'a:spcPts',val=cp(pp.get('before',0)))
   sub(sub(pr,'a:spcAft'),'a:spcPts',val=cp(pp.get('after',0)))
   if 'bullet' in pp or 'autonum' in pp:
    color(sub(pr,'a:buClr'),pp.get('buColor','#1A1A1A'))
    sub(pr,'a:buSzPct',val=round(pp.get('buSz',100)*1000))
    sub(pr,'a:buFont',typeface=pp.get('buFont') or (rs[0].get('lat',LAT) if rs else LAT))
    if 'autonum' in pp:sub(pr,'a:buAutoNum',type=pp['autonum'],startAt=pp.get('start',1))
    else:sub(pr,'a:buChar',char=pp['bullet'])
   else:sub(pr,'a:buNone')
   if rs:style(sub(pr,'a:defRPr'),rs[0])
  off=0
  for r in rs:
   if not r['t']:continue
   if q.get('field'):rr=sub(p,'a:fld',id='{'+str(uuid.uuid5(uuid.NAMESPACE_DNS,'report.page.'+r['t'])).upper()+'}',type='slidenum')
   else:rr=sub(p,'a:r')
   style(sub(rr,'a:rPr'),r,off);sub(rr,'a:t').text=r['t']
  if ni+1<len(ps) and ps[ni+1].get('br'):continue
  if rs:style(sub(p,'a:endParaRPr'),rs[-1],off)
  else:sub(p,'a:endParaRPr',lang='ko-KR',sz=fs(mx))
def apply_shape(el,q):
 for tagname in ['p:style','p:txBody']:
  for old in find(el,tagname):el.remove(old)
 sp=get(el,'p:spPr');sp.clear()
 xf=sub(sp,'a:xfrm');xfrm(xf,q['box']);geom(sp,q)
 if q.get('stops'):
  g=sub(sp,'a:gradFill',rotWithShape='1');ls=sub(g,'a:gsLst')
  for d,c in q['stops']:color(sub(ls,'a:gs',pos=d),c)
  sub(g,'a:lin',ang=q.get('angle',0),scaled=False)
 else:fill(sp,q.get('bg'))
 stroke(sp,q.get('line'));sub(sp,'a:effectLst')
 nv=get(el,'p:nvSpPr/p:cNvSpPr')
 if nv is not None:
  nv.clear()
  if q.get('ps') and not q.get('bg') and not q.get('line'):nv.set('txBox','1')
 if q.get('ps'):populate(sub(el,'p:txBody'),q,*q['box'][2:])
 if q.get('rotation'):xf.set('rot',str(round(q['rotation']*60000)))
def apply_table(el,t):
 xfrm(get(el,'p:xfrm'),t['box'])
 tbl=get(el,'.//a:tbl');rows=t['rows'];cols=t['cols']
 pr=get(tbl,'a:tblPr');pr.clear();setatt(pr,firstRow=False,firstCol=False,lastRow=False,lastCol=False,bandRow=False,bandCol=False)
 sub(pr,'a:noFill');sub(pr,'a:effectLst')
 grid=get(tbl,'a:tblGrid');grid.clear()
 for w in cols:sub(grid,'a:gridCol',w=emu(w))
 tr0=find(tbl,'a:tr')
 assert len(tr0)==len(rows),(len(tr0),len(rows))
 TC={}
 for cell in t['cells']:
  r=cell['r'];c=cell['c'];rs=cell.get('rs',1);cs=cell.get('cs',1)
  for dr in range(rs):
   for dc in range(cs):TC[(r+dr,c+dc)]=cell
 for r,hh in enumerate(rows):
  tr=tr0[r];tr.set('h',emu(hh));cells=find(tr,'a:tc')
  assert len(cells)==len(cols),(len(cells),len(cols))
  for c,ww in enumerate(cols):
   td=cells[c];v=TC.get((r,c),dict(r=r,c=c,ps=[]));r0=v['r'];c0=v['c'];rs=v.get('rs',1);cs=v.get('cs',1);dr=r-r0;dc=c-c0
   td.clear()
   if rs>1 and dr==0:td.set('rowSpan',str(rs))
   if cs>1 and dc==0:td.set('gridSpan',str(cs))
   if dc:td.set('hMerge','1')
   if dr:td.set('vMerge','1')
   real=not dc and not dr
   tx=sub(td,'a:txBody')
   populate(tx,v if real else {},sum(cols[c0:c0+cs]),sum(rows[r0:r0+rs]),True)
   tt,rt,bt,lt=v.get('pad') or [0,0,0,0]
   if not real:tt=rt=bt=lt=0
   pr=sub(td,'a:tcPr',marL=emu(lt),marR=emu(rt),marT=emu(tt),marB=emu(bt),anchor=v.get('va') or 'ctr',anchorCtr=False,vert='horz',horzOverflow='overflow')
   for k,show in [('l',dc==0),('r',dc==cs-1),('t',dr==0),('b',dr==rs-1)]:
    # Propagate the outside border across merged row and column continuations.
    bd=v.get('sides',{}).get(k) if (real or show) else None
    stroke(pr,bd,'a:ln'+k.upper())
   stroke(pr,None,'a:lnTlToBr');stroke(pr,None,'a:lnBlToTr')
   fill(pr,v.get('fill'))
 # Both neighboring cells must describe the same visible edge. PowerPoint
 # honors a noFill edge on the previous cell over the next cell's colored one.
 def join(a,b,ab,ba):
  p=get(a,'a:tcPr');q=get(b,'a:tcPr')
  l=get(p,'a:ln'+ab);r=get(q,'a:ln'+ba)
  lv=get(l,'a:solidFill') is not None;rv=get(r,'a:solidFill') is not None
  if lv==rv:return
  src,dest=(l,r) if lv else (r,l)
  m=deepcopy(src);m.tag=dest.tag;dest.getparent().replace(dest,m)
 mat=[find(row,'a:tc') for row in tr0]
 for j,row in enumerate(mat):
  for k,td in enumerate(row):
   if k and not td.get('hMerge'):join(row[k-1],td,'R','L')
   if j and not td.get('vMerge'):join(mat[j-1][k],td,'B','T')
def apply_pic(el,q):
 sp=get(el,'p:spPr')
 bound=q['box'];x,y,w,h=bound
 iw,ih=q['pixels']
 if 'crop' not in q and q.get('fit')!='fill':
  f=min(w/iw,h/ih);box=[x+(w-f*iw)/2,y+(h-f*ih)/2,f*iw,f*ih]
 else:
  b=q.get('crop');box=bound
 blip=get(el,'p:blipFill');src=get(blip,'a:srcRect')
 if src is not None:blip.remove(src)
 if 'crop' in q:
  l,t,r,bb=b
  sr=new('a:srcRect',l=round(l/iw*100000),t=round(t/ih*100000),r=round((iw-r)/iw*100000),b=round((ih-bb)/ih*100000))
  blip.insert(1,sr)
 sp.clear();xfrm(sub(sp,'a:xfrm'),box)
 if q.get('holes') or q.get('ovals'):
  # The original artwork remains losslessly embedded. A non-destructive
  # editable picture geometry omits the letters under the native text objects.
  w,h=box[2:];sx=w/iw;sy=h/ih
  cmd=[['M',0,0],['L',w,0],['L',w,h],['L',0,h],['Z']]
  for cx0,cy0,rx,ry in q.get('ovals',[]):
   x=cx0*sx;y=cy0*sy;u=rx*sx;v=ry*sy;d=.5522847498
   cmd.extend([['M',x+u,y],['C',x+u,y-v*d,x+u*d,y-v,x,y-v],['C',x-u*d,y-v,x-u,y-v*d,x-u,y],
      ['C',x-u,y+v*d,x-u*d,y+v,x,y+v],['C',x+u*d,y+v,x+u,y+v*d,x+u,y],['Z']])
  for l,t,r,b in q.get('holes',[]):
   cmd.extend([['M',l*sx,t*sy],['L',l*sx,b*sy],['L',r*sx,b*sy],['L',r*sx,t*sy],['Z']])
  geom(sp,dict(k='poly',box=box,bg=True,cmds=cmd))
 else:sub(sub(sp,'a:prstGeom',prst='rect'),'a:avLst')
 stroke(sp,None);sub(sp,'a:effectLst')
 for lock in find(el,'.//a:picLocks'):lock.clear();lock.set('noChangeAspect','1')
def apply_group(els,nm,idx):
 g=new('p:grpSp');nv=sub(g,'p:nvGrpSpPr');sub(nv,'p:cNvPr',id=idx,name=nm);sub(nv,'p:cNvGrpSpPr');sub(nv,'p:nvPr')
 bxs=[q['box'] for el,q in els];x=min(b[0] for b in bxs);y=min(b[1] for b in bxs)
 w=max(b[0]+b[2] for b in bxs)-x;h=max(b[1]+b[3] for b in bxs)-y
 xf=sub(sub(g,'p:grpSpPr'),'a:xfrm');xfrm(xf,[x,y,w,h]);sub(xf,'a:chOff',x=emu(x),y=emu(y));sub(xf,'a:chExt',cx=emu(w),cy=emu(h))
 for el,q in els:g.append(el)
 return g

