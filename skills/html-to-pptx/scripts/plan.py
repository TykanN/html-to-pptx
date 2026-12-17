"""Turn measured boxes into editable objects. Ambiguity stays in the plan."""
from copy import deepcopy
from collections import Counter
import math, re

SYNC=['bar','col','barstack','colstack','barstack100','colstack100','line','bubble','scatter','pie','doughnut']
ALIASES={'column':'col','columnstack':'colstack','columnstack100':'colstack100','donut':'doughnut'}
NUMBERS={'decimal':'arabicPeriod','lower-alpha':'alphaLcPeriod','upper-alpha':'alphaUcPeriod','lower-roman':'romanLcPeriod','upper-roman':'romanUcPeriod'}
BULLETS={'disc':'•','circle':'○','square':'■'}
RE_MARK=re.compile(r'^\s*([•●■▪◦○‣–‒-])\s+')
GENERIC_FONTS={'-apple-system','sans-serif','system-ui','ui-sans-serif','serif','cursive','monospace','BlinkMacSystemFont'}
EAST=re.compile('[가-힣ㄱ-ㆎ一-龥ぁ-ヿ]')
def font_pair(txt):
    families=[a.strip().strip("'\"") for a in txt.split(',')]
    plain=[f for f in families if f and f not in GENERIC_FONTS]
    lat=next(iter(plain),'Arial' if 'serif' not in families else 'Times New Roman')
    ea=next((f for f in plain if EAST.search(f) or re.search(r'Gothic|CJK|KR\b|Noto Sans (JP|SC|TC)|Pretendard|Nanum|Dotum|Batang|Meiryo',f,re.I)),None)
    if ea is None:ea='Apple SD Gothic Neo' if '-apple-system' in families else '맑은 고딕'
    return lat,ea

def paragraphs(ps):
    result=[]
    for k,p in enumerate(ps):
        rp={'runs':[],'lh':p.get('lh')}
        if k:rp['br']=True
        for r in p['runs']:
            lat,ea=font_pair(r.get('families') or r.get('lat') or '')
            run={k:v for k,v in r.items() if k not in ('families','lh','bb')}
            run.update(lat=lat,ea=r.get('ea') or ea)
            if not run.get('c'):run['c']='#1A1A1A'
            rp['runs'].append(run)
        result.append(rp)
    return result

def measured_bars(o,s,issue):
    """Fit the plot to equal-pitch DOM bars only when all original values agree."""
    marks=o.get('marks',[])
    tp=s['type'];zs=s['series']
    if not marks or tp not in ('bar','col') or len(zs)!=1 or o['spec'].get('plot'):return
    vals=zs[0]['vals'];hor=tp=='bar';n=len(vals)
    def mismatch(why):
        issue(o['id'],'check CSS bars against original data: '+why)
    if len(marks)!=n or n<2 or min(vals)<0 or s['min']!=0:
        mismatch('count, scale or direction');return
    index=1 if hor else 0
    box=[m['box']for m in marks]
    positions=[r[index]+r[index+2]/2 for r in box]
    thickness=[r[index+2]for r in box]
    starts=[r[0]if hor else r[1]+r[3] for r in box]
    lengths=[r[2] if hor else r[3]for r in box]
    pitch=(positions[-1]-positions[0])/(n-1)
    if pitch<=0 or (hor and not s['rev'])or (not hor and s['rev']):
        mismatch('category order');return
    if min(thickness)<=0 or max(thickness)-min(thickness)>.3 or max(starts)-min(starts)>.3 or max(abs(p-positions[0]-j*pitch)for j,p in enumerate(positions))>.3:
        mismatch('uneven edges or pitch');return
    gap=100*(pitch/(sum(thickness)/n)-1)
    if not -.1<=gap<=500:mismatch('gap');return
    if not any(vals):mismatch('zero scale');return
    basis=sum(v*x for v,x in zip(vals,lengths))/sum(v*v for v in vals)
    if max(abs(length-v*basis)for v,length in zip(vals,lengths))>.6:mismatch('lengths do not match the data');return
    span=basis*s['max'];first=positions[0]-pitch/2
    x,y,w,h=o['box']
    if abs(span-(w if hor else h))<.25:span=w if hor else h
    plot=[starts[0],first,span,n*pitch]if hor else [first,starts[0]-span,n*pitch,span]
    a,b,c,d=plot
    if min(a-x,b-y,x+w-a-c,y+h-b-d)<-.75:
        mismatch('plot exceeds parent bounds');return
    s['plot']=[round(v,6)for v in plot];s['gap']=max(0,min(500,gap))
    zs[0]['pcolors']=[m['fill']for m in marks]
    s['geometrySource']='measured-css-bars'


def chart(o,issue):
    s=deepcopy(o['spec']);s['type']=ALIASES.get(s.get('type'),s.get('type'))
    tp=s['type'];series=s.get('series') or [];n=len(series[0].get('vals',[])) if series else 0
    if not n or tp not in SYNC:issue(o['id'],'map unsupported/empty chart '+str(tp));return
    if tp in ('pie','doughnut','bubble','scatter') and len(series)!=1:issue(o['id'],'map each series for '+tp);return
    if not s.get('cats') and tp in ('scatter','bubble'):s['cats']=[str(i+1) for i in range(n)]
    if len(s.get('cats',[]))!=n:issue(o['id'],'unresolved category names');return
    s['cats']=list(map(str,s['cats']))
    for i,series0 in enumerate(series):
        for key in ['vals']+(['xvals'] if tp in ('scatter','bubble') else [])+(['sizes'] if tp=='bubble' else []):
            nums=series0.get(key,[])
            if len(nums)!=n or any(v is None or not isinstance(v,(float,int)) or not math.isfinite(v) for v in nums):
                issue(o['id'],'incomplete or nonnumeric series '+key);return
        if tp=='bubble' and any(v<0 for v in series0['sizes']):issue(o['id'],'negative bubble sizes');return
        series0.setdefault('name','Series '+str(i+1));series0.setdefault('color','#006DAF')
        series0.setdefault('fmt',s.get('fmt','General'))
        if series0.get('lab'):series0['lab'].setdefault('fmt',series0['fmt'])
    box=o['box'][:];x,y,w,h=box
    plot=s.setdefault('plot',box[:]);l,t,W,H=plot
    if min(w,h,W,H)<=0:issue(o['id'],'non-positive plot size');return
    if min(l-x,t-y,x+w-l-W,y+h-t-H)<-.75:issue(o['id'],'plot exceeds frame; expand frame or recompute from source')
    values=[v for z in series for v in z['vals']]
    if 'stack' in tp and not tp.endswith('100'):
        values.extend(sum(nums) for nums in zip(*(z['vals'] for z in series)))
    s.setdefault('min',min(0,min(values)))
    s.setdefault('max',1 if tp.endswith('100') else max(1,max(values)))
    if s['max']<=s['min']:issue(o['id'],'invalid axis extent')
    if tp in ('bubble','scatter'):
        xs=series[0]['xvals'];s.setdefault('xmin',min(0,min(xs)));s.setdefault('xmax',max(1,max(xs)))
    s.setdefault('rev',tp.startswith('bar'));s.setdefault('overlap',100 if 'stack' in tp else 0)
    s.setdefault('gap',0);s.setdefault('name','Chart '+o['id'])
    measured_bars(o,s,issue)
    return dict(k='chart',name=s['name'],box=box,spec=s)

def table(o,issue):
    if o['kind']=='table':
        cells=deepcopy(o['cells'])
        for c in cells:
            c['ps']=paragraphs(c['ps']);c.pop('box',None);c['free']=True
        return dict(k='table',name=o['name'],box=o['box'][:],cells=cells,rows=o['rows'][:],cols=o['cols'][:])
    s=o['spec'];cells=[]
    if not all(k in s for k in ('rowh','colw','cells')):issue(o['id'],'map table dimensions and cell specs');return
    for c0 in s['cells']:
        c=deepcopy(c0)
        lines=c.pop('paras',None)
        if lines is None:
            lines=[[dict(t=v,**{k:c[k] for k in ['sz','b','c','it','u','ls'] if k in c and k!='c'})]for v in str(c.get('t','')).split('\n')]
        ps=[]
        for line in lines:
            if isinstance(line,str):line=[{'t':line}]
            if not isinstance(line,list):issue(o['id'],'map complex cell paragraphs');continue
            runs=[]
            for a in line:
                if isinstance(a,str):a={'t':a}
                r=dict(a);r['t']=str(r.get('t',''));r.setdefault('c',c.get('color','#1A1A1A'));r.setdefault('sz',c.get('sz',12))
                runs.append(r)
            ps.append({'runs':runs,'lh':c.get('lh')})
        c['ps']=paragraphs(ps);c['free']=True
        if any(RE_MARK.match(r.get('t','')) for p in c['ps'] for r in p['runs']):issue(o['id'],'convert cell bullets or legend into paragraph markers')
        if c.get('al') in ['left','right','center']:c['al']={'left':'l','right':'r','center':'ctr'}[c['al']]
        cells.append(c)
    return dict(k='table',name=s.get('name',o['id']),box=o['box'][:],cells=cells,rows=s['rowh'],cols=s['colw'])

def text(o,issue):
    ps=paragraphs(o['ps']);p=ps[0];r=p['runs'][0];x,y,w,h=o['box'];marker=o.get('marker')
    match=RE_MARK.match(r['t'])
    if marker:
        if marker in NUMBERS:
            p.update(autonum=NUMBERS[marker],start=o.get('ordinal') or 1)
        elif marker in BULLETS:p['bullet']=BULLETS[marker]
        else:issue(o['id'],'choose native bullet/number for '+marker)
        if match:issue(o['id'],'possible duplicate literal bullet and list marker')
    elif match:
        p['bullet']=match[1];r['t']=r['t'][match.end():]
    if 'bullet' in p or 'autonum' in p:
        if not r['t'] and len(p['runs'])>1:p['runs'].pop(0)
        z=r['sz'];p['buColor']=o.get('markerColor') if marker else r.get('c')
        p['buColor']=p['buColor'] or r.get('c') or '#1A1A1A'
        p['buSz']=max(25,min(400,(o.get('markerSize') or z)/z*100))
        p['hang']=min(x,z*(1.35 if 'autonum' in p else .98)) if marker else z*.86
        if marker and not o.get('listInside'):x-=p['hang'];w+=p['hang']
        if p['hang']<=0:issue(o['id'],'list marker may extend outside slide')
    label=''.join(z['t'] for z in p['runs']).strip()
    return dict(k='shape',name=label[:60] or o['id'],box=[x,y,w,h],ps=ps,free=True,al=o['al'],va='ctr')

def prepare(meta):
    first=meta['slides'][0];w,h=first['width'],first['height']
    plan={'version':1,'source':meta['html'],'width':w,'height':h,'slides':[],'unresolved':[]}
    for key in ('missing','blocked','errors','missingImages'):
        for what in meta[key]:plan['unresolved'].append({'page':0,'id':key,'why':what})
    for page in meta['slides']:
        items=[];n=page['n']
        def issue(id_,why):plan['unresolved'].append(dict(page=n,id=id_,why=why))
        def add(item,src):
            if item:
                item.update(source=src,uid=len(items)+1);items.append(item)
        if abs(page['width']-w)>.5 or abs(page['height']-h)>.5:issue('page','different slide sizes')
        for a in page['issues']:issue(a['id'],a['why'])
        for o in page['items']:
            kind=o['kind'];src=o['id'];x,y,bw,bh=o['box']
            if min(x,y,w-x-bw,h-y-bh)<-1.1:issue(src,'item outside source bounds')
            if kind=='text':add(text(o,issue),src)
            elif kind=='image':
                if not o.get('im'):issue(src,'unresolved image, SVG or unsupported encoding');continue
                if bw*bh>=.80*w*h:issue(src,'near-slide-sized art; confirm original photograph and reconstruct text')
                if o.get('fit') not in ('contain','fill'):issue(src,'image crop or alignment')
                add(dict(k='image',box=o['box'],im=o['im'],name=o.get('alt') or src,sha256=o['sha256'],fit=o.get('fit')),src)
            elif kind=='box':
                bd=o['bd'];r=o['rad'];uniform=len(bd)==4 and all(q==bd['l']for q in bd.values())
                rad=(min(bw,bh)*float(r[:-1])/100 if r.endswith('%') and ' ' not in r else float(r.removesuffix('px')) if r.endswith('px') and ' ' not in r else 0)
                if rad and bd and not uniform:issue(src,'unequal rounded borders')
                if o.get('bg') or uniform:
                    obj=dict(k='shape',box=o['box'],bg=o['bg'],name=src,rad=rad,line=bd['l']if uniform else None)
                    if r=='50%':obj['geom']='ellipse'
                    add(obj,src)
                if not uniform:
                    for side,style in bd.items():
                        x1,y1,x2,y2={'l':[x,y,x,y+bh],'t':[x,y,x+bw,y],'r':[x+bw,y,x+bw,y+bh],'b':[x,y+bh,x+bw,y+bh]}[side]
                        add(dict(k='line',box=[x1,y1,x2-x1,y2-y1],pts=[x1,y1,x2,y2],line=style,name=src+'.'+side),src)
            elif kind=='table' or o.get('role')=='table':
                add(table(o,issue),src)
                for j,a in enumerate(o.get('spec',{}).get('charts',[])):
                    if not all(t in a for t in ('x','y','w','h','spec')):issue(src,'map embedded chart');continue
                    add(chart(dict(id=src+'.chart'+str(j),box=[a[t] for t in 'xywh'],spec=a['spec']),issue),src)
            elif o.get('role')=='chart':add(chart(o,issue),src)
            elif kind=='spec':issue(src,'check '+str(o.get('role'))+' semantic object; reconstruct vectors or hidden chart')
        if not items:issue('page','no native content recognized')
        if sum(z['k']=='shape' and z.get('geom')=='ellipse' for z in items)>=3:issue('page','possible data bubbles, map to chart')
        if len([o for o in items if o['k']=='shape' and o.get('bg') and not o.get('ps')])>=5:issue('page','repeated fills may be a table or data marks')
        plan['slides'].append(dict(page=n,title=page['title'],bg=page['bg'],items=items))
    if meta.get('base'):
        plan['baseMap']=None
        plan['unresolved'].append({'page':0,'id':'baseMap','why':'Align original pages by content. Use null entries for new pages or set assetsOnly for an image donor.'})
    return plan

