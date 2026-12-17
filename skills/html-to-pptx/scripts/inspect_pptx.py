"""Check what is actually present in a PPTX, independent of its rendering."""
from collections import Counter
from pathlib import Path
from io import BytesIO
from zipfile import ZipFile,BadZipFile
import math,re,posixpath,unicodedata
from lxml import etree as ET
from openpyxl import load_workbook
from openpyxl.utils.cell import range_boundaries
from office import get,find,parse,local,ns,tag
from assets import attr,links,relname,target
from runtime import digest,read_json,write_json,child
from plan import ALIASES,RE_MARK

def norm(s):
    return re.sub(r'[\s\u200b\u00ad\u2060\ufeff]','',unicodedata.normalize('NFC',str(s if s is not None else '')))
def body(el):
    return norm(''.join(t.text or '' for t in find(el,'.//a:t')))
def runs(t):
    if 'ps' in t:return ''.join(str(r.get('t',''))for p in t['ps']for r in p.get('runs',[]))
    if 'paras' in t:return ''.join(str(r.get('t','') if isinstance(r,dict) else r)for p in t['paras']for r in p)
    return str(t.get('t',''))
def eq(a,b):
    if a is None or b is None:return a is b or (a in ('',None) and b in ('',None))
    if type(a) in (int,float) or type(b) in (int,float):
        try:return math.isclose(float(a),float(b),abs_tol=2e-13,rel_tol=2e-13)
        except (TypeError,ValueError):return False
    return norm(a)==norm(b)
def same(a,b):
    return len(a)==len(b) and all(eq(i,j)for i,j in zip(a,b))
def cached(ref):
    cache=get(ref,'c:numCache' if local(ref)=='numRef' else 'c:strCache')
    if cache is None or get(cache,'c:ptCount') is None:raise ValueError('missing chart cache')
    n=int(get(cache,'c:ptCount').get('val'))
    if not 0<=n<=1048576:raise ValueError('invalid point count')
    out=[None]*n;seen=set()
    for pt in find(cache,'c:pt'):
        idx=int(pt.get('idx'))
        if idx in seen or not 0<=idx<n:raise ValueError('invalid or duplicate cache index')
        seen.add(idx)
        val=get(pt,'c:v')
        if val is None:raise ValueError('missing chart value')
        out[idx]=val.text
    return out
def cell_range(wb,formula):
    tab,addr=formula.rsplit('!',1)
    sheet=wb[tab.strip("'").replace("''","'")]
    l,t,r,b=range_boundaries(addr.replace('$',''))
    if None in (l,t,r,b) or not (1<=l<=r<=16384 and 1<=t<=b<=1048576) or (r-l+1)*(b-t+1)>1048576:
        raise ValueError('bad reference range')
    return [sheet.cell(j,k).value for j in range(t,b+1)for k in range(l,r+1)]
def value(el,path,d=None):
    x=get(el,path)
    return x.get('val',d) if x is not None else d
def hazards(root):
    for e in root.iter():
        if not isinstance(e.tag,str):continue
        t=local(e)
        if t in ('outerShdw','innerShdw','prstShdw','shadow','shdw','buBlip') or (t=='effectRef' and e.get('idx')!='0'):yield t
def package(z,fail,warning,owner=''):
    names=z.namelist();files=set(names)
    if len(names)!=len(files):fail('duplicate-zip-entry',owner)
    if z.testzip() is not None:fail('zip-integrity',owner)
    if '[Content_Types].xml' not in files or '_rels/.rels' not in files:fail('package-structure',owner)
    for f in names:
        if not f.endswith(('.xml','.rels','.vml')):continue
        try:doc=parse(z.read(f))
        except ET.XMLSyntaxError as ex:fail('malformed-xml',owner+f,str(ex));continue
        if f.endswith('.rels'):
            origin=posixpath.join(posixpath.dirname(posixpath.dirname(f)),posixpath.basename(f)[:-5])
            ids=set()
            for e in doc:
                key=e.get('Id')
                if key in ids or not key:fail('duplicate-relationship',owner+f,key)
                ids.add(key)
                if e.get('TargetMode')=='External':
                    (warning if e.get('Type','').endswith('/hyperlink') else fail)('external-relationship',owner+f,key)
                elif target(origin,e.get('Target',''))not in files:fail('broken-relationship',owner+f,key)
        elif f=='[Content_Types].xml':
            for e in doc:
                if e.get('PartName') and e.get('PartName').lstrip('/') not in files:fail('missing-content-part',owner+e.get('PartName'))
        else:
            for kind,num in Counter(hazards(doc)).items():
                fail('image-bullet' if kind=='buBlip' else 'shadow-or-effect',owner+f,kind,num)
            ids={e.get('Id') for e in parse(z.read(relname(f)))} if relname(f) in files else set()
            for el in doc.iter():
                for k,v in el.attrib.items():
                    if k.startswith('{'+ns['r']+'}') and v and v not in ids:fail('missing-relationship-id',owner+f,v)
        if owner and 'externallink' in f.lower():fail('external-workbook',owner+f)
def manual_layout(root,part,fail,warning):
    for m in find(root,'.//c:plotArea/c:layout/c:manualLayout'):
        if not any(get(m,'c:'+k)is not None for k in 'xywh'):continue
        bad=[]
        for a,b in [('x','w'),('y','h')]:
            x=value(m,'c:'+a);w=value(m,'c:'+b)
            if x is None or w is None:warning('partial-plot-layout',part,a+b);continue
            x,w=float(x),float(w)
            if value(m,'c:'+a+'Mode','factor')!='edge':
                if not math.isfinite(x):bad.append(a)
                warning('relative-plot-offset',part,a)
            else:
                end=w if value(m,'c:'+b+'Mode','factor')=='edge' else x+w
                if not (0<=x<1 and x<end<=1.000000001):bad.append(a+b)
            if not 0<w<=1.000000001:bad.append(b)
        if bad:
            direct=any(not 0<=float(value(m,'c:'+k,'0'))<1 for k in 'xy') or any(not 0<float(value(m,'c:'+k,'1'))<=1 for k in 'wh')
            fail('plot-outside-frame' if direct else 'plot-combined-overflow',part,' '.join(bad))
    for group in find(root,'.//c:bubbleChart'):
        if get(group,'c:bubble3D') is not None:fail('powerpoint-bubble3d',part)
        for ser in find(group,'c:ser'):
            order=[local(k) for k in ser]
            if 'bubbleSize' not in order or ('bubble3D'in order and (order.count('bubble3D')!=1 or order.index('bubble3D')<order.index('bubbleSize'))):
                fail('bubble-series-order',part)
def chart(z,part,name,bookset,fail,warning,tot):
    root=parse(z.read(part))
    manual_layout(root,part,fail,warning)
    ser=find(root,'.//c:ser')
    if not ser:fail('empty-chart',name);return
    group=ser[0].getparent();kind=local(group)
    book=get(root,'c:externalData')
    work=links(z,part).get(attr(book,'id')) if book is not None else None
    if not work or not work.endswith('.xlsx') or work not in z.namelist():fail('missing-embedded-book',part);return
    if work in bookset:fail('shared-workbook',part)
    bookset.add(work)
    data=z.read(work)
    with ZipFile(BytesIO(data))as embedded:package(embedded,fail,warning,work+'!')
    wb=load_workbook(BytesIO(data),data_only=True,keep_links=False)
    refs={}
    for key in ('numRef','strRef'):
        for ref in find(root,'.//c:'+key):
            form=get(ref,'c:f')
            if form is None or not form.text:fail('missing-formula',part);continue
            actual=cell_range(wb,form.text)
            points=cached(ref)
            if not same(actual,points):fail('cache-vs-xlsx',part,form.text)
            refs[ref]=points;tot['cellReferences']+=1
    for ref in root.xpath('.//*[local-name()="datalabelsRange"]'):
        formula=ref.xpath('./*[local-name()="f"]/text()')
        if not formula:fail('missing-label-range',part);continue
        actual=cell_range(wb,formula[0])
        for pt in find(ref,'.//c:pt'):
            n=int(pt.get('idx'))
            if not 0<=n<len(actual) or not eq(actual[n],get(pt,'c:v').text):fail('label-vs-xlsx',part,n)
    wb.close()
    series=[]
    for s in ser:
        d={}
        for key in ('tx','cat','val','xVal','yVal','bubbleSize'):
            e=get(s,'c:'+key)
            if e is None:continue
            pts=next((refs[x] for x in e if x in refs),None)
            if pts is not None:d[key]=pts
            elif key!='tx':fail('unlinked-series',part,key)
        expected=['xVal','yVal'] if kind in ('bubbleChart','scatterChart')else ['cat','val']
        if kind=='bubbleChart':expected.append('bubbleSize')
        lengths=[len(d.get(t,[])) for t in expected]
        if min(lengths)==0 or len(set(lengths))>1:fail('series-length',part,lengths)
        series.append(d)
    return dict(kind=kind,name=name,series=series,direction=value(group,'c:barDir'),grouping=value(group,'c:grouping'))
def match_chart(spec,c):
    t=ALIASES.get(spec.get('type'),spec.get('type',''))
    family='barChart' if t.startswith(('bar','col'))else t+'Chart'
    if c['kind']!=family or len(spec.get('series',[]))!=len(c['series']):return False
    if family=='barChart':
        if c['direction']!=t[:3]:return False
        grouping='percentStacked' if t.endswith('100')else ('stacked' if 'stack' in t else 'clustered')
        if c['grouping']!=grouping:return False
    for old,new in zip(spec['series'],c['series']):
        if t in ('bubble','scatter'):
            if 'xvals'in old:
                if not same(old['xvals'],new.get('xVal',[])) or not same(old['vals'],new.get('yVal',[])):return False
            elif not same(old['vals'],new.get('xVal',[])):return False
            if t=='bubble' and not same(old.get('sizes',[]),new.get('bubbleSize',[])):return False
        elif not same(old['vals'],new.get('val',[])) or not same(spec.get('cats',[]),new.get('cat',[])):return False
    return True
def match_table(t,table,alltext,source,neighbor_text):
    rows=find(table,'a:tr');cols=find(table,'a:tblGrid/a:gridCol')
    if len(rows)!=len(t.get('rows',t.get('rowh',[]))) or len(cols)!=len(t.get('cols',t.get('colw',[]))):return False
    for q in t.get('cells',[]):
        el=find(rows[q['r']],'a:tc')[q['c']]
        if any(int(el.get(k,1))!=q.get(l,1) for k,l in [('rowSpan','rs'),('gridSpan','cs')]):return False
        tx=norm(runs(q));actual=body(el)
        if tx==actual:continue
        if source:
            # A nested HTML table gets its own drawing frame in PowerPoint.
            if any(ex and tx==actual+ex for ex in neighbor_text):continue
            if '■' in tx and actual==tx.split('■')[0] and all(x in alltext for x in tx.split('■')[1:]):continue
            if re.sub(r'[•▪●◦■]','',tx)==actual and get(el,'.//a:buChar') is not None:continue
        return False
    return True


def grid_check(t,fail):
    grid=[find(r,'a:tc')for r in find(t,'a:tr')];C=len(find(t,'a:tblGrid/a:gridCol'))
    if not grid or not C or any(len(row)!=C for row in grid):fail('invalid-table-grid');return
    covered=set()
    for i,row in enumerate(grid):
        for j,el in enumerate(row):
            if (i,j) in covered:continue
            R,S=int(el.get('rowSpan',1)),int(el.get('gridSpan',1))
            if min(R,S)<1 or i+R>len(grid) or j+S>C:fail('invalid-table-span',i,j);continue
            for a in range(R):
                for b in range(S):
                    sub=grid[i+a][j+b]
                    if (i+a,j+b) in covered or any((sub.get(key) in ('1','true'))!=bool(expected) for key,expected in [('vMerge',a),('hMerge',b)]):
                        fail('merged-cell-flags',i+a,j+b)
                    covered.add((i+a,j+b))
def compare_specs(context,tabs,charts,live_tables,live_charts,alltext,fail,tot):
    pool=live_charts[:];tables=live_tables[:]
    for c in charts:
        idx=next((i for i,actual in enumerate(pool) if match_chart(c,actual)),None)
        if idx is None:fail(context+'-chart',c.get('name'),c.get('type'));continue
        pool.pop(idx);tot[context+'Charts']+=1
        tot[context+'Values']+=sum(len(z['vals']) for z in c['series'])
    for t in tabs:
        idx=next((i for i,actual in enumerate(tables) if match_table(t,actual,alltext,context=='html',[body(a)for a in live_tables if a is not actual])),None)
        if idx is None:fail(context+'-table',t.get('name') or 'table');continue
        tables.pop(idx);tot[context+'Tables']+=1;tot[context+'Cells']+=len(t.get('cells',[]))
    if context=='plan' and (pool or tables):fail('unmapped-table-or-chart',len(pool),len(tables))
def shape_text(slide):
    return Counter(t for el in find(slide,'.//p:sp') if (t:=body(el)))
def bullets_of(row):
    for p in row.get('ps',[]):
        if p.get('bullet'):yield p['bullet']
        if p.get('autonum'):yield 'auto:'+p['autonum']+':'+str(p.get('start',1))
def inspect(deck,job=None,plan=None):
    deck=Path(deck)
    source=read_json(Path(job)/'source.json') if job else None
    fullplan=read_json(plan) if plan else None
    obj=fullplan.get('slides') if isinstance(fullplan,dict) else fullplan
    totals=Counter({k:0 for k in ('slides','tables','charts','workbooks','pictures','bullets','shadows')})
    result={'sha256':digest(deck),'totals':totals,'errors':[],'warnings':[],'pages':[],'chartTypes':Counter(),'bulletTypes':Counter()}
    n=0
    def issue(lev,code,*info):
        result[lev].append(dict(page=n,code=code,detail=[str(i)[:220]for i in info]))
        if code=='shadow-or-effect':totals['shadows']+=int(info[-1])
    def fail(code,*info):issue('errors',code,*info)
    def warn(code,*info):issue('warnings',code,*info)
    if source:
        result['sourceSha256']=digest(Path(job)/'source.json')
        for field in ('missing','missingImages','errors','blocked'):
            if source[field]:fail('incomplete-source',field,len(source[field]))
        for pg in source['slides']:
            if digest(child(job,pg['reference']))!=pg['referenceSha256']:fail('reference-changed',pg['n'])
    else:warn('no-html-source')
    if plan:
        result['planSha256']=digest(plan)
        if isinstance(fullplan,dict):
            if source and fullplan.get('source')!=source['html']:fail('plan-source-mismatch')
            if fullplan.get('unresolved'):fail('plan-unresolved',len(fullplan['unresolved']))
    else:warn('no-native-plan')
    with ZipFile(deck) as z:
        package(z,fail,warn)
        pres='ppt/presentation.xml';doc=parse(z.read(pres));rs=links(z,pres)
        ordered=[rs[attr(sl,'id')]for sl in find(doc,'p:sldIdLst/p:sldId')]
        original_size=get(doc,'p:sldSz')
        W,H=[int(original_size.get(k))for k in ('cx','cy')]
        if not ordered or len(set(ordered))!=len(ordered) or min(W,H)<=0:fail('invalid-presentation')
        if source and len(ordered)!=len(source['slides']):fail('html-page-count',len(ordered),len(source['slides']))
        if obj is not None and len(ordered)!=len(obj):fail('plan-page-count',len(ordered),len(obj))
        if {k for k in z.namelist() if re.fullmatch(r'ppt/slides/[^/]+\.xml',k)}!=set(ordered):fail('orphan-slide')
        books=set();seen=set()
        for n,part in enumerate(ordered,1):
            slide=parse(z.read(part));rels=links(z,part)
            totals['slides']+=1
            if slide.get('show')in ('false','0'):fail('hidden-slide')
            nv=find(slide,'.//p:cNvPr')
            if len({e.get('id')for e in nv})!=len(nv):fail('duplicate-shape-id')
            for el in nv:
                if el.get('hidden') in ('true','1'):fail('hidden-shape',el.get('name'))
            text=body(slide)
            markers=Counter()
            for par in find(slide,'.//a:p'):
                for el in find(par,'a:pPr/a:buChar'):markers[el.get('char')]+=1
                for el in find(par,'a:pPr/a:buAutoNum'):markers['auto:'+el.get('type')+':'+el.get('startAt','1')]+=1
                raw=''.join(t.text or ''for t in find(par,'.//a:t')).strip()
                if re.match(r'^(?:[•●▪◦■‣]|[-–‒]\s+\S)',raw):fail('literal-bullet',raw[:55])
            result['bulletTypes'].update(markers)
            tables=find(slide,'.//a:tbl')
            for t in tables:grid_check(t,fail)
            pics=[]
            for e in find(slide,'.//p:pic'):
                blip=get(e,'.//a:blip')
                img=rels.get(attr(blip,'embed')) if blip is not None else None
                if not img or img not in z.namelist():fail('missing-picture');continue
                pics.append(digest(z.read(img)))
                ext=get(e,'p:spPr/a:xfrm/a:ext')
                if ext is not None and int(ext.get('cx'))*int(ext.get('cy'))>.8*W*H:warn('large-image-review',img)
            if find(slide,'p:cSld/p:bg//a:blip'):warn('picture-background')
            charts=[]
            for frame in find(slide,'.//p:graphicFrame'):
                ref=get(frame,'.//c:chart')
                if ref is None:continue
                name=get(frame,'.//p:cNvPr').get('name','')
                member=rels.get(attr(ref,'id'))
                if member in seen:fail('shared-chart',name)
                if member not in z.namelist():fail('missing-chart',name);continue
                seen.add(member)
                try:ch=chart(z,member,name,books,fail,warn,totals)
                except (KeyError,ValueError,TypeError,AttributeError,IndexError,BadZipFile,ET.XMLSyntaxError)as exc:fail('chart-read',member,exc);continue
                if ch:charts.append(ch);result['chartTypes'][ch['kind']]+=1
            if not (text or charts or tables or find(slide,'.//p:sp')):
                fail('image-only-slide' if pics else 'empty-slide')
            counts={'tables':len(tables),'charts':len(charts),'bullets':sum(markers.values()),'pictures':len(pics)}
            totals.update(counts)
            result['pages'].append(dict(page=n,part=part,characters=len(text),**counts))
            if source and len(source['slides'])>=n:
                p=source['slides'][n-1]
                if abs(W/H/(p['width']/p['height'])-1)>.0005:fail('canvas-aspect')
                specs=[];tabs=[]
                for item in p['items']:
                    if item['kind']=='table':tabs.append(item)
                    if item['kind']!='spec':continue
                    s=item['spec']
                    if item['role']=='chart':specs.append(s)
                    if item['role']=='table':tabs.append(s);specs.extend(a['spec']for a in s.get('charts',[])if 'spec' in a)
                compare_specs('html',tabs,specs,tables,charts,text,fail,totals)
                if isinstance(fullplan,dict) and n<=len(obj):
                    expected=Counter()
                    for item in p['items']:
                        if item['kind']=='text':
                            s=norm(RE_MARK.sub('',runs(item)))
                            if s:expected[s]+=1
                    native=shape_text(slide)
                    for s,q in (expected-native).items():
                        if s not in text:fail('html-text-missing',s[:80],q)
                        else:warn('check-reflow-or-repeated-text',s[:50],q)
            if obj is not None and n<=len(obj):
                pg=obj[n-1];rows=pg['items']
                if pg['page']!=n:fail('wrong-plan-order')
                compare_specs('plan',[q for q in rows if q['k']=='table'],[q['spec']for q in rows if q['k']=='chart'],tables,charts,text,fail,totals)
                wanted=Counter(t for q in rows if q['k']=='shape' and (t:=norm(runs(q))))
                native=shape_text(slide)
                if native!=wanted:fail('plan-text',list((wanted-native).items())[:2],list((native-wanted).items())[:2])
                wanted_markers=Counter(ch for q in rows for item in [q,*q.get('cells',[])]for ch in bullets_of(item))
                if markers!=wanted_markers:fail('plan-bullets',markers,wanted_markers)
                images=[q for q in rows if q['k']=='image']
                if len(images)!=len(pics):fail('plan-picture-count')
                hashes=Counter(q['sha256']for q in images if q.get('sha256'))
                if hashes-Counter(pics):fail('non-source-image')
                if len(images)>sum(hashes.values()):warn('check-original-art-hashes')
        n=0
        totals['workbooks']=len(books)
        if len(books)!=totals['charts']:fail('workbook-count')
        if {k for k in z.namelist()if k.startswith('ppt/embeddings/') and k.endswith('.xlsx')}!=books:fail('orphan-workbook')
        for name in z.namelist():
            if re.fullmatch('ppt/charts/[^/]+[.]xml',name)and name not in seen and local(parse(z.read(name)))=='chartSpace':fail('orphan-chart',name)
    result['ok']=not result['errors']
    return result

def report(args):
    if args.json.exists():raise FileExistsError('Use a new audit file: '+str(args.json))
    data=inspect(args.deck,args.job,args.plan)
    write_json(args.json,data)
    print(json_summary(data))
    return 0 if data['ok'] else 2

def json_summary(data):
    t=data['totals']
    return ('{slides} slides, {tables} tables, {charts} charts, {workbooks} workbooks, {bullets} native bullets. '.format(**t)
            +str(len(data['errors']))+' errors, '+str(len(data['warnings']))+' review notes.')

