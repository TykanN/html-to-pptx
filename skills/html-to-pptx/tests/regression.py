#!/usr/bin/env python3
"""Offline, isolated behavior checks. Does not open PowerPoint or touch user documents."""
import sys,argparse,json,re,os,subprocess,zipfile,shutil
from pathlib import Path
BASE=Path(__file__).resolve().parent
S=BASE.parent/'scripts'
sys.dont_write_bytecode=True
sys.path.insert(0,str(S))
from runtime import bootstrap,folder,read_json,write_json,digest,env
bootstrap()
from inspect_pptx import inspect
from plan import SYNC
from assets import xml
from office import find,get,sub,tag,xml as serialize
from html import escape
from pptx import Presentation
from unittest.mock import patch
def need(p,msg):
    if not p:raise AssertionError(msg)
def run(*args,code=0):
    command=[sys.executable,str(S/'deck.py'),*map(str,args)]
    pr=subprocess.run(command,capture_output=True,text=True,timeout=300,env=env())
    print(pr.stdout.strip(),flush=True)
    need(pr.returncode==code,pr.stderr[-1500:]or pr.stdout[-400:])
def fixture():
    # Structure fixtures exercise the native chart writer. They are not visual baselines.
    rows=['<!doctype html><meta charset="utf-8"><style>body{margin:0}.slide{width:900px;height:540px;background:white;position:relative}h1{position:absolute;top:16px;left:32px;margin:0;font:32px/44px Arial}.chart{position:absolute;left:100px;top:110px;width:650px;height:300px}</style>']
    for k,t in enumerate(SYNC):
        spec=dict(type=t,name=t+' test',series=[],cats=['일','이','삼'],max=12)
        for i in range(2 if 'stack' in t or t=='line' else 1):
            ser={'name':['A','B'][i],'vals':[1,3,5] if not i else [5,2,4],'color':['#2168AA','#32AE9C'][i],
                 'lab':{'pos':'ctr','fmt':'0','pts':{'1':{'dx':-2,'dy':2}}}}
            if t in ('scatter','bubble'):ser.update(xvals=[2,3,7])
            if t=='bubble':ser.update(sizes=[2,5,9])
            if t in ('pie','doughnut'):ser.update(pcolors=['#2168AA','#32AE9C','#F7B62A'])
            if t.endswith('100'):spec['max']=1
            spec['series'].append(ser)
        encoded=escape(json.dumps(spec,ensure_ascii=False),quote=True)
        rows.append('<section class="slide"><h1>'+t+'</h1><div class="chart" data-kind="chart" data-spec="'+encoded+'"></div></section>')
    return ''.join(rows)
def corrupt(deck,path):
    with zipfile.ZipFile(deck) as src,zipfile.ZipFile(path,'x',zipfile.ZIP_DEFLATED)as dst:
        changed=False
        for p in src.namelist():
            data=src.read(p)
            if re.fullmatch(r'ppt/charts/[^/]+\.xml',p):
                x=xml(data)
                if get(x,'.//c:bubbleChart')is not None:
                    sub(get(x,'.//c:bubbleChart'),'c:bubble3D',val=0)
                    get(x,'.//c:manualLayout/c:y').set('val','-0.000001')
                    get(x,'.//c:yVal/c:numRef/c:numCache/c:pt/c:v').text='500'
                    changed=True
                    data=serialize(x)
            if p=='ppt/slides/slide1.xml':
                x=xml(data);effect=get(x,'.//a:effectLst')
                sub(effect,'a:outerShdw')
                get(x,'.//a:t').text='• risky'
                data=serialize(x)
            dst.writestr(p,data)
        need(changed,'missing bubble case')
def test(root):
    capture=root/'capture';build=root/'build'
    run('capture',BASE/'sample.html','--out',capture,'--selector','.slide','--viewport','980x620')
    # Building a measured plan is Python-only. No agent, browser or Node on PATH.
    with patch.dict(os.environ, {'PATH':'', 'RUNTIME_NODE':'', 'HTML_PPTX_RUNTIME':''}):
        run('build',capture,'--out',build)
    with zipfile.ZipFile(build/'draft.pptx') as deck:
        props=xml(deck.read('docProps/app.xml'))
        need(props.findtext('{*}Slides')=='3', 'stale template slide count')
        need('docProps/thumbnail.jpeg' not in deck.namelist(),'stale template thumbnail')
        core=xml(deck.read('docProps/core.xml'))
        need(not core.findtext('{*}lastModifiedBy') and not core.findtext('{*}creator'),'inherited template identity')
    tally=read_json(build/'audit.json')['totals']
    for key,expected in dict(tables=1,charts=1,workbooks=1,bullets=5,slides=3,shadows=0,htmlCells=10).items():need(tally[key]==expected,key)
    spec=next(q['spec']for q in read_json(build/'plan.json')['slides'][1]['items']if q['k']=='chart')
    need(spec['plot']==[100,155,700,240] and round(spec['gap'])==33,'plot not fitted to actual CSS bars')
    before=digest(build/'draft.pptx')
    # Distinct note text checks actual slide identity through a move, insertion and deletion.
    source=Presentation(str(build/'draft.pptx'))
    for index,slide in enumerate(source.slides,1):
        slide.notes_slide.notes_text_frame.text=f'Fixture {index}'
    annotated=root/'annotated.pptx'
    source.save(str(annotated))
    annotated_hash=digest(annotated)
    merged=root/'recapture'
    run('capture',BASE/'sample.html','--out',merged,'--selector','.slide','--base',annotated,'--viewport','980x620',code=2)
    plan=read_json(merged/'plan.json')
    need([x['id']for x in plan['unresolved']]==['baseMap'],'existing slides require review')
    plan.update(baseMap=[3,None,1],unresolved=[])
    write_json(merged/'map.json',plan)
    run('build',merged,'--plan',merged/'map.json','--out',root/'remapped')
    need(digest(build/'draft.pptx')==before and digest(annotated)==annotated_hash,'base changed')
    mapped=Presentation(str(root/'remapped'/'draft.pptx'))
    notes=[s.notes_slide.notes_text_frame.text if s.has_notes_slide else None for s in mapped.slides]
    need(notes==['Fixture 3',None,'Fixture 1'],'notes no longer match retained slides')
    chart=root/'chart-fixture.html';chart.write_text(fixture(),encoding='utf8')
    run('capture',chart,'--selector','.slide','--viewport','900x540','--out',root/'charts')
    run('build',root/'charts','--out',root/'all')
    ok=read_json(root/'all'/'audit.json')
    need(ok['ok'] and ok['totals']['charts']==len(SYNC) and ok['totals']['workbooks']==len(SYNC),'chart count')
    corrupt(root/'all'/'draft.pptx',root/'broken.pptx')
    flaws={x['code']for x in inspect(root/'broken.pptx',root/'charts',root/'all'/'plan.json')['errors']}
    for flag in ['powerpoint-bubble3d','plot-outside-frame','shadow-or-effect','literal-bullet','cache-vs-xlsx','html-chart','plan-chart']:
        need(flag in flaws,'missed '+flag)
    print('Rejected altered deck:',', '.join(sorted(flaws)))
    bad=root/'missing.html';bad.write_text('<section class="slide" style="width:900px;height:540px"><img alt="missing" src="no-such-file.png"><h1>Example</h1></section>',encoding='utf8')
    run('capture',bad,'--out',root/'incomplete',code=2)
    run('build',root/'incomplete','--out',root/'refused',code=1)
    need(not (root/'refused'/'draft.pptx').exists(),'built with missing image')
    # The comparison must refuse HTML screenshots masquerading as a PowerPoint render.
    run('compare',capture,'--deck',build/'draft.pptx','--plan',build/'plan.json','--actual',capture/'reference','--out',root/'proof',code=2)
    run('verify',root/'proof',code=2)
    need(not (root/'proof'/'verified.json').exists(),'unexpected verified result')
    run('record',merged,'--build',root/'remapped','--out',root/'recipe')
    run('replay',root/'recipe','--html',BASE/'sample.html','--base',annotated,'--out',root/'replay')
    need(digest(root/'replay'/'reproduced.pptx')==digest(root/'remapped'/'draft.pptx'),'same-input reproduction changed')
    run('replay',root/'recipe','--html',chart,'--base',annotated,'--out',root/'invalid-replay',code=1)
    need(not (root/'invalid-replay').exists(),'cached layout reused for a changed source')
    print('Regression checks passed. No desktop PowerPoint verification was requested by this test.')
if __name__=='__main__':
    p=argparse.ArgumentParser(description=__doc__);p.add_argument('--out',type=Path,required=True)
    test(folder(p.parse_args().out))
