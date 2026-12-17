"""Save and replay one project without distributing its source documents."""
from argparse import Namespace
from pathlib import Path
import json,platform,sys,shutil,subprocess
sys.dont_write_bytecode=True
from runtime import read_json,write_json,child,folder,digest,HERE,env,node
from inspect_pptx import inspect
from stabilize import pin,restore

def need(ok,why):
    if not ok:raise ValueError(why)
def signature(data):
    return digest(json.dumps(data,ensure_ascii=False,sort_keys=True,separators=(',',':'),allow_nan=False).encode('utf-8'))
def engine():
    names=('assets.py','browser.cjs','capture.cjs','plan.py','build.py','stage.mjs','office.py','chart.py')
    return {n:digest(HERE/n)for n in names}
def record(args):
    job=args.job.resolve();draft=args.build.resolve()
    cfg=read_json(job/'input.json');meta=read_json(job/'source.json')
    plan=read_json(draft/'plan.json');deck=draft/'draft.pptx'
    need(isinstance(plan,dict)and plan.get('version')==1,'This command takes a general build directory. Preserve any custom project adapter separately.')
    need(cfg['sha256']==meta['html']==plan['source'] and cfg['baseSha256']==meta['base'],'Input fingerprint mismatch.')
    need(digest(cfg['src'])==meta['html'],'HTML was changed or moved.')
    if meta['base']:need(digest(cfg['base'])==meta['base'],'Original deck was changed or moved.')
    audit=inspect(deck,job,draft/'plan.json')
    need(audit['ok'],'Resolve structural findings first.')
    status={'level':'structure-only','notes':len(audit['warnings'])}
    if args.review:
        from review import finalize
        if finalize(Namespace(review=args.review)):raise ValueError('Review is incomplete.')
        e=read_json(args.review/'evidence.json')
        need(e['deckSha256']==digest(deck) and e['sourceSha256']==digest(job/'source.json')and e['planSha256']==digest(draft/'plan.json'),'Review belongs to a different build.')
        status={'level':'powerpoint-reviewed','evidence':read_json(args.review/'verified.json')}
    out=folder(args.out);recovered={}
    if (job/'recovery.json').is_file():
        recovered={q['file']:q['part'] for q in read_json(job/'recovery.json')['recovered']}
    for rel,sha in meta['inputs'].items():
        base=job/'recovered' if rel in recovered else Path(cfg['src']).parent
        need(digest(child(base,rel))==sha,'Asset changed before recording: '+rel)
    extra=set()
    for pg in plan['slides']:
        for obj in pg['items']:
            if obj['k']!='image':continue
            f=child(job,obj['im'])
            need(f.parent==job/'art' and f.stem==obj['sha256']==digest(f),'Untracked source picture')
            if f.stem not in meta['inputs'].values():
                # A reviewed original crop may be separate from the raw HTML assets.
                (out/'art').mkdir(exist_ok=True)
                if f.name not in extra:shutil.copyfile(f,out/'art'/f.name);extra.add(f.name)
    recipe=dict(version=1,verification=status,source=meta['html'],base=meta['base'],dependencies=meta['inputs'],
                measurements=signature(meta),browser=meta['browser'],python=platform.python_version(),
                node=subprocess.check_output([node(),'-v'],env=env(),text=True).strip(),
                engine=engine(),plan=signature(plan),extracted=sorted(extra),recovery=recovered,
                settings={k:cfg[k]for k in ('width','height','scale','scripts','trim','settle')},
                selector=meta['selector'],package=pin(deck.read_bytes()))
    write_json(out/'plan.json',plan);write_json(out/'recipe.json',recipe)
    print(status['level'],recipe['package']['hash'],out)
    return 0

def replay(args):
    from deck import capture
    from build import assemble
    src=args.html.resolve(strict=True);base=args.base.resolve(strict=True) if args.base else None
    r=args.recipe.resolve();recipe=read_json(r/'recipe.json');plan=read_json(r/'plan.json')
    need(recipe['version']==1,'Unsupported recipe')
    need(digest(src)==recipe['source'] and (digest(base) if base else None)==recipe['base'],'Input has changed. Create a new capture and reconcile the new HTML.')
    need(signature(plan)==recipe['plan'],'The archived native plan changed.')
    settings=recipe['settings']
    need(not settings['scripts'] or args.local_scripts,'This input ran local scripts. Review them first, then specify --local-scripts.')
    for rel,sha in recipe['dependencies'].items():
        path=child(src.parent,rel)
        if rel in recipe['recovery'] and not path.exists():continue
        need(path.is_file()and digest(path)==sha,'Missing or changed asset: '+rel)
    if engine()!=recipe['engine']:print('Conversion code version changed. Requiring identical measurements and exact output bytes.')
    out=folder(args.out);job=out/'source';mapfile=None
    if recipe['recovery']:
        mapfile=out/'media.json';write_json(mapfile,recipe['recovery'])
    # Capture may report known layout ambiguities. Only an identical inventory can
    # reuse the reviewed solutions, and missing input files still block the build.
    capture(Namespace(html=src,base=base,out=job,selector=recipe['selector'],asset_map=mapfile,timeout=600,
                      viewport=f"{settings['width']}x{settings['height']}",scale=settings['scale'],local_scripts=settings['scripts'],
                      tight=settings['trim'],settle=settings['settle']))
    need(signature(read_json(job/'source.json'))==recipe['measurements'],'Chrome, fonts, measured layout or assets differ. Review in a new job.')
    for name in recipe['extracted']:
        f=child(r/'art',name);to=child(job/'art',name)
        need(f.parent==r/'art' and f.stem==digest(f),'Stored artwork mismatch')
        if not to.exists():shutil.copyfile(f,to)
        need(digest(to)==f.stem,'Conflicting image file.')
    code=assemble(Namespace(job=job,plan=r/'plan.json',out=out/'candidate',base=base))
    need(code==0,'The new candidate failed the native audit.')
    approved=recipe['package'];target=out/'reproduced.pptx'
    restore(out/'candidate'/'draft.pptx',target,approved,approved['hash'])
    write_json(out/'reproduction.json',dict(sha256=digest(target),baseline=recipe['verification'],
               measurements=recipe['measurements'],newPowerPointExport=False))
    print('Byte-identical to',recipe['verification']['level'],'baseline',digest(target))
    print('This run did not launch PowerPoint.')
    return 0
