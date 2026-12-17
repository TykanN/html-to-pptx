#!/usr/bin/env python3
"""Entry point for a private, repeatable HTML to PowerPoint job."""
import sys,os,subprocess,json,argparse,re,shutil,zipfile
from pathlib import Path
sys.dont_write_bytecode=True
from runtime import (bootstrap, HERE, node, browser_env, doctor, write_json, read_json,
                     digest, folder, child, resolve_tool, env)

def capture(args):
    from assets import recover
    src=args.html.resolve(strict=True)
    if not src.is_file():raise ValueError("Pass a local .html file.")
    base=args.base.resolve(strict=True) if args.base else None
    vw,vh=map(int,args.viewport.lower().split("x"))
    if not 64<=min(vw,vh)<=max(vw,vh)<=16384:raise ValueError("Select a realistic CSS viewport.")
    if args.asset_map and not base:raise ValueError("--asset-map requires --base.")
    root=folder(args.out);(root/"reference").mkdir()
    cfg=dict(src=str(src),root=str(root),base=str(base) if base else None,
             width=vw,height=vh,selector=args.selector,scale=args.scale,
             scripts=args.local_scripts,trim=args.tight,settle=args.settle,
             sha256=digest(src),baseSha256=digest(base) if base else None)
    write_json(root/'input.json',cfg)
    def visit():
        subprocess.run([node(),str(HERE/'capture.cjs'),str(root/'input.json')],check=True,
                       env=browser_env(),cwd=root,timeout=args.timeout)
        return read_json(root/'source.json')
    meta=visit()
    if meta['missing'] and base:
        items,ambig=recover(base,meta['missing'],root/'recovered',args.asset_map)
        write_json(root/'recovery.json',dict(recovered=items,unresolved=ambig))
        meta=visit()
    from plan import prepare
    plan=prepare(meta)
    write_json(root/'plan.json',plan)
    blockers=plan['unresolved']
    print(f"{len(meta['slides'])} slides. {len(blockers)} items need mapping or review. See {root/'plan.json'}")
    return 2 if blockers else 0

def author(args):
    from build import assemble
    return assemble(args)

def audit(args):
    from inspect_pptx import report
    return report(args)

def compare(args):
    from review import compare_all
    return compare_all(args)

def accept(args):
    from review import finalize
    return finalize(args)

def calibrate(args):
    from calibrate import calibrate
    return calibrate(args)

def record(args):
    from repeat_job import record
    return record(args)

def replay(args):
    from repeat_job import replay
    return replay(args)

def main():
    p=argparse.ArgumentParser(description=__doc__)
    group=p.add_subparsers(dest='command',required=True)
    group.add_parser('doctor',help='List available local tools').set_defaults(fn=lambda _:doctor())
    a=group.add_parser('capture',help='Measure local HTML and prepare one editable plan per slide')
    a.add_argument('html',type=Path);a.add_argument('--out',required=True,type=Path)
    a.add_argument('--base',type=Path,help='Supplied original PPTX for updates or missing artwork')
    a.add_argument('--asset-map',type=Path,help='JSON mapping missing relative image paths to verified ppt/media/ members')
    a.add_argument('--selector',help='CSS slide selector, e.g. section.s or .slide')
    a.add_argument('--viewport',default='1280x720',help='CSS viewport WIDTHxHEIGHT. Set for responsive input.')
    a.add_argument('--scale',type=int,default=2,choices=[1,2,3])
    a.add_argument('--local-scripts',action='store_true',help='Allow reviewed local HTML scripts in the offline document')
    a.add_argument('--tight',action='store_true',help='Remove only the browser page padding and slide margins of a fixed-size print layout')
    a.add_argument('--settle',type=int,default=0,help='Extra milliseconds after fonts and images load')
    a.add_argument('--timeout',type=int,default=300);a.set_defaults(fn=capture)
    b=group.add_parser('build',help='Build a native draft from a measured and reconciled plan')
    b.add_argument('job',type=Path);b.add_argument('--plan',type=Path)
    b.add_argument('--out',required=True,type=Path,help='New directory for the draft and build evidence')
    b.add_argument('--base',type=Path,help='Supplied deck, if different from the captured location')
    b.set_defaults(fn=author)
    c=group.add_parser('audit',help='Check OPC relations, native objects, data and PowerPoint hazards')
    c.add_argument('deck',type=Path);c.add_argument('--job',type=Path,help='Capture directory with source.json')
    c.add_argument('--plan',type=Path,help='If available, require exact object counts, data, text and structure')
    c.add_argument('--json',type=Path,required=True);c.set_defaults(fn=audit)
    d=group.add_parser('compare',help='Compare every page of a real export with the HTML reference')
    d.add_argument('job',type=Path);d.add_argument('--deck',type=Path,required=True)
    d.add_argument('--actual',required=True,type=Path,help='PowerPoint slide-only PDF or a numbered folder of PNGs')
    d.add_argument('--previous',type=Path,help='Optional prior PDF or numbered PNGs. Provide a map if pages moved.')
    d.add_argument('--previous-map',type=Path,help='JSON array of previous page numbers in current order, null for insertions, or a plan with baseMap')
    d.add_argument('--previous-crop',help='Different margins for the earlier render, if required')
    d.add_argument('--plan',type=Path);d.add_argument('--out',type=Path,required=True)
    d.add_argument('--crop',help='Explicit white margins left,top,right,bottom from the PDF CropBox in points or PNG in pixels',default='none')
    d.add_argument('--renderer',choices=['powerpoint','other'],default='other')
    d.add_argument('--version',help='Observed application, platform and version')
    d.add_argument('--open-result',choices=['clean','repaired','unknown'],default='unknown')
    d.add_argument('--focus',type=Path,help='JSON assigning 1-based page numbers to [x,y,width,height] in CSS px')
    d.set_defaults(fn=compare)
    f=group.add_parser('verify',help='Recheck evidence and all per-page review decisions before handoff')
    f.add_argument('review',type=Path)
    f.set_defaults(fn=accept)
    cal=group.add_parser('calibrate',help='Measure DOM vs export text shifts. Never changes the reviewed file.')
    cal.add_argument('review',type=Path);cal.add_argument('--out',type=Path,required=True)
    cal.add_argument('--radius',type=float,default=6,help='Local search radius in CSS pixels')
    cal.add_argument('--apply',action='store_true',help='Also emit a separate candidate plan with reliable offsets')
    cal.set_defaults(fn=calibrate)
    g=group.add_parser('record',help='Record the exact-input recipe for one general build')
    g.add_argument('job',type=Path);g.add_argument('--build',type=Path,required=True)
    g.add_argument('--review',type=Path,help='Verify the matching PowerPoint review before storing its status')
    g.add_argument('--out',type=Path,required=True);g.set_defaults(fn=record)
    h=group.add_parser('replay',help='Rebuild only from identical source documents and measurements')
    h.add_argument('recipe',type=Path);h.add_argument('--html',type=Path,required=True)
    h.add_argument('--base',type=Path);h.add_argument('--out',type=Path,required=True)
    h.add_argument('--local-scripts',action='store_true')
    h.set_defaults(fn=replay)
    args=p.parse_args()
    return args.fn(args)
if __name__=='__main__':
    bootstrap()
    try:sys.exit(main() or 0)
    except (ValueError,FileNotFoundError,FileExistsError,PermissionError,KeyError,zipfile.BadZipFile,subprocess.SubprocessError,ImportError) as ex:
        sys.exit("html-to-pptx: "+str(ex))

