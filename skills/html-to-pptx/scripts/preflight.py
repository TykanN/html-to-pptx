#!/usr/bin/env python3
"""Local PDF for preliminary inspection only. A LibreOffice PDF is never PowerPoint evidence."""
from pathlib import Path
import os,sys,subprocess,argparse,tempfile,shutil,platform
from xml.sax.saxutils import escape
sys.dont_write_bytecode=True
from runtime import resolve_tool, folder
def render(src,out,fonts):
    exe=resolve_tool('soffice')
    if not exe:raise ValueError('No local soffice. Skip this preliminary step and use PowerPoint.')
    src=src.resolve(strict=True);out=folder(out)
    with tempfile.TemporaryDirectory(prefix='native-preview-') as tmp:
        d=Path(tmp)
        env=os.environ.copy()
        found=[Path(f).expanduser() for f in fonts]
        if platform.system()=='Darwin':
            located=Path('/System/Library/Fonts')
            found.extend([located/'AppleSDGothicNeo.ttc',Path('/Library/Fonts/Arial Unicode.ttf')])
            found.extend(z for family in ('Arial','Tahoma','Verdana','Times New Roman') for z in (located/'Supplemental').glob(family+'*.ttf'))
        if found:
            target=d/'fonts';target.mkdir();(d/'cache').mkdir()
            for f in found:
                if f.is_file() and not (target/f.name).exists():(target/f.name).symlink_to(f.resolve())
            txt='''<?xml version="1.0"?>
<!DOCTYPE fontconfig SYSTEM "urn:fontconfig:fonts.dtd">
<fontconfig><dir>'''+escape(str(target))+'''</dir><cachedir>'''+escape(str(d/'cache'))+'''</cachedir>
<alias><family>sans-serif</family><prefer><family>Arial</family><family>Apple SD Gothic Neo</family></prefer></alias>
</fontconfig>'''
            (d/'fonts.conf').write_text(txt)
            env.update(FONTCONFIG_FILE=str(d/'fonts.conf'),SAL_FONTPATH_PRIVATE=str(target),FONTCONFIG_PATH=str(d),XDG_CACHE_HOME=str(d/'cache'))
        with (out/'preview.log').open('w')as log:
            subprocess.run([exe,'-env:UserInstallation='+(d/'profile').as_uri(),'--headless','--convert-to','pdf:impress_pdf_Export','--outdir',str(out),str(src)],env=env,check=True,timeout=300,stdout=log,stderr=subprocess.STDOUT)
        doc=out/(src.stem+'.pdf')
        if not doc.is_file():raise ValueError('PDF export failed. See '+str(out/'preview.log'))
        print('LibreOffice preview only:',doc)
if __name__=='__main__':
    p=argparse.ArgumentParser(description=__doc__);p.add_argument('deck',type=Path);p.add_argument('--out',type=Path,required=True);p.add_argument('--font',type=Path,action='append',default=[])
    a=p.parse_args();render(a.deck,a.out,a.font)

