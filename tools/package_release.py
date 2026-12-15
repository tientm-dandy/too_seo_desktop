"""Allowlisted complete source + Windows runtime ZIP; excludes user/session data."""
import hashlib
import json
from pathlib import Path
from zipfile import ZipFile,ZIP_DEFLATED

root=Path(__file__).resolve().parents[1]
out=root/'release';out.mkdir(exist_ok=True)
name='ToolSEO_Windows_v18_4_2_FIXED_GEMINI_GROK_FULL'
folders=('assets','samples','core','engine','features','ui','chrome_mb_http_helper','tests')
files=[]
for folder in folders:
    files += [p for p in (root/folder).rglob('*') if p.is_file() and '__pycache__' not in p.parts
              and p.suffix not in ('.pyc','.log') and p.name!='tmp.xlsx']
files += [p for p in root.iterdir() if p.is_file() and p.suffix in ('.py','.bat','.ps1','.spec','.md','.txt')]
files += [root/'tools'/n for n in ('run_tests.py','live_smoke.py','verify_frozen.py','package_release.py')]
files += [p for p in (root/'dist/Tool SEO Win v1842 GPT UI GG').rglob('*') if p.is_file()]
files += [root/'verification/test-results.json',root/'verification/frozen/results.json']
files=sorted(set(files),key=lambda p:p.relative_to(root).as_posix())
for p in files:
    if not p.is_file():raise FileNotFoundError(p)
    if p.suffix in ('.icns','.command') or p.name=='mac_capture.py':raise ValueError(f'Platform artifact: {p}')
manifest={str(p.relative_to(root)).replace('\\','/'):hashlib.sha256(p.read_bytes()).hexdigest() for p in files}
(root/'RELEASE_MANIFEST.json').write_text(json.dumps(manifest,indent=2,ensure_ascii=False),encoding='utf-8')
files.append(root/'RELEASE_MANIFEST.json')
zip_path=out/(name+'.zip')
with ZipFile(zip_path,'w',ZIP_DEFLATED,compresslevel=6) as archive:
    for p in files:archive.write(p,name+'/'+p.relative_to(root).as_posix())
with ZipFile(zip_path) as archive:
    invalid=archive.testzip()
    if invalid:raise RuntimeError(f'ZIP CRC failed: {invalid}')
    assert len(archive.namelist())==len(files)
sha=hashlib.sha256(zip_path.read_bytes()).hexdigest()
(out/(name+'.sha256.txt')).write_text(sha+'  '+zip_path.name+'\n',encoding='ascii')
print(json.dumps({'zip':str(zip_path),'files':len(files),'bytes':zip_path.stat().st_size,'sha256':sha}))
