"""PER evidence uses GPT viewport pixels and GPT's DOM range matcher."""
import tempfile
from pathlib import Path
from PIL import Image
from engine.gpt_checker_v33 import capture_browser_viewport

GEOMETRY_JS = r'''
const root=arguments[0];
let sc=root.parentElement;
while(sc&&!(sc.scrollHeight>sc.clientHeight+2&&/(auto|scroll)/.test(getComputedStyle(sc).overflowY)))sc=sc.parentElement;
const r=root.getBoundingClientRect(),s=sc?.getBoundingClientRect();
return {x:r.x,y:r.y,width:r.width,height:r.height,top:Math.max(0,s?.top||0),
 bottom:Math.min(innerHeight,s?.bottom||innerHeight),vw:innerWidth,vh:innerHeight,sc};
'''
def capture(driver,root,path):
    """Scroll/crop answer only; spool tiles to disk and compose in bounded segments."""
    path=Path(path);path.parent.mkdir(parents=True,exist_ok=True)
    old=driver.execute_script('const e=document.documentElement;const old=e.style.zoom;e.style.zoom="75%";return old')
    paths=[]
    try:
        with tempfile.TemporaryDirectory(prefix='per-capture-',dir=path.parent) as tmp:
            offset=0;tiles=[];width=None;total=0
            while True:
                g=driver.execute_script(GEOMETRY_JS,root)
                if offset>=g['height']-1:break
                driver.execute_script('const r=arguments[0].getBoundingClientRect();const sc=arguments[1];const d=r.top+arguments[2]-arguments[3];if(sc)sc.scrollTop+=d;else window.scrollBy(0,d)',root,g['sc'],offset,g['top'])
                g=driver.execute_script(GEOMETRY_JS,root)
                y=g['y']+offset
                height=min(g['height']-offset,g['bottom']-y)
                if y<g['top']-2 or height<1 or g['x']<0 or g['x']+g['width']>g['vw']+1:
                    raise RuntimeError(f'CAPTURE_INCOMPLETE: offset={offset}, geometry={g}')
                with capture_browser_viewport(driver) as frame:
                    sx=frame.width/g['vw'];sy=frame.height/g['vh']
                    crop=frame.crop((round(g['x']*sx),round(y*sy),round((g['x']+g['width'])*sx),round((y+height)*sy)))
                    width=crop.width if width is None else width
                    if crop.width!=width:raise RuntimeError('CAPTURE_INCOMPLETE: layout changed')
                    tile=Path(tmp)/f'{len(tiles)}.png';crop.save(tile);total+=crop.height;tiles.append(tile);crop.close()
                offset+=height
                if len(tiles)>250:raise RuntimeError('CAPTURE_INCOMPLETE: safety bound 250 tiles')
            # Bound a stitched image to 12k pixels high. Very long answers get numbered parts.
            group=[];h=0;part=0
            def flush(group,h,part):
                dest=path.with_name(f'{path.stem}_{part:02d}.png')
                with Image.new('RGB',(width,h),'white') as stitched:
                    pos=0
                    for tile in group:
                        with Image.open(tile) as im:stitched.paste(im,(0,pos));pos+=im.height
                    stitched.save(dest)
                paths.append(str(dest.resolve()))
            for tile in tiles:
                with Image.open(tile) as im:th=im.height
                if group and h+th>12000:part+=1;flush(group,h,part);group=[];h=0
                group.append(tile);h+=th
            if group:part+=1;flush(group,h,part)
            if not paths:raise RuntimeError('CAPTURE_INCOMPLETE: no pixels')
        return paths
    finally:
        driver.execute_script('document.documentElement.style.zoom=arguments[0]',old)
