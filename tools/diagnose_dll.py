from pathlib import Path
import pefile
root=Path('dist/Tool SEO Win v1842 GPT UI GG/_internal')
search=[root,root/'PySide6',root/'shiboken6',Path('C:/Windows/System32')]
cache={}
def pe(p):
    if p not in cache:
        obj=pefile.PE(str(p),fast_load=True)
        obj.parse_data_directories(directories=[pefile.DIRECTORY_ENTRY['IMAGE_DIRECTORY_ENTRY_EXPORT'],pefile.DIRECTORY_ENTRY['IMAGE_DIRECTORY_ENTRY_IMPORT']])
        cache[p]=obj
    return cache[p]
seen=set()
def scan(path):
    if path in seen:return
    seen.add(path)
    obj=pe(path)
    for entry in getattr(obj,'DIRECTORY_ENTRY_IMPORT',[]):
        name=entry.dll.decode()
        target=next((folder/name for folder in search if (folder/name).is_file()),None)
        if target is None:continue
        exports={e.name for e in getattr(getattr(pe(target),'DIRECTORY_ENTRY_EXPORT',None),'symbols',[])}
        missing=[i.name for i in entry.imports if i.name and i.name not in exports]
        if missing:print(str(path),'->',str(target),missing,flush=True)
        if root in target.parents:scan(target)
scan(root/'PySide6/QtCore.pyd')
print('Scanned',len(seen),'binaries',flush=True)
