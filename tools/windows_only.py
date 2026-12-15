"""Remove unreachable platform branches, preserving Windows statements verbatim."""
import ast
from pathlib import Path

for folder in ('core','engine','features'):
    for path in Path(folder).rglob('*.py'):
        if path.name=='mac_capture.py':
            continue
        source=path.read_text(encoding='utf-8-sig')
        tree=ast.parse(source)
        edits=[]
        lines=source.splitlines(keepends=True)
        for node in ast.walk(tree):
            if not isinstance(node,ast.If):continue
            condition=ast.get_source_segment(source,node.test) or ''
            if 'platform' not in condition or '"darwin"' not in condition:continue
            # All existing branches are positive equality tests.
            assert isinstance(node.test,ast.Compare) and isinstance(node.test.ops[0],ast.Eq),condition
            if node.orelse:
                first=node.orelse[0]
                if isinstance(first,ast.If) and lines[first.lineno-1].lstrip().startswith('elif '):
                    replacement=''.join(lines[first.lineno-1:node.end_lineno])
                    replacement=replacement.replace('elif ','if ',1)
                else:
                    replacement=''.join(line[:node.col_offset]+line[node.col_offset+4:] if line.strip() else line
                                        for line in lines[first.lineno-1:node.end_lineno])
            else:replacement=''
            edits.append((node.lineno-1,node.end_lineno,replacement))
        for start,end,replacement in sorted(edits,reverse=True):
            lines[start:end]=[replacement]
        updated=''.join(lines).replace('Windows hoặc macOS','Windows')
        updated=updated.replace('on macOS.', 'on Windows.').replace('frozen .app','frozen EXE')
        updated=updated.replace('Path.home() / ".local" / "share"','Path.home() / "AppData" / "Local"')
        updated='\n'.join(line for line in updated.split('\n') if not any(x in line for x in (
            '# macOS window screenshot', '# On Mac the evidence', '# never allow a saved Windows setting')))
        ast.parse(updated)
        if source!=updated:path.write_text(updated,encoding='utf-8')

p=Path('app.py')
s=p.read_text(encoding='utf-8').replace('assets/cat_icon.icns','assets/cat_icon.ico').replace('new .app','new Windows EXE')
s=s.replace('    from PySide6 import QtCore, QtGui, QtWidgets','    _configure_worker_stdio()\n    from PySide6 import QtCore, QtGui, QtWidgets')
p.write_text(s,encoding='utf-8')

for name in ('BUILD_WINDOWS_APP.bat','INSTALL_WINDOWS_APP.ps1','ToolSEO_Windows_v184_Selenium_GG.spec',
             'QUICK_START_WINDOWS.txt','README_WINDOWS_SELENIUM_MULTI_PROFILE.md','QUICK_START_GPT_STYLE_UI.md'):
    p=Path(name);s=p.read_text(encoding='utf-8')
    s=s.replace('v18.4.1','v18.4.2').replace('v1841','v1842')
    if name=='BUILD_WINDOWS_APP.bat':
        s=s.replace('setlocal EnableExtensions','setlocal EnableExtensions\nset "PYTHONUTF8=1"\nset "PYTHONIOENCODING=utf-8"')
        s=s.replace('start "" "dist', 'if not defined TOOLSEO_NONINTERACTIVE start "" "dist')
        s=s.replace('\npause','\nif not defined TOOLSEO_NONINTERACTIVE pause')
    if name.endswith('.spec'):
        s=s.replace("keyring_hidden =", "selenium_datas = [(src,dst) for src,dst in selenium_datas if not any(part in str(src).replace('\\\\','/').split('/') for part in ('macos','linux-x86_64','linux-arm64'))]\nkeyring_hidden =")
    p.write_text(s,encoding='utf-8')
p=Path('RUN_TOOL_SEO_WINDOWS.bat')
s=p.read_text(encoding='utf-8').replace('@echo off','@echo off\nsetlocal\nset "PYTHONUTF8=1"\nset "PYTHONIOENCODING=utf-8"')
p.write_text(s,encoding='utf-8')
