"""Explicitly opt-in: one short prompt per provider on an existing AI User."""
import os
import sys
from pathlib import Path
sys.path.insert(0,str(Path(__file__).resolve().parents[1]))
from openpyxl import Workbook
from core.settings_store import SettingsStore
from features.gemini_grok_checker import engine
from features.gemini_grok_checker.profiles import default_profile_root

if __name__=='__main__':
    from app import _configure_worker_stdio
    folder=Path('verification/live_smoke').resolve();folder.mkdir(parents=True,exist_ok=True)
    os.environ['GPT_TOOL_WORKER_LOG_FILE']=str(folder/'live.log')
    _configure_worker_stdio()
    root=Path(str(SettingsStore().value('ggs_profile_root',str(default_profile_root()))))
    if not (root/'User_01').is_dir():raise SystemExit('AI User 01 chưa tồn tại; không tự tạo profile')
    source=folder/'input.xlsx'
    book=Workbook();book.active.append(['Prompt','Keyword'])
    book.active.append(['Chỉ trả lời đúng một câu sau, không thêm giải thích: ToolSEO kiểm thử thành công.', 'ToolSEO'])
    book.save(source)
    raise SystemExit(engine.main(['--input',str(source),'--output',str(folder/'results.xlsx'),
       '--profiles','1','--profile-root',str(root),'--tabs','1','--providers','gemini']))
