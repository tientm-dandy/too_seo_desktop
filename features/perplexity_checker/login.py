"""Manual Chrome onboarding, same dedicated AI profile/lock flow as Gemini."""
import subprocess,time
from features.gemini_grok_checker.profiles import get_profile,profile_lock
from features.gemini_grok_checker.engine import find_chrome_binary
from .adapter import URL

def login_profile(args):
    if not args.finish_file:raise ValueError('Missing --finish-file')
    profile=get_profile(args.profile_root,args.login_user)
    args.finish_file.unlink(missing_ok=True)
    with profile_lock(profile):
        proc=subprocess.Popen([str(find_chrome_binary()),f'--user-data-dir={profile.path}',
            '--profile-directory=Default','--no-first-run','--new-window',URL])
        print(f'{profile.name}: đăng nhập Perplexity thủ công, đóng toàn bộ cửa sổ Chrome của user này rồi bấm Đã đóng Chrome — Lưu phiên.',flush=True)
        while not args.finish_file.exists():time.sleep(.5)
        for _ in range(120):
            if proc.poll() is not None:break
            time.sleep(.5)
        if proc.poll() is None:raise RuntimeError('Chrome còn mở; hãy đóng Chrome của AI User. Tool không tự kill Chrome.')
        print('Đã đóng Chrome; phiên được Chrome lưu trong profile. Khi chạy sẽ kiểm tra lại trạng thái đăng nhập.',flush=True)
    return 0
