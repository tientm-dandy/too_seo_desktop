"""Windows regression runner: existing tests unchanged; explicit platform skips."""
import contextlib,json,os,sys,unittest,tempfile
from pathlib import Path
root=Path(__file__).resolve().parents[1];sys.path.insert(0,str(root));os.chdir(root)
scratch=root/'.test_tmp';scratch.mkdir(exist_ok=True);tempfile.tempdir=str(scratch)
suite=unittest.defaultTestLoader.discover('tests')
def walk(s):
 for test in s:
  if isinstance(test,unittest.TestSuite):yield from walk(test)
  else:yield test
for test in walk(suite):
 if os.name=='nt' and '.MacShortcutTests.' in test.id():
  test.__class__.__unittest_skip__=True;test.__class__.__unittest_skip_why__='macOS symlink behavior not applicable to Windows'
with (root/'verification/per-regression.log').open('w',encoding='utf-8') as f,contextlib.redirect_stdout(f),contextlib.redirect_stderr(f):
 result=unittest.TextTestRunner(stream=f,verbosity=2).run(suite)
summary=dict(tests=result.testsRun,passed=result.testsRun-len(result.failures)-len(result.errors)-len(result.skipped),failures=len(result.failures),errors=len(result.errors),skipped=len(result.skipped))
(root/'verification/per-regression.json').write_text(json.dumps(summary,indent=2),encoding='utf-8');print(summary)
raise SystemExit(not result.wasSuccessful())
