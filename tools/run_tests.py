"""Repeatable offline suite; opt into real Chrome LOCAL fixtures with --chrome."""
import contextlib
import json
import os
import sys
import tempfile
import unittest
from pathlib import Path

root=Path(__file__).resolve().parents[1]
os.chdir(root);sys.path.insert(0,str(root))
folder=root/'verification';folder.mkdir(exist_ok=True)
scratch=root/'.test_tmp';scratch.mkdir(exist_ok=True)
tempfile.tempdir=str(scratch)
if '--chrome' in sys.argv:os.environ['TOOLSEO_CHROME_TESTS']='1'
suite=unittest.defaultTestLoader.discover(str(root/'tests'))
with (folder/'test-results.log').open('w',encoding='utf-8') as stream,contextlib.redirect_stdout(stream),contextlib.redirect_stderr(stream):
    result=unittest.TextTestRunner(stream=stream,verbosity=2).run(suite)
summary={'tests':result.testsRun,'passed':result.testsRun-len(result.failures)-len(result.errors)-len(result.skipped),
         'failures':len(result.failures),'errors':len(result.errors),'skipped':len(result.skipped)}
(folder/'test-results.json').write_text(json.dumps(summary,indent=2),encoding='utf-8')
print(json.dumps(summary))
raise SystemExit(0 if result.wasSuccessful() else 1)
