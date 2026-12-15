import ast,unittest
from pathlib import Path
from types import SimpleNamespace
from features.chatgpt_checker.overrides import install
class UploadOnlyTests(unittest.TestCase):
 def test_original_functions_preserved(self):
  root=Path(__file__).resolve().parents[1]
  def funcs(path):
   return {n.name:ast.dump(n,include_attributes=False) for n in ast.parse(path.read_text(encoding='utf-8')).body if isinstance(n,ast.FunctionDef)}
  old=funcs(root/'engine/gpt_checker_v33.py');new=funcs(root/'features/chatgpt_checker/engine.py')
  self.assertEqual([k for k in old if old[k]!=new[k]],['extract_reference_links_for_domains','main'])
 def test_install_does_not_replace_capture(self):
  capture=object();engine=SimpleNamespace(process_job=lambda *a:None,save_fullscreen_screenshot=capture)
  install(engine)
  self.assertIs(engine.save_fullscreen_screenshot,capture)
  with self.assertRaises(RuntimeError):engine.upload_image_to_imgbb(Path('unused.png'))
