"""New runtime controls: repeated independent checks, ImgBB URL choice, overview and clock toggle.

Tests avoid live accounts and never claim Chrome + Windows verified. No requests sent.
"""
import contextlib
import io
import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch, Mock
from types import SimpleNamespace
from PIL import Image, ImageDraw
from openpyxl import Workbook, load_workbook
from features.gemini_grok_checker import engine, gpt_style_capture


def make_image(path):
    image = Image.new('RGB', (640,480), 'white')
    ImageDraw.Draw(image).rectangle((30,20,130,90),outline='red',width=6)
    image.save(path)
    image.close()
    return str(path)


class RepeatedCheckTests(unittest.TestCase):
    def test_expansion_stable_keys_and_provider_order(self):
        with tempfile.TemporaryDirectory() as d:
            path = Path(d)/'prompts.xlsx'
            wb=Workbook();wb.active.append(['Prompt']);wb.active.append(['Q1']);wb.active.append(['Q2']);wb.save(path)
            jobs=engine.load_jobs(path,'',2,1,2,['gemini','grok'],['MB'],checks_per_prompt=3)
            self.assertEqual(len(jobs),12)
            self.assertEqual(len({j.key for j in jobs}),12)
            self.assertEqual([(j.excel_row,j.check_index,j.provider) for j in jobs[:6]],
                             [(2,1,'gemini'),(2,1,'grok'),(2,2,'gemini'),(2,2,'grok'),(2,3,'gemini'),(2,3,'grok')])
            for invalid in (0,101):
                with self.assertRaises(ValueError):
                    engine.load_jobs(path,'',2,1,2,['gemini'],['MB'],checks_per_prompt=invalid)

    def test_summary_all_checks_side_by_side_and_resume(self):
        with tempfile.TemporaryDirectory() as d:
            path=Path(d)/'out.xlsx'
            jobs=[engine.Job(2,'P',('MB',),p,c) for c in (1,2,3) for p in ('gemini','grok')]
            out=engine.ExcelCheckpoint(path,jobs)
            for job in jobs:
                out.update(job,profile='AI User 01',status='Xuất hiện' if job.provider=='gemini' else 'Không xuất hiện',
                           count=job.check_index if job.provider=='gemini' else 0,
                           images=[make_image(Path(d)/'image.png')],capture_status='Đã xác minh')
            wb=load_workbook(path)
            self.assertEqual(wb['Results'].max_row,7)
            self.assertEqual(wb['Tong_hop'].max_row,2)
            self.assertEqual(wb['Tong_hop']['D2'].value.count('Xuất hiện'),3)
            self.assertEqual(wb['Tong_hop']['G2'].value.count('Không xuất hiện'),3)
            self.assertIn('3. Xuất hiện',wb['Tong_hop']['D2'].value)
            self.assertEqual([wb['Results'].cell(row,21).value for row in range(2,8)],[1,1,2,2,3,3])
            wb.close()
            resumed=engine.ExcelCheckpoint(path,jobs,resume=True)
            self.assertEqual(len(resumed.pending()),0)
            resumed.book.close()
            bad=list(jobs)
            bad[-1]=engine.Job(2,'P',('MB',),'grok',4)
            with self.assertRaises(ValueError):
                engine.ExcelCheckpoint(path,bad,resume=True)

    def test_actual_worker_3_checks_and_quota_failover(self):
        from argparse import Namespace
        with tempfile.TemporaryDirectory() as d:
            base=Path(d)
            source=base/'prompts.xlsx';dest=base/'results.xlsx'
            wb=Workbook();wb.active.append(['Prompt']);wb.active.append(['Câu hỏi kiểm tra']);wb.save(source)
            picture=make_image(base/'evidence.png')
            args=Namespace(input=str(source),output=str(dest),profile_root=str(base/'profiles'),
                sheet='',start_row=2,prompt_col=1,keyword_col=2,keyword_value=['MB'],
                providers='gemini,grok',profiles='1,2',tabs=2,stop_file='',resume=False,
                checks_per_prompt=3,link_type='direct',upload_overview=False,no_clock_box=True)
            calls=[]
            class Driver:
                def quit(self): pass
            def batch(driver,jobs,profile,out,*_args):
                calls.append((jobs[0].provider,profile.number,[j.check_index for j in jobs]))
                hit_quota=False
                for j in jobs:
                    if j.provider=='gemini' and profile.number==1 and j.check_index==2:
                        out.update(j,profile=profile.name,status=engine.QUOTA_STATUS)
                        hit_quota=True
                    else:
                        out.update(j,profile=profile.name,status='Xuất hiện',count=j.check_index,
                            images=[picture],capture_status='Đã xác minh')
                return hit_quota
            with patch.object(engine,'make_driver',return_value=Driver()), \
                 patch.object(engine,'run_batch',side_effect=batch),contextlib.redirect_stdout(io.StringIO()):
                self.assertEqual(engine.run_checks(args),0)
            self.assertEqual(calls,[('gemini',1,[1,2]),('gemini',2,[2,3]),
                                    ('grok',1,[1,2]),('grok',1,[3])])
            book=load_workbook(dest)
            self.assertEqual(book['Results'].max_row,7)
            self.assertEqual(book['Tong_hop'].max_row,2)
            self.assertEqual(book['Tong_hop']['D2'].value.count('Xuất hiện'),3)
            self.assertEqual(book['Tong_hop']['G2'].value.count('Xuất hiện'),3)
            self.assertEqual(book['Results'].cell(4,6).value,'AI User 02')
            book.close()
            # Resuming must not send a single already-confirmed check again.
            args.resume=True
            with patch.object(engine,'make_driver') as driver,patch.object(engine,'run_batch') as dispatch,contextlib.redirect_stdout(io.StringIO()):
                self.assertEqual(engine.run_checks(args),0)
            dispatch.assert_not_called();driver.assert_not_called()

    def test_parser_options_and_defaults(self):
        parser=engine.make_parser()
        args=parser.parse_args(['--checks-per-prompt','10','--tabs','7','--link-type','viewer',
                                '--upload-overview','--no-clock-box'])
        self.assertEqual((args.checks_per_prompt,args.tabs,args.link_type),(10,7,'viewer'))
        self.assertTrue(args.upload_overview)
        self.assertTrue(args.no_clock_box)
        self.assertEqual(parser.parse_args([]).checks_per_prompt,1) # legacy CLI

    def test_imgbb_url_type_only_selected_field(self):
        with tempfile.TemporaryDirectory() as d:
            path=Path(d)/'pic.png';make_image(path)
            response=Mock()
            response.json.return_value={'success':True,'data':{'url':'https://i.ibb.co/p.png','url_viewer':'https://ibb.co/abc'}}
            with patch('requests.post',return_value=response):
                engine.configure_runtime(link_type='viewer')
                self.assertEqual(engine.upload_imgbb(str(path),'test'), 'https://ibb.co/abc')
                engine.configure_runtime(link_type='direct')
                self.assertEqual(engine.upload_imgbb(str(path),'test'), 'https://i.ibb.co/p.png')
            engine.configure_runtime()

    def test_overview_multiple_providers_pagination_resume(self):
        with tempfile.TemporaryDirectory() as d:
            target=Path(d)/'out.xlsx';im=make_image(Path(d)/'verified.png')
            jobs=[engine.Job(2+i,'Prompt',('MB',),'gemini',1) for i in range(21)]
            jobs += [engine.Job(2,'Prompt',('MB',),'grok',1)]
            out=engine.ExcelCheckpoint(target,jobs)
            for job in jobs:
                out.update(job,profile='AI User 01',status='Xuất hiện',count=1,
                           images=[im],capture_status='Đã xác minh')
            with patch.object(engine,'upload_imgbb',side_effect=['https://ibb.co/1','https://ibb.co/2','https://ibb.co/3']) as up,contextlib.redirect_stdout(io.StringIO()):
                records=engine.create_and_save_overviews(out,'KEY',upload=True)
            self.assertEqual([r['n'] for r in records],[20,1,1])
            self.assertEqual(up.call_count,3)
            self.assertEqual([r['remote'] for r in records],['https://ibb.co/1','https://ibb.co/2','https://ibb.co/3'])
            for r in records:
                self.assertTrue(Path(r['path']).is_file())
                with Image.open(r['path']) as img:
                    self.assertTrue(img.width>=560)
            wb=load_workbook(target)
            self.assertEqual(wb['Overview'].max_row,4)
            self.assertEqual(wb['Overview']['E2'].value,'https://ibb.co/1')
            wb.close()
            resumed=engine.ExcelCheckpoint(target,jobs,resume=True)
            with contextlib.redirect_stdout(io.StringIO()):
                engine.create_and_save_overviews(resumed,'',upload=True)
            wb=load_workbook(target)
            self.assertEqual(wb['Overview'].max_row,4)
            self.assertIn('Chưa cấu hình',wb['Overview']['F2'].value)
            wb.close()

    def test_no_api_key_no_upload_no_fake_image(self):
        with tempfile.TemporaryDirectory() as d:
            out=engine.ExcelCheckpoint(Path(d)/'out.xlsx',[engine.Job(2,'P',('MB',),'gemini')])
            out.update(out.jobs[0],profile='AI User 01',status='Xuất hiện',count=1,
                       images=[str(Path(d)/'missing.png')],capture_status='Đã xác minh')
            with patch.object(engine,'upload_imgbb') as up:
                self.assertEqual(engine.create_and_save_overviews(out,'',upload=True),[])
            up.assert_not_called()


class WindowsCaptureToggleTests(unittest.TestCase):
    def test_red_clock_box_is_optional_and_no_fabricated_date(self):
        from unittest.mock import MagicMock
        import sys
        # Exercise real stitching controller with synthetic pixels; win32 calls are
        # stubbed, real Windows desktop is intentionally not accessed.
        bar=lambda *_a,**_k: Image.new('RGB',(200,20),'blue')
        viewport=lambda *_a,**_k: Image.new('RGB',(200,100),'white')
        taskbar=lambda: (Image.new('RGB',(200,40),'black'),(130,10,180,30))
        def clock_box(image,clock_rect=None):
            img=image.copy();ImageDraw.Draw(img).rectangle(clock_rect,outline='red',width=3)
            return img
        def stitch(a,b):
            out=Image.new('RGB',(a.width,a.height+b.height),'white')
            out.paste(a,(0,0));out.paste(b,(0,a.height))
            return out
        fake=SimpleNamespace(capture_real_chrome_url_bar=bar,capture_browser_viewport=viewport,
             capture_windows_taskbar_with_clock=taskbar,draw_taskbar_clock_box=clock_box,
             compose_full_chrome_and_taskbar=stitch)
        with patch.dict(sys.modules,{'engine.gpt_checker_v33':fake}),patch.object(gpt_style_capture,'os',SimpleNamespace(name='nt')):
            plain,flag=gpt_style_capture.capture_gpt_style(object(),draw_clock_box=False)
            red,boxflag=gpt_style_capture.capture_gpt_style(object(),draw_clock_box=True)
        try:
            self.assertEqual(plain.getpixel((131,130)),(0,0,0))
            self.assertEqual(red.getpixel((131,130)),(255,0,0))
            self.assertIn('NO_BOX',flag)
            self.assertTrue(boxflag.endswith('CLOCK'))
        finally:
            plain.close();red.close()

if __name__=='__main__': unittest.main()
