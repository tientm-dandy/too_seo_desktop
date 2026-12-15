import contextlib
import io
import tempfile
import unittest
from pathlib import Path
from types import SimpleNamespace
from unittest.mock import Mock, patch
from openpyxl import Workbook, load_workbook
from features.gemini_grok_checker import engine as gg
from features.perplexity_checker import gemini_flow as per


class MultiUserReviewTests(unittest.TestCase):
    def test_gemini_resume_transfers_all_unvisited_jobs_to_next_selected_user(self):
        from tests.test_gg_quota_failover import FailoverTests
        with tempfile.TemporaryDirectory() as tmp:
            args,picture=FailoverTests.setup(tmp,n=3,providers='gemini',profiles='3,1',tabs=3)
            jobs=gg.load_jobs(Path(args.input),'',2,1,2,['gemini'],['MB'],1)
            out=gg.ExcelCheckpoint(Path(args.output),jobs)
            for job in jobs:out.update(job,profile='AI User 03',status='Timeout')
            out.book.close();args.resume=True;sent=[];created=[]
            def create(profile):
                created.append(profile.number)
                driver=Mock();driver.number=profile.number;driver.current_url='https://gemini.google.com/app/test'
                return driver
            def submit(driver,provider,prompt,on_transition):
                sent.append((driver.number,prompt))
                if driver.number==3:raise gg.QuotaReached('Usage limit reached')
                return {'count':0,'items':[]}
            def result(driver,job,before,tab,profile,*rest):
                return dict(profile=profile.name,status='Xuất hiện',count=1,images=[picture],capture_status='Đã xác minh')
            with patch.object(gg,'make_driver',side_effect=create),patch.object(gg,'submit',side_effect=submit),patch.object(gg,'run_job',side_effect=result),patch.object(gg,'_new_job_tab',return_value='tab'),patch.object(gg,'_release_job_tab'),patch.object(gg,'create_and_save_overviews'),contextlib.redirect_stdout(io.StringIO()):
                self.assertEqual(gg.run_checks(args),0)
            self.assertEqual(created,[3,1])
            self.assertEqual(sent,[(3,jobs[0].prompt)]+[(1,j.prompt) for j in jobs])

    def test_gemini_quota_keeps_untouched_resume_rows(self):
        with tempfile.TemporaryDirectory() as tmp:
            jobs=[gg.Job(i,'Q',('MB',),'gemini') for i in (2,3,4)]
            out=gg.ExcelCheckpoint(Path(tmp)/'out.xlsx',jobs)
            for job in jobs:
                out.update(job,profile='AI User 01',status='Timeout')
            driver=Mock(); driver.current_url='https://gemini.google.com/app/test'
            with patch.object(gg,'_new_job_tab',return_value='tab'), patch.object(gg,'_release_job_tab'), patch.object(gg,'submit',side_effect=gg.QuotaReached('Usage limit reached')), contextlib.redirect_stdout(io.StringIO()):
                self.assertTrue(gg.run_batch(driver,jobs,SimpleNamespace(name='AI User 01'),out,Path(tmp),None,''))
            self.assertEqual(gg._unprocessed_after_quota(jobs,out),jobs)
            out.book.close()

    def test_gemini_quota_retries_proven_not_sent_but_not_uncertain(self):
        with tempfile.TemporaryDirectory() as tmp:
            jobs=[gg.Job(i,'Q',('MB',),'gemini') for i in (2,3,4)]
            out=gg.ExcelCheckpoint(Path(tmp)/'out.xlsx',jobs)
            for job,state,status in zip(jobs,['NOT_SENT','SUBMISSION_UNCERTAIN','QUOTA'],['Chưa gửi','Chưa xác minh',gg.QUOTA_STATUS]):
                out.save_runtime(job,profile='AI User 01',state=state,status=status)
            self.assertEqual(gg._unprocessed_after_quota(jobs,out),[jobs[0],jobs[2]])
            out.book.close()

    def args(self,root):
        book=Workbook();book.active.append(['Prompt'])
        for n in range(3):book.active.append([f'Q{n}'])
        book.save(root/'in.xlsx');book.close()
        return gg.make_parser().parse_args(['--input',str(root/'in.xlsx'),'--output',str(root/'out.xlsx'),'--profile-root',str(root/'profiles'),'--profiles','3,1','--tabs','1','--checks-per-prompt','1','--keyword-value','MB'])

    def test_per_changed_users_rejected_without_modifying_checkpoint(self):
        with tempfile.TemporaryDirectory() as tmp:
            root=Path(tmp);args=self.args(root)
            jobs=gg.load_jobs(Path(args.input),'',2,1,2,['perplexity'],['MB'],1)
            out=per.PerCheckpoint(Path(args.output),jobs)
            out.validate_config(args,[3,1]);out.summary['H1']='must survive rejected resume';out.save();out.book.close()
            checkpoint=per.PerCheckpoint.checkpoint_for(Path(args.output));before=checkpoint.read_bytes()
            args.resume=True;args.profiles='1,3'
            with self.assertRaises(ValueError), patch.object(per,'create_driver') as create:
                per.run_checks(args)
            create.assert_not_called()
            self.assertEqual(checkpoint.read_bytes(),before)

    def test_per_batch_rotation_closes_old_driver_first(self):
        self.run_per_schedule(None,[3,1,3])

    def test_per_barrier_stops_without_next_user(self):
        for barrier in ('RATE_LIMITED','CAPTCHA_REQUIRED','AUTH_REQUIRED','BROWSER_ERROR'):
            with self.subTest(barrier=barrier):self.run_per_schedule(barrier,[3])

    def run_per_schedule(self,barrier,expected):
        with tempfile.TemporaryDirectory() as tmp:
            root=Path(tmp);args=self.args(root);events=[]
            def create(profile):
                events.append(('open',profile.number));driver=Mock()
                driver.quit.side_effect=lambda:events.append(('close',profile.number))
                return driver
            def batch(driver,jobs,profile,*rest):
                events.append(('batch',profile.number));return barrier
            with patch.object(per,'create_driver',side_effect=create),patch.object(per,'keep_one_startup_tab'),patch.object(per,'require_authenticated'),patch.object(per,'run_batch',side_effect=batch),patch.object(gg,'create_and_save_overviews'),contextlib.redirect_stdout(io.StringIO()):
                code=per.run_checks(args)
            self.assertEqual([n for action,n in events if action=='open'],expected)
            self.assertEqual(events,[(action,n) for n in expected for action in ('open','batch','close')])
            self.assertEqual(code,2 if barrier else 1)

if __name__=='__main__':unittest.main()
