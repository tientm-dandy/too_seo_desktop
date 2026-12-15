import contextlib
import io
import json
import os
from pathlib import Path
import tempfile
import unittest
from unittest.mock import Mock, patch
from openpyxl import load_workbook
from features.chatgpt_checker import engine as e
from features.chatgpt_checker.resume import RunState, save_workbook
from features.chatgpt_checker.rate_assurance import run_assurance, validate_settings


class RateTests(unittest.TestCase):
    def setUp(self):
        self.temp = tempfile.TemporaryDirectory()
        self.addCleanup(self.temp.cleanup)
        self.root = Path(self.temp.name)
        self.config = dict(prompts=['P'], keywords=['K'], domains=[], checks_per_prompt=10)

    def result(self, index, found=False):
        n=self.config['checks_per_prompt'];pi,ci=divmod(index-1,n)
        return e.SearchResult(index,pi+1,ci+1,self.config['prompts'][pi],['K'],['K'] if found else [],
            found,int(found),'https://prnt.sc/example',None,[], 'Xuất hiện' if found else 'Không xuất hiện')

    def state(self, found=2):
        return RunState(self.root,self.config,'result.xlsx',
            [self.result(i,i<=found) for i in range(1,len(self.config['prompts'])*self.config['checks_per_prompt']+1)])

    def run_policy(self,state,attempt,trigger=30,target=70,rounds=3):
        return run_assurance(state,trigger,target,rounds,attempt,state.save,lambda *a:None)

    def test_two_of_ten_only_five_successes_needed(self):
        state=self.state();seen=[]
        def attempt(i):seen.append(i);return self.result(i,True),False
        self.assertEqual(self.run_policy(state,attempt),(True,False))
        self.assertEqual(seen,[3,4,5,6,7])
        self.assertEqual(len(state.results),10)
        self.assertEqual(sum(r.status=='Xuất hiện' for r in state.results),7)
        self.assertEqual(len(state.history),5)
        self.assertEqual(state.assurance['prompts']['1']['pending'],[])

    def test_failed_retries_do_not_replace_original_and_bounded_rounds(self):
        state=self.state();original=state.results[2];seen=[]
        def attempt(i):seen.append(i);return self.result(i),False
        self.assertEqual(self.run_policy(state,attempt,rounds=2),(False,False))
        self.assertEqual(len(seen),20)
        self.assertIs(state.results[2],original)
        self.assertEqual(len(state.history),20)
        self.assertTrue(all(not h['accepted'] for h in state.history))

    def test_crossing_trigger_does_not_stop_before_target(self):
        state=self.state();count=0
        def attempt(i):
            nonlocal count
            count+=1
            return self.result(i,count==1 or count>=9),False
        self.assertEqual(self.run_policy(state,attempt,rounds=2),(True,False))
        self.assertEqual(state.assurance['prompts']['1']['round'],2)
        self.assertEqual(sum(r.status=='Xuất hiện' for r in state.results),7)

    def test_equal_trigger_does_not_activate(self):
        state=self.state(3);attempt=Mock()
        self.assertEqual(self.run_policy(state,attempt),(True,False))
        attempt.assert_not_called()

    def test_integer_threshold_rounds_up(self):
        self.config['checks_per_prompt']=3;state=self.state(0);seen=[]
        def attempt(i):seen.append(i);return self.result(i,True),False
        self.assertEqual(self.run_policy(state,attempt,trigger=100,target=100),(True,False))
        self.assertEqual(seen,[1,2,3])

    def test_only_low_prompt_is_processed(self):
        self.config['prompts']=['P','Q'];state=self.state(0)
        state.results[:]=[self.result(i,i<=10) for i in range(1,21)]
        seen=[]
        def attempt(i):seen.append(i);return self.result(i,True),False
        self.run_policy(state,attempt)
        self.assertEqual(seen,list(range(11,18)))

    def test_interruption_resume_preserves_pending_round(self):
        state=self.state();seen=[]
        def attempt(i):
            seen.append(i)
            if i==4:raise KeyboardInterrupt()
            return self.result(i,True),False
        with self.assertRaises(KeyboardInterrupt):self.run_policy(state,attempt)
        loaded=RunState.load(self.root);seen=[]
        def retry(i):seen.append(i);return self.result(i,True),False
        self.assertEqual(self.run_policy(loaded,retry),(True,False))
        self.assertEqual(seen,[4,5,6,7])
        self.assertEqual(loaded.assurance['prompts']['1']['round'],1)

    def test_limit_preserves_slot_for_resume(self):
        state=self.state()
        self.assertEqual(self.run_policy(state,lambda i:(None,True)),(False,True))
        self.assertEqual(state.assurance['prompts']['1']['pending'][0],3)
        self.assertEqual(state.assurance['status'],'running')

    def test_resume_exhausted_allows_selected_round_budget_again(self):
        state=self.state()
        self.run_policy(state,lambda i:(self.result(i),False),rounds=1)
        old_session=state.assurance['session']
        self.assertEqual(self.run_policy(state,lambda i:(self.result(i,True),False),rounds=1),(True,False))
        self.assertNotEqual(state.assurance['session'],old_session)
        self.assertEqual(len(state.history),15)

    def test_excel_history_roundtrip_and_unambiguous_rates(self):
        state=self.state();self.run_policy(state,lambda i:(self.result(i,True),False))
        wb,_=e.create_excel_workbook(self.root/'result.xlsx',['P'],save_initial=False)
        wb._gpt_resume_state=state;save_workbook(wb,self.root/'result.xlsx')
        loaded=RunState.load(self.root/'result.xlsx',self.config)
        self.assertEqual(len(loaded.history),5)
        book=load_workbook(self.root/'result.xlsx')
        self.assertEqual(book['Ty_le_dam_bao'].cell(2,4).value,20)
        self.assertEqual(book['Ty_le_dam_bao'].cell(2,6).value,70)
        self.assertEqual(book['Lich_su_check_lai'].max_row,6)
        book.close()

    def test_old_checkpoint_without_policy_can_enable_it(self):
        state=self.state();payload=state.payload();payload.pop('assurance');payload.pop('history')
        (self.root/'resume.json').write_text(json.dumps(payload),encoding='utf-8')
        loaded=RunState.load(self.root,self.config)
        self.assertEqual(self.run_policy(loaded,lambda i:(self.result(i,True),False)),(True,False))

    def test_invalid_targets_are_rejected(self):
        for args in [(30,20,3),(15,70,3),(30,70,0),(30,70,101)]:
            with self.assertRaises(ValueError):validate_settings(*args)

    def run_engine(self, enabled=True, success=True, quota=False):
        state=self.state();state.save()
        argv=['app','unused.xlsx','--keyword-value','K','--checks-per-prompt','10',
              '--max-tabs','1','--chrome-profile-pool','Default','--chrome-user-data-dir',str(self.root),'--resume',str(self.root)]
        if enabled:argv+=['--ensure-rate','--rate-trigger','30','--rate-target','70','--rate-rounds','2']
        seen=[]
        def attempt(driver,item,index,*a):
            seen.append(index)
            if quota:return self.result(index,False).__class__(**{**vars(self.result(index,False)),'status':'Giới hạn tin nhắn'})
            return self.result(index,success)
        with contextlib.ExitStack() as stack:
            for name,kw in {
                'load_prompts':dict(return_value=['P']),
                'load_existing_chrome_profiles':dict(return_value=[e.ChromeProfile('Default','U')]),
                'create_driver':dict(return_value=object()),'shutdown_driver':{},
                'open_and_process_single_job':dict(side_effect=attempt),
                'retry_message_limit_with_profiles':dict(return_value=(None,None,0,True)),
                'create_overview_image':dict(return_value=None),'emit_ui_event':{},
            }.items():stack.enter_context(patch.object(e,name,**kw))
            stack.enter_context(patch('sys.argv',argv));stack.enter_context(contextlib.redirect_stdout(io.StringIO()))
            code=e.main()
        return code,seen,RunState.load(self.root/'result.xlsx')

    def test_main_resumes_completed_old_run_and_assures(self):
        code,seen,state=self.run_engine()
        self.assertEqual((code,seen),(0,[3,4,5,6,7]))
        self.assertEqual(len(state.history),5)

    def test_main_disabled_is_unchanged(self):
        code,seen,state=self.run_engine(enabled=False)
        self.assertEqual((code,seen),(0,[]))
        self.assertIsNone(state.assurance)

    def test_main_exhaustion_is_not_reported_as_achieved(self):
        code,seen,state=self.run_engine(success=False)
        self.assertEqual(code,3);self.assertEqual(len(seen),20)

    def test_main_limit_stops_and_keeps_checkpoint(self):
        code,seen,state=self.run_engine(quota=True)
        self.assertEqual((code,seen),(1,[3]))
        self.assertEqual(state.assurance['status'],'running')


class RateUiTests(unittest.TestCase):
    def test_controls_flags_and_replacements_do_not_inflate_stats(self):
        os.environ['QT_QPA_PLATFORM']='offscreen'
        from PySide6.QtWidgets import QApplication
        from features.chatgpt_checker.page import ChatGPTCheckerPage
        app=QApplication.instance() or QApplication([])
        with patch.object(ChatGPTCheckerPage,'_load_settings'),patch.object(ChatGPTCheckerPage,'refresh_profiles'):
            page=ChatGPTCheckerPage()
        self.assertFalse(page.ensure_rate_checkbox.isChecked())
        self.assertFalse(page.rate_details.isEnabled())
        self.assertEqual([page.rate_trigger_combo.itemData(i) for i in range(10)],list(range(10,101,10)))
        page.ensure_rate_checkbox.setChecked(True)
        self.assertTrue(page.rate_details.isEnabled())
        with tempfile.TemporaryDirectory() as tmp,patch.object(page,'_validate',return_value=(True,'')),\
             patch.object(page,'_save_settings'),patch.object(page,'_estimate_prompt_count',return_value=1),\
             patch.object(page,'_prepare_realtime_files'),patch.object(page.runner,'start') as launch:
            page.workspace_picker.setText(tmp)
            page.start_run()
            args=launch.call_args.args[1]
            self.assertIn('--ensure-rate',args)
            self.assertEqual(args[args.index('--rate-rounds')+1],'3')
            self.assertFalse(page.rate_details.isEnabled())
        page._append_result(1,1,1,'Không xuất hiện','','',[])
        page._append_result(1,1,1,'Xuất hiện','K','https://prnt.sc/new',[])
        page._append_result(1,1,1,'Xuất hiện','K','https://prnt.sc/new',[])
        self.assertEqual(page.result_table.rowCount(),1)
        self.assertEqual(page.stats['Xuất hiện'],1)
        self.assertEqual(page.stats['Không xuất hiện'],0)
        page.close()


if __name__=='__main__':unittest.main()
