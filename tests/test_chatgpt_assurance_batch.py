import contextlib
import io
from unittest.mock import Mock, patch
import unittest
from features.chatgpt_checker import engine as e
from features.chatgpt_checker.rate_assurance import run_assurance
from features.chatgpt_checker.resume import RunState
from tests import test_chatgpt_rate_assurance as base


class BatchTests(unittest.TestCase):
    setUp = base.RateTests.setUp
    result = base.RateTests.result
    state = base.RateTests.state

    def test_seven_of_ten_stops_after_three_and_closes_generator(self):
        state=self.state(7); sent=[]; processed=[]; closed=[]
        def batch(indices):
            sent.extend(indices)
            try:
                for i in indices:
                    processed.append(i)
                    yield self.result(i,True),False
            finally:closed.append(True)
        self.assertEqual(run_assurance(state,100,100,2,None,state.save,lambda *a:None,
            batch_attempt=batch,batch_size=10),(True,False))
        self.assertEqual(len(sent),10)
        self.assertEqual(processed,[8,9,10])
        self.assertEqual(closed,[True])
        self.assertEqual(len(state.results),10)
        self.assertEqual(len(state.history),3)

    def test_round_has_ten_attempts_even_with_only_three_missing(self):
        state=self.state(7); batches=[]
        def batch(indices):
            batches.append(len(indices))
            yield from ((self.result(i),False) for i in indices)
        self.assertEqual(run_assurance(state,100,100,2,None,state.save,lambda *a:None,
            batch_attempt=batch,batch_size=4),(False,False))
        self.assertEqual(batches,[4,4,2,4,4,2])
        self.assertEqual(len(state.history),20)
        self.assertEqual([h['round'] for h in state.history],[1]*10+[2]*10)

    def test_repeated_slot_success_fills_other_missing_slot(self):
        state=self.state(7); count=0
        def batch(indices):
            nonlocal count
            for i in indices:
                count+=1
                yield self.result(i,count in (1,4,7)),False
        run_assurance(state,100,100,1,None,state.save,lambda *a:None,batch_attempt=batch,batch_size=10)
        self.assertEqual(sum(r.status=='Xuất hiện' for r in state.results),10)
        self.assertEqual(count,7)
        self.assertEqual([h['check_index'] for h in state.history if h['accepted']],[8,9,10])

    def test_cancel_then_immediately_next_prompt(self):
        self.config['prompts']=['P','Q'];state=self.state(0)
        state.results[:]=[self.result(i, (i-1)%10<7) for i in range(1,21)]
        events=[]
        def batch(indices):
            events.append(('open',indices[0]))
            try:
                for i in indices:yield self.result(i,True),False
            finally:events.append(('close',indices[0]))
        run_assurance(state,100,100,1,None,state.save,lambda *a:None,batch_attempt=batch,batch_size=10)
        self.assertEqual(events,[('open',8),('close',8),('open',18),('close',18)])

    def test_exception_resumes_only_uncommitted_attempts(self):
        state=self.state(7)
        def batch(indices):
            yield self.result(indices[0],True),False
            raise RuntimeError('driver failed')
        with self.assertRaises(RuntimeError):
            run_assurance(state,100,100,1,None,state.save,lambda *a:None,batch_attempt=batch,batch_size=10)
        loaded=RunState.load(self.root)
        self.assertEqual(len(loaded.assurance['prompts']['1']['pending']),9)
        seen=[]
        def retry(i):seen.append(i);return self.result(i,True),False
        self.assertEqual(run_assurance(loaded,100,100,1,retry,loaded.save,lambda *a:None),(True,False))
        self.assertEqual(seen,[9,10])
        self.assertEqual(loaded.assurance['prompts']['1']['round'],1)

    def run_engine_batch(self, quota=False, opening_limit=False):
        state=self.state(7);state.save();driver=Mock();seen=[];opened=[]
        def open_tabs(d,items,start):
            opened.append(items)
            if opening_limit:raise e.MessageLimitError('__MESSAGE_LIMIT__')
            return [e.SearchJob(start+j,pi,ci,p,str(j),0) for j,(pi,ci,p) in enumerate(items)]
        def process(d,job,*args):
            seen.append(job.index)
            result=self.result(job.index,True)
            if quota:result.status='Giới hạn tin nhắn'
            return result
        argv=['app','unused.xlsx','--keyword-value','K','--checks-per-prompt','10','--max-tabs','10',
            '--chrome-profile-pool','Default','--chrome-user-data-dir',str(self.root),'--resume',str(self.root),
            '--ensure-rate','--rate-trigger','100','--rate-target','100','--rate-rounds','2']
        with contextlib.ExitStack() as stack:
            mocks={}
            for name,kw in {'load_prompts':dict(return_value=['P']),
                'load_existing_chrome_profiles':dict(return_value=[e.ChromeProfile('Default','U')]),
                'create_driver':dict(return_value=driver),'shutdown_driver':{},
                'open_batch_tabs':dict(side_effect=open_tabs),'process_job':dict(side_effect=process),
                'close_batch_tabs':{},'retry_message_limit_with_profiles':dict(return_value=(None,None,0,True)),
                'create_overview_image':dict(return_value=None),'emit_ui_event':{}}.items():
                mocks[name]=stack.enter_context(patch.object(e,name,**kw))
            stack.enter_context(patch('sys.argv',argv))
            stack.enter_context(contextlib.redirect_stdout(io.StringIO()))
            code=e.main()
        return code,seen,opened,driver,mocks,RunState.load(self.root/'result.xlsx')

    def test_main_batch_closes_seven_pending_tabs_at_target(self):
        code,seen,opened,driver,mocks,state=self.run_engine_batch()
        self.assertEqual(code,0)
        self.assertEqual(seen,[8,9,10])
        self.assertEqual(len(opened[0]),10)
        mocks['close_batch_tabs'].assert_called_once()
        driver.get.assert_called_once_with('about:blank')
        self.assertEqual(len(state.history),3)

    def test_main_batch_limit_keeps_pending_and_uses_next_user(self):
        code,seen,opened,driver,mocks,state=self.run_engine_batch(quota=True)
        self.assertEqual(code,1)
        self.assertEqual(seen,[8])
        self.assertEqual(mocks['retry_message_limit_with_profiles'].call_args.args[0],1)
        self.assertEqual(len(state.assurance['prompts']['1']['pending']),10)

    def test_limit_during_batch_submission_does_not_drop_queue(self):
        code,seen,opened,driver,mocks,state=self.run_engine_batch(opening_limit=True)
        self.assertEqual(code,1)
        self.assertEqual(seen,[])
        mocks['shutdown_driver'].assert_any_call(driver)
        self.assertEqual(len(state.assurance['prompts']['1']['pending']),10)


if __name__=='__main__':unittest.main()
