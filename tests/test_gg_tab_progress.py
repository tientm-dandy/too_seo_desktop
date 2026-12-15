import unittest
from unittest.mock import Mock,patch
from features.gemini_grok_checker import engine

class TabProgressTests(unittest.TestCase):
    def test_close_selects_remaining_window(self):
        driver=Mock();driver.window_handles=['done','next']
        engine._release_job_tab(driver,'done')
        driver.close.assert_called_once()
        self.assertEqual(driver.switch_to.window.call_args_list[-1].args,('next',))

    def test_last_window_is_kept(self):
        driver=Mock();driver.window_handles=['last']
        engine._release_job_tab(driver,'last')
        driver.close.assert_not_called()
        driver.get.assert_called_once_with('about:blank')

    def test_wait_reports_progress_and_times_out_without_false_absence(self):
        ticks=iter(range(0,1000,3))
        with patch.object(engine.time,'monotonic',side_effect=lambda:next(ticks)),patch.object(engine.time,'sleep'),patch.object(engine,'is_login_page',return_value=False),patch.object(engine,'snapshot',return_value={'items':[],'generating':True}),patch.object(engine,'log') as log:
            state,_,_=engine.wait_answer(Mock(),'grok',{},None,timeout=35)
        self.assertEqual(state,'Timeout')
        self.assertTrue(any('ANSWER_PENDING' in str(call) for call in log.call_args_list))
