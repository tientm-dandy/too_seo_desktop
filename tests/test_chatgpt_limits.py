import contextlib
import io
from types import SimpleNamespace
import unittest
from unittest.mock import Mock, patch
from pathlib import Path
from features.chatgpt_checker import engine as e


class LimitTests(unittest.TestCase):
    def setUp(self):
        e._reset_deadlines.clear()
        self.addCleanup(e._reset_deadlines.clear)

    def test_wrap_after_deadline(self):
        with patch.object(e.time, 'monotonic', return_value=100):
            e.remember_reset('User3','limit resets in 10 minutes')
            e.remember_reset('User1','limit resets in 20 minutes')
        with patch.object(e.time, 'monotonic', return_value=699):
            self.assertEqual(list(e.available_profiles([e.ChromeProfile(v,v) for v in ('User3','User1','User2')],3)),[])
        with patch.object(e.time, 'monotonic', return_value=700):
            result,_,_=self.retry([self.result()],start=3)
        self.assertEqual(self.opened,['User3'])
        self.assertFalse(result[-1])

    def result(self, status='Xuất hiện'):
        return SimpleNamespace(status=status, error='', index=7)

    def retry(self, statuses, start=1, create=None):
        self.opened = []
        def make(_root, profile, **kwargs):
            self.opened.append(profile.directory)
            if create:
                return create(profile)
            return SimpleNamespace(name=profile.directory)
        profiles = [e.ChromeProfile(v, v) for v in ('User3', 'User1', 'User2')]
        with patch.object(e, 'create_driver', side_effect=make), \
             patch.object(e, 'open_and_process_single_job', side_effect=statuses) as process, \
             patch.object(e, 'detect_message_limit', return_value=False), \
             patch.object(e, 'shutdown_driver') as shutdown, \
             patch.object(e.time, 'sleep'), patch.object(e, 'emit_ui_event'), \
             contextlib.redirect_stdout(io.StringIO()):
            result = e.retry_message_limit_with_profiles(start, profiles, Path('.'),
                (2, 3, 'prompt'), 7, ['brand'], None, 60, 'viewer', True, 0, 0, 3, 3, 5, 0)
        return result, process, shutdown

    def test_selected_order_limit_skipped_once_and_same_job_retried(self):
        answer, process, shutdown = self.retry([self.result('Giới hạn tin nhắn'), self.result()])
        self.assertEqual(self.opened, ['User1', 'User2'])
        self.assertEqual(answer[2:], (2, False))
        self.assertEqual([call.args[1:3] for call in process.call_args_list],
                         [((2, 3, 'prompt'), 7)] * 2)
        self.assertEqual([c.args[0].name for c in shutdown.call_args_list if c.args[0]], ['User1'])

    def test_limit_exception_switches_without_retrying_limited_user(self):
        answer, process, _ = self.retry([e.MessageLimitError('__MESSAGE_LIMIT__'), self.result()])
        self.assertEqual(self.opened, ['User1', 'User2'])
        self.assertFalse(answer[3])
        self.assertEqual(process.call_count, 2)

    def test_all_users_limited_stops_without_wrapping(self):
        answer, process, _ = self.retry([self.result('Giới hạn tin nhắn')] * 2)
        self.assertTrue(answer[3])
        self.assertIsNone(answer[1])
        self.assertEqual(self.opened, ['User1', 'User2'])
        self.assertEqual(process.call_count, 2)

    def test_no_next_user_does_not_reopen_current(self):
        answer, process, _ = self.retry([], start=3)
        self.assertTrue(answer[3])
        self.assertEqual(self.opened, [])
        process.assert_not_called()

    def test_login_required_is_skipped(self):
        answer, process, _ = self.retry([self.result('Yêu cầu đăng nhập'), self.result()])
        self.assertEqual(self.opened, ['User1', 'User2'])
        self.assertFalse(answer[3])

    def test_broken_profile_startup_is_bounded(self):
        def create(profile):
            if profile.directory == 'User1':
                raise RuntimeError('cannot start')
            return SimpleNamespace(name=profile.directory)
        answer, process, _ = self.retry([self.result()], create=create)
        self.assertEqual(self.opened, ['User1'] * e.PROFILE_SWITCH_DRIVER_RETRIES + ['User2'])
        self.assertFalse(answer[3])
        self.assertEqual(process.call_count, 1)

    def test_runtime_failure_has_no_unused_final_restart(self):
        answer, process, _ = self.retry([RuntimeError('renderer died')] * 3 + [self.result()])
        self.assertEqual(self.opened, ['User1'] * 3 + ['User2'])
        self.assertFalse(answer[3])

    def test_interrupt_closes_owned_driver(self):
        driver = object()
        with patch.object(e, 'create_driver', return_value=driver), \
             patch.object(e, 'open_and_process_single_job', side_effect=KeyboardInterrupt), \
             patch.object(e, 'shutdown_driver') as shutdown, \
             patch.object(e, 'emit_ui_event'), contextlib.redirect_stdout(io.StringIO()):
            with self.assertRaises(KeyboardInterrupt):
                e.retry_message_limit_with_profiles(0, [e.ChromeProfile('U', 'U')], Path('.'),
                    (1, 1, 'P'), 1, ['K'], None, 60, 'viewer', True, 0, 0, 3, 3, 5, 0)
            shutdown.assert_called_once_with(driver)

    def test_upload_rate_limit_is_not_chat_quota(self):
        self.assertFalse(e._is_message_limit_error('Lightshot HTTP 429 rate limit'))
        self.assertFalse(e._is_message_limit_error(e.ImgBBAllKeysRateLimitedError('rate limit')))
        self.assertTrue(e._is_message_limit_error('error: **__MESSAGE_LIMIT__**'))

    def test_detector_requires_quota_not_generic_retry(self):
        for text, expected in [("Something went wrong. Please try again in 5 seconds", False),
                ('Hãy thử lại sau', False), ("You've reached your GPT-4o limit", True),
                ('Bạn đã đạt giới hạn sử dụng', True), ('Too many requests, try again after 10 minutes', True)]:
            with self.subTest(text=text):
                driver = Mock()
                driver.execute_script.return_value = text
                self.assertEqual(e.detect_message_limit(driver), expected)

    def test_script_failure_never_reads_unscoped_body(self):
        driver = Mock()
        driver.execute_script.side_effect = e.WebDriverException('closed tab')
        self.assertFalse(e.detect_message_limit(driver))
        driver.find_element.assert_not_called()

    def test_cleanup_failure_preserves_successful_result(self):
        result = self.result()
        with patch.object(e, 'open_batch_tabs', return_value=[object()]), \
             patch.object(e, 'process_job', return_value=result), \
             patch.object(e, 'close_batch_tabs', side_effect=e.WebDriverException('tab closed')), \
             contextlib.redirect_stdout(io.StringIO()):
            actual = e.open_and_process_single_job(object(), (1, 1, 'P'), 1,
                        ['K'], None, 60, 'viewer', True, 0, 0, 3, 3, 5, 0)
        self.assertIs(actual, result)


if __name__ == '__main__':
    unittest.main()
