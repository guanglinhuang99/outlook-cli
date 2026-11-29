from pathlib import Path
import subprocess
import sys
from types import SimpleNamespace
import unittest

sys.path.insert(0, str(Path(__file__).parent))
import outlook_app
from outlook_service import with_outlook_notice


class FakeRun:
    def __init__(self, running=False, launch_code=0):
        self.running, self.launch_code, self.calls = running, launch_code, []

    def __call__(self, command, **kwargs):
        self.calls.append(command)
        if command[0] == "pgrep":
            return SimpleNamespace(returncode=0 if self.running else 1)
        return SimpleNamespace(returncode=self.launch_code)


class OutlookAppTests(unittest.TestCase):
    def app(self, run, environ=None, now=None):
        clock = now or (lambda: 1000.0)
        return outlook_app.OutlookApp(run=run, platform="darwin", clock=clock, environ=environ or {})

    def test_running_outlook_adds_nothing(self):
        run = FakeRun(running=True)
        self.assertIsNone(self.app(run).notice())
        self.assertEqual(run.calls, [["pgrep", "-f", outlook_app.PROCESS_PATTERN]])

    def test_closed_outlook_is_opened_hidden_in_background_once_per_interval(self):
        run, now = FakeRun(), [1000.0]
        app = self.app(run, now=lambda: now[0])
        self.assertEqual(app.notice(), {"outlook_connection": "started", "warning": {"code": "OUTLOOK_STARTED", "message": outlook_app.STARTED}})
        self.assertIn(["open", "-g", "-j", "-a", "Microsoft Outlook"], run.calls)
        now[0] += 30
        self.assertEqual(app.notice()["outlook_connection"], "starting")
        self.assertEqual(sum(call[0] == "open" for call in run.calls), 1)
        now[0] += outlook_app.LAUNCH_INTERVAL_SECONDS
        app.notice()
        self.assertEqual(sum(call[0] == "open" for call in run.calls), 2)

    def test_auto_start_can_be_disabled_like_windows(self):
        run = FakeRun()
        notice = self.app(run, environ={"OUTLOOK_AUTO_START": "0"}).notice()
        self.assertEqual(notice, {"outlook_connection": "not_running", "warning": {"code": "OUTLOOK_NOT_RUNNING", "message": outlook_app.NOT_RUNNING}})
        self.assertFalse(any(call[0] == "open" for call in run.calls))

    def test_failed_launch_says_results_are_old(self):
        notice = self.app(FakeRun(launch_code=1)).notice()
        self.assertEqual(notice, {"outlook_connection": "not_running", "warning": {"code": "OUTLOOK_NOT_RUNNING", "message": outlook_app.LAUNCH_FAILED}})

    def test_process_check_failure_and_other_platforms_never_block_reads(self):
        def broken(command, **kwargs):
            raise subprocess.TimeoutExpired(command, 5)
        self.assertIsNone(self.app(broken).notice())
        self.assertIsNone(outlook_app.OutlookApp(run=FakeRun(), platform="linux").notice())

    def test_service_tests_use_an_outlook_stub(self):
        import test_outlook_service as fixtures
        self.assertNotEqual(fixtures.service.OutlookApp()._platform, "darwin")
        self.assertIs(fixtures.service.spawn_background_refresh, fixtures.FakeBackgroundRefresh)

    def test_notice_is_added_to_results_without_dropping_existing_warnings(self):
        notice = {"outlook_connection": "started", "warning": {"code": "OUTLOOK_STARTED", "message": outlook_app.STARTED}}
        result = with_outlook_notice({"messages": [], "warnings": ["older"]}, notice)
        self.assertEqual(result["warnings"], ["older", notice["warning"]])
        self.assertEqual(result["outlook_connection"], "started")
        self.assertEqual(with_outlook_notice({"messages": []}, None), {"messages": []})


if __name__ == "__main__":
    unittest.main()
