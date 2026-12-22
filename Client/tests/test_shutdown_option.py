"""Power off only after a real run, including BUS completion, has fully ended."""
import time
import unittest
from unittest.mock import Mock, patch
import test_ui_design as design

DONE = dict(job_id='J1',status='succeeded',executor_mode='powershell')
FAILED = dict(job_id='J1',status='failed',executor_mode='powershell',error_code='X')


class ShutdownOptionTests(unittest.TestCase):
    setUp = design.DesignTests.setUp

    def run_rows(self, result, *sources, during=None):
        w = self.window
        rows = [self.fixture.row(source) if source != 'bus' else self.fixture.row() for source in sources]
        def execute(worker):
            if during: during()
            return dict(result)
        with patch.object(self.m,'shutdown_system') as off, patch.object(self.m.ApiJobWorker,'execute',execute):
            w.run_execute()
            self.pump(lambda: w.api_thread is None and (w._waiting_for_bus or not w.run_queue))
            early = off.call_count
            for _ in rows:
                if w._waiting_for_bus:
                    self.assertEqual(off.call_count,0)
                    w._on_session_processed([dict(row=w._pending_after_add_row,ok=True,msg='처리 완료')])
                    self.pump(lambda: w.api_thread is None and (w._waiting_for_bus or not w.run_queue))
            return early,off.call_count

    def pump(self, ready):
        deadline = time.monotonic()+3
        while not ready() and time.monotonic()<deadline:
            self.app.processEvents(); time.sleep(.01)
        for _ in range(5): self.app.processEvents()
        self.assertTrue(ready())

    def test_option_starts_off_and_is_shared_by_both_tabs(self):
        w = self.window; v = self.m.NewItemsViewer(w); self.addCleanup(v.close); w._newdlg = v
        self.assertFalse(w.chk_shutdown.isChecked()); self.assertFalse(v.chk_shutdown.isChecked())
        w.chk_shutdown.setChecked(True); self.assertTrue(v.chk_shutdown.isChecked())
        v.chk_shutdown.setChecked(False); self.assertFalse(w.chk_shutdown.isChecked())
        self.assertFalse(hasattr(w,'chk_auto_complete')); self.assertFalse(hasattr(v,'chk_auto_complete'))
        w._set_running_ui(True); v._set_busy(True)
        self.assertTrue(w.chk_shutdown.isEnabled()); self.assertTrue(v.chk_shutdown.isEnabled())
        v._set_busy(False); w._set_running_ui(False)

    def test_unchecked_run_never_shuts_down(self):
        self.assertEqual(self.run_rows(DONE,'test-client'),(0,0))

    def test_waits_for_every_item_and_bus_completion(self):
        self.window.chk_shutdown.setChecked(True)
        self.assertEqual(self.run_rows(DONE,'bus','bus'),(0,1))
        self.assertEqual(len(self.fixture.completed),2)

    def test_manual_items_skip_bus_completion_and_still_shut_down(self):
        self.window.chk_shutdown.setChecked(True)
        self.assertEqual(self.run_rows(DONE,'test-client','test-client'),(1,1))
        self.assertEqual(self.fixture.completed,[])

    def test_failures_still_shut_down(self):
        self.window.chk_shutdown.setChecked(True)
        self.assertEqual(self.run_rows(FAILED,'bus','bus'),(1,1))
        self.assertEqual(self.fixture.completed,[])

    def test_choice_is_read_when_the_work_ends(self):
        w = self.window
        with patch.object(w,'_on_api_result',side_effect=lambda result: w.chk_shutdown.setChecked(True)):
            self.assertEqual(self.run_rows(DONE,'test-client')[1],1)

    def test_stop_dry_run_and_empty_selection_do_not_shut_down(self):
        w = self.window; w.chk_shutdown.setChecked(True)
        with patch.object(self.m,'shutdown_system') as off:
            w.run_execute(); w._start_next_job(); w._set_running_ui(False)
            off.assert_not_called()
        w.chk_dry.setChecked(True)
        self.assertEqual(self.run_rows(dict(status='preview'),'test-client'),(0,0))
        w.chk_dry.setChecked(False)
        with patch.object(w,'_on_api_result',side_effect=lambda result: w._stop_all()):
            self.assertEqual(self.run_rows(DONE,'test-client')[1],0)

    def test_bus_recheck_shuts_down_after_completion_or_when_all_are_held(self):
        w = self.window; w.chk_shutdown.setChecked(True)
        row = self.fixture.row(result=dict(DONE))
        with patch.object(self.m,'shutdown_system') as off:
            w.run_complete(); self.fixture.wait_for_api()
            self.assertEqual(off.call_count,0)
            w._on_session_processed([dict(row=row,ok=True,msg='처리 완료')])
            self.assertEqual(off.call_count,1)
        held = self.fixture.row(result=dict(FAILED))
        with patch.object(self.m,'shutdown_system') as off:
            w.run_complete(); self.fixture.wait_for_api()
            self.assertEqual(off.call_count,1)
        self.assertNotIn(held,[item['row'] for item in self.fixture.completed])

    def test_new_project_run_shuts_down_unless_stopped_or_validating(self):
        w = self.window; v = self.m.NewItemsViewer(w); self.addCleanup(v.close); w._newdlg = v
        v.set_data(['프로젝트코드','프로젝트명'],[]); v._manual_add('26012','X')
        w.chk_shutdown.setChecked(True)
        for dry,stop,expected in ((False,False,1),(False,True,0),(True,False,0)):
            with self.subTest(dry=dry,stop=stop):
                api = Mock(); api.api_key = 'test'; w._api_client = Mock(return_value=api)
                def run(worker):
                    if stop: worker.stop()
                    worker.finished.emit(1,0)
                with patch.object(self.m,'shutdown_system') as off, patch.object(self.m.CreateWorker,'run',run):
                    v._on_create_clicked(dry_run=dry)
                    self.pump(lambda: v.worker_thread is None)
                    self.assertEqual(off.call_count,expected)

    def test_command_and_failure_are_reported(self):
        with patch.object(self.m.subprocess,'run',return_value=Mock(returncode=0)) as run:
            self.m.real_shutdown_system()
        self.assertTrue(run.call_args.args[0][0].lower().endswith('shutdown.exe'))
        self.assertEqual(run.call_args.args[0][1:],['/s','/f','/t','0'])
        with patch.object(self.m.subprocess,'run',return_value=Mock(returncode=5)):
            with self.assertRaises(OSError): self.m.real_shutdown_system()
        w = self.window; w.chk_shutdown.setChecked(True); w._shutdown_armed = True
        with patch.object(self.m,'shutdown_system',side_effect=OSError('거부')):
            w._work_finished()
        self.assertIn('시스템 종료 실패',w.log.toPlainText())


if __name__ == '__main__':
    unittest.main()
