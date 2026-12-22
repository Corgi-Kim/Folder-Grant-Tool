import os
import tempfile
import threading
import time
import unittest
from unittest.mock import Mock, patch
from client_module import load_client
import test_ui_flow as flow

os.environ.setdefault('QT_QPA_PLATFORM', 'offscreen')


class WorkerThreadTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.m = load_client()
        cls.app = cls.m.QApplication.instance() or cls.m.QApplication([])

    def make_worker(self, run):
        class Worker(self.m.BackgroundWorker):
            result = self.m.WorkerSignal()
        worker = Worker(); thread = self.m.WorkerThread(None)
        worker.moveToThread(thread); thread.submit(run,worker); thread.quit()
        return worker,thread

    def wait(self, thread):
        deadline = time.monotonic()+5
        while thread.isRunning() and time.monotonic()<deadline:
            self.app.processEvents(); time.sleep(.005)
        self.assertFalse(thread.isRunning())

    def test_background_workers_are_not_qt_objects(self):
        from PyQt5.QtCore import QObject
        for name in ('ApiJobWorker','ApiJobRefreshWorker','ApiConnectionTask','BusSessionManager','CreateWorker'):
            self.assertFalse(issubclass(getattr(self.m,name),QObject),name)

    def test_results_arrive_in_order_on_gui_thread_before_finish(self):
        ran = []; seen = []
        def run(worker):
            ran.append(threading.get_ident())
            for value in range(50): worker.result.emit(value)
        worker,thread = self.make_worker(run)
        worker.result.connect(lambda value: seen.append((value,threading.get_ident())))
        thread.finished.connect(lambda: seen.append(('done',threading.get_ident())))
        thread.start(); self.wait(thread)
        gui = threading.get_ident()
        self.assertNotEqual(ran,[gui])
        self.assertEqual(seen,[(value,gui) for value in range(50)]+[('done',gui)])

    def test_pumping_events_inside_a_slot_does_not_reorder_results(self):
        seen = []
        worker,thread = self.make_worker(lambda w: [w.result.emit(v) for v in range(3)])
        def slot(value):
            end = time.monotonic()+.1
            while time.monotonic()<end: self.app.processEvents(); time.sleep(.005)
            seen.append(value)
        worker.result.connect(slot)
        thread.start(); self.wait(thread)
        self.assertEqual(seen,[0,1,2])

    def test_slot_and_task_errors_are_reported_without_losing_later_results(self):
        seen = []
        def run(worker):
            worker.result.emit(1); worker.result.emit(2); raise RuntimeError('task')
        worker,thread = self.make_worker(run)
        def slot(value):
            seen.append(value)
            if value==1: raise ValueError('slot')
        worker.result.connect(slot)
        with patch.object(self.m.sys,'excepthook') as hook:
            thread.start(); self.wait(thread)
        self.assertEqual(seen,[1,2])
        self.assertEqual([call.args[0] for call in hook.call_args_list],[ValueError,RuntimeError])

    def test_cancelled_task_does_not_end_a_persistent_thread(self):
        seen = []; thread = self.m.WorkerThread(None)
        def cancelled(): raise SystemExit
        thread.submit(cancelled); thread.submit(seen.append,'next'); thread.quit()
        thread.start(); self.wait(thread)
        self.assertEqual(seen,['next'])

    def test_hang_recorder_rearms_and_marks_recovery(self):
        with tempfile.TemporaryDirectory() as folder, patch.object(self.m.faulthandler,'dump_traceback_later') as later:
            path = os.path.join(folder,'hang.log')
            recorder = self.m.HangRecorder(None,path)
            recorder._file.write('Timeout\n'); recorder._file.flush()
            recorder.beat(); recorder.beat(); recorder.stop()
            with open(path,encoding='utf-8') as handle: text = handle.read()
        self.assertEqual(later.call_count,3)
        self.assertEqual(text.count('화면이 다시 반응했습니다'),1)


class ProgressTests(unittest.TestCase):
    setUpClass = classmethod(flow.UiFlowTests.setUpClass.__func__)
    setUp = flow.UiFlowTests.setUp
    tearDown = flow.UiFlowTests.tearDown
    install_refresh_api = flow.UiFlowTests.install_refresh_api
    row = flow.UiFlowTests.row

    def test_repeated_poll_redraws_only_when_a_step_changes(self):
        w = self.window; w.current_row = self.row()
        job = lambda status: dict(job_id='J1',status='running',steps=[dict(type='revoke_folder_acl',status=status)])
        w._refresh_detail = Mock()
        for status in ('running','running','running','succeeded'): w._on_api_progress(job(status))
        self.assertEqual(w._refresh_detail.call_count,2)
        self.assertEqual(w._row_metadata(w.current_row)['live_result']['steps'][0]['status'],'succeeded')
