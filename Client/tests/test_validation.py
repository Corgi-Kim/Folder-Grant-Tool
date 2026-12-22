import os
from unittest.mock import Mock, patch
import unittest
import test_ui_design as design


def validation(request_id='BUS-X', state='passed'):
    return dict(request_id=request_id,validation_status=state,executor_mode='powershell',checked_at='2026-10-23T00:00:00Z',
                checks=[dict(id='user',label='대상 사용자',target='E123',status='passed',message='존재'),
                        dict(id='level3',label='Level3 폴더',target=r'\\server\share\Study\DM',status=state,message='폴더 확인')],
                warnings=['권한은 변경하지 않습니다.'])


class ValidationTests(unittest.TestCase):
    setUp=design.DesignTests.setUp

    def test_running_access_and_project_steps_animate_and_stop(self):
        w=self.window
        row=self.fixture.row()
        w.table.setCurrentCell(row,w.COL_PROJ)
        w.current_row=row
        w.show();self.app.processEvents()
        w.table.item(row,w.COL_STATUS).setText('요청 검증 중')
        w._set_row_metadata(row,dict(w._row_metadata(row),live_result=dict(status='validating')))
        w._refresh_detail()
        self.assertEqual(w.step_icons[0].property('state'),'running')
        self.assertTrue(w.step_icons[0].spinner.timer.isActive())
        w.table.item(row,w.COL_STATUS).setText('API 실행중')
        w._on_api_progress(dict(job_id='live',status='running',steps=[dict(type='add_ad_group_member',status='running')]))
        self.assertEqual(w.step_icons[1].property('state'),'running')
        self.assertTrue(w.step_icons[1].spinner.timer.isActive())
        w._on_api_progress(dict(job_id='live',status='running',steps=[dict(type='add_ad_group_member',status='succeeded'),dict(type='grant_folder_acl',status='running')]))
        self.assertFalse(w.step_icons[1].spinner.timer.isActive())
        self.assertTrue(w.step_icons[2].spinner.timer.isActive())
        v=self.m.NewItemsViewer(w);v.show();self.app.processEvents()
        v._refresh_project_process(dict(project_action='running'),dict(job_id='p',steps=[dict(type='ensure_project_folder',status='running')]))
        self.assertEqual(v.project_step_icons[1].property('state'),'running')
        self.assertTrue(v.project_step_icons[1].spinner.timer.isActive())
        v._refresh_project_process({},dict(job_id='p',steps=[dict(type='ensure_project_folder',status='succeeded')]))
        self.assertFalse(v.project_step_icons[1].spinner.timer.isActive())
        v.close()

    def test_live_worker_never_registers_or_uses_preview_or_recovers_by_request(self):
        api=Mock();api.request.return_value=validation()
        worker=self.m.ApiJobWorker(api,'access',dict(request_id='BUS-X'),True,retry_job_id='old',validate_only=True)
        result=worker.execute()
        self.assertEqual(result['status'],'validated')
        api.request.assert_called_once_with('POST','/api/v1/access-jobs/validate',dict(request_id='BUS-X'))
        self.assertFalse(self.m.can_complete_bus(result,'bus'))

    def test_old_server_or_wrong_response_never_falls_back_to_execution(self):
        for response in (self.m.ApiClientError('missing',404),validation('wrong'),dict(valid=True)):
            api=Mock()
            if isinstance(response,Exception):api.request.side_effect=response
            else:api.request.return_value=response
            worker=self.m.ApiJobWorker(api,'access',dict(request_id='BUS-X'),validate_only=True)
            with self.assertRaises(self.m.ApiClientError):worker.execute()
            self.assertEqual(api.request.call_count,1)

    def test_access_button_logs_each_check_and_preserves_actual_failure(self):
        w=self.window
        row=self.fixture.row(result=dict(job_id='old',status='partially_succeeded',executor_mode='powershell'))
        before=w._row_metadata(row)
        w.table.setCurrentCell(-1,-1)
        api=Mock();api.api_key='key';api.request.return_value=validation(before['request_id'],'failed')
        w._api_client=Mock(return_value=api)
        w._preview_selected();self.fixture.wait_for_api()
        self.assertEqual(w.table.currentRow(),row)
        meta=w._row_metadata(row)
        self.assertEqual(meta['result'],before['result'])
        self.assertEqual(meta['request_id'],before['request_id'])
        self.assertFalse(self.fixture.completed)
        self.assertIn('요청 검증 실패',w.log.toPlainText())
        self.assertIn('Level3 폴더',w.log.toPlainText())
        self.assertNotIn('"checks"',w.log.toPlainText())
        with open(os.path.join(self.m.LOG_DIR,'access.log'),encoding='utf-8') as f:
            self.assertIn('"checks"',f.read())
        self.assertEqual(w.step_icons[0].property('state'),'failed')

    def test_project_validation_network_error_preserves_cached_success(self):
        worker=self.m.CreateWorker([dict(proj='26012',name='X',source='bus',request_id='BUS-X',result=dict(job_id='old',status='succeeded',executor_mode='powershell'))],{},Mock(),True,validate_only=True)
        worker.client.request.side_effect=self.m.ApiClientError('update API',404)
        results=[];worker.itemResult.connect(lambda row,result:results.append(result))
        worker._bus_click_process=Mock()
        worker.run()
        self.assertEqual(results[0]['status'],'validated')
        self.assertEqual(results[0]['validation_status'],'unknown')
        worker._bus_click_process.assert_not_called()
        v=self.m.NewItemsViewer(self.window);v._manual_add('26012','X')
        v._on_project_result(0,dict(job_id='old',status='succeeded',executor_mode='powershell'))
        v._on_project_result(0,results[0])
        self.assertEqual(v.tbl.item(0,v._hidx['프로젝트코드']).data(self.m.Qt.UserRole)['result']['job_id'],'old')
        v.close()

    def test_validation_flag_cannot_reuse_success_for_bus_completion(self):
        api=Mock();api.request.return_value=validation()
        worker=self.m.CreateWorker([dict(proj='26012',name='X',source='bus',request_id='BUS-X',result=dict(status='succeeded',executor_mode='powershell'))],{},api,validate_only=True)
        worker._bus_click_process=Mock()
        results=[];worker.itemResult.connect(lambda row,result:results.append(result))
        worker.run()
        api.request.assert_called_once()
        self.assertEqual(results[0]['status'],'validated')
        worker._bus_click_process.assert_not_called()
        check=self.m.ApiJobWorker(api,'access',dict(request_id='BUS-X'),validate_only=True)
        check.stop()
        self.assertEqual(check.execute()['status'],'validated')

    def test_timer_restarts_after_finish_and_freezes_during_idle(self):
        w=self.window
        with patch.object(self.m.time,'monotonic',return_value=100):
            w._set_progress_status('요청 1',running=True)
        with patch.object(self.m.time,'monotonic',return_value=112):
            self.assertEqual(w._format_elapsed(),'00:12')
            w._set_running_ui(False)
        with patch.object(self.m.time,'monotonic',return_value=999):
            self.assertEqual(w._format_elapsed(),'00:12')
            w._set_progress_status('요청 2',running=True)
            self.assertEqual(w._format_elapsed(),'00:00')
        w._finish_progress_status()

    def test_replayed_running_job_does_not_display_historical_age(self):
        w=self.window;row=self.fixture.row(result=dict(job_id='old',status='running',started_at='2020-01-01T00:00:00Z',executor_mode='powershell'))
        w.table.item(row,w.COL_STATUS).setText('API 실행중')
        w.table.setCurrentCell(row,w.COL_PROJ)
        with patch.object(self.m.time,'monotonic',return_value=100):w._set_progress_status('작업 중')
        with patch.object(self.m.time,'monotonic',return_value=105):w._refresh_detail()
        self.assertIn('이번 요청 경과 00:05',w.status_label.text())
        w._finish_progress_status()


class RequestDisplayTests(unittest.TestCase):
    setUp=design.DesignTests.setUp

    def test_access_timer_restarts_for_each_queued_request(self):
        w=self.window
        rows=[self.fixture.row('test-client'),self.fixture.row('test-client')]
        w.run_queue=[(row,dict(request_id=str(row),operation='revoke'),False) for row in rows]
        w.total_jobs=2;w.done_jobs=0
        with patch.object(self.m.time,'monotonic',return_value=100):w._set_progress_status('실행 중')
        with patch.object(self.m,'WorkerThread'),patch.object(self.m,'ApiJobWorker'):
            for tick in (200,300):
                w.api_thread=None
                with patch.object(self.m.time,'monotonic',return_value=tick):
                    w._start_next_job()
                    self.assertEqual(w._format_elapsed(),'00:00')
        w.api_thread=None;w.api_worker=None;w._finish_progress_status()

    def test_project_timer_restarts_for_new_row_but_not_poll_or_bus_phase(self):
        w=self.window;v=self.m.NewItemsViewer(w);self.addCleanup(v.close)
        v._manual_add('26012','A');v._manual_add('26013','B')
        with patch.object(self.m.time,'monotonic',return_value=100):w._set_progress_status('실행 중')
        for row,tick,status,elapsed in [(0,200,'submitting','00:00'),(0,205,'validating','00:05'),
                (0,210,'running','00:10'),(0,215,'running','00:15'),(1,300,'submitting','00:00'),
                (1,310,'running','00:10')]:
            with patch.object(self.m.time,'monotonic',return_value=tick):
                v._on_project_progress(row,dict(status=status,bus_processing=tick==215))
                self.assertEqual(w._format_elapsed(),elapsed)
        w._finish_progress_status()

    def test_validation_screen_is_one_line_and_file_keeps_all_checks(self):
        w=self.window;result=validation()
        result['checks'][0]['message']='비활성 계정 · 권한 해제 가능'
        w.log.clear()
        w._log_validation(result,'2행 · 프로젝트 25117')
        lines=w.log.toPlainText().splitlines()
        self.assertEqual(len(lines),1)
        self.assertIn('비활성 계정',lines[0]);self.assertIn('권한 해제 진행',lines[0])
        self.assertNotIn('server',lines[0])
        with open(os.path.join(self.m.LOG_DIR,'access.log'),encoding='utf-8') as f:
            detail=f.read()
        self.assertIn('"checks"',detail);self.assertIn('Level3 폴더',detail)

    def test_blocked_validation_is_one_line_including_reason(self):
        w=self.window;row=self.fixture.row();w.current_row=row;w.done_jobs=0
        result=dict(validation(state='failed'),status='validated',preflight_blocked=True,
            message='사전 검증이 통과하지 않아 실행을 보류했습니다.')
        result['checks'][1]['message']='대상 없음'
        w.log.clear()
        w._on_api_result(result)
        lines=w.log.toPlainText().splitlines()
        self.assertEqual(len(lines),1)
        self.assertIn('실행 보류',lines[0]);self.assertIn('Level3 폴더',lines[0]);self.assertIn('대상 없음',lines[0])
        v=self.m.NewItemsViewer(w);self.addCleanup(v.close)
        v._manual_add('26012','A');w.log.clear()
        v._on_project_result(0,result)
        self.assertEqual(len(w.log.toPlainText().splitlines()),1)

    def test_summary_prioritizes_failed_resources_over_account_warning(self):
        result=validation(state='failed')
        result['preflight_blocked']=True
        result['checks'][0].update(status='warning',message='비활성화된 계정')
        result['checks'][1]['message']='대상 없음'
        summary=self.m.validation_log_summary(result)
        self.assertIn('Level3 폴더',summary)
        self.assertNotIn('비활성화',summary)


class StopFeedbackTests(unittest.TestCase):
    setUp=design.DesignTests.setUp

    def test_repeated_stop_requests_once_and_disables_stop_until_final_result(self):
        w=self.window;worker=Mock();w.api_worker=worker;w.api_thread=Mock()
        w.session.cancel_current=Mock()
        try:
            w._set_running_ui(True)
            w._stop_all();w._stop_all()
            self.assertEqual(worker.stop.call_count,1)
            self.assertFalse(w.btn_stop.isEnabled())
            self.assertEqual(w.log.toPlainText().count('중지를 요청했습니다'),1)
            self.assertFalse(self.m.can_complete_bus(dict(status='cancelled',executor_mode='powershell'),'bus'))
        finally:
            w.api_worker=None;w.api_thread=None;w._set_running_ui(False)
        w._set_running_ui(True)
        self.assertTrue(w.btn_stop.isEnabled())
        w._set_running_ui(False)

    def test_project_stop_button_also_stays_disabled_while_stopping(self):
        w=self.window;v=self.m.NewItemsViewer(w);w._newdlg=v
        self.addCleanup(v.close)
        v.worker=Mock();v.worker_thread=Mock()
        try:
            v._set_busy(True)
            w._stop_all();v._set_busy(True)
            self.assertFalse(v.btn_stop.isEnabled())
            self.assertEqual(v.worker.stop.call_count,1)
        finally:
            v.worker=None;v.worker_thread=None;w._set_running_ui(False)


class NotApplicableStepTests(unittest.TestCase):
    setUp=design.DesignTests.setUp

    def test_closed_group_step_is_green_without_completing_acl_or_bus(self):
        w=self.window
        for source in ('bus','test-client'):
            row=self.fixture.row(source)
            w.table.item(row,w.COL_KIND).setText('종료')
            w.table.item(row,w.COL_STATUS).setText('API 실행중')
            w._set_row_metadata(row,dict(w._row_metadata(row),live_result=dict(job_id='closed',status='running',
                steps=[dict(type='revoke_closed_acl',status='running')])))
            w.table.setCurrentCell(row,w.COL_PROJ);w._refresh_detail()
            self.assertEqual(w.step_icons[1].property('state'),'succeeded')
            self.assertEqual(w.step_icons[1].text(),'✓')
            self.assertIn('해당 없음',w.step_labels[1].text())
            self.assertEqual(w.step_icons[2].property('state'),'running')
            self.assertEqual(w.step_icons[3].property('state'),'queued')
            self.assertFalse(w._row_metadata(row).get('bus_done'))
        row=self.fixture.row();w.table.setCurrentCell(row,w.COL_PROJ);w._refresh_detail()
        self.assertEqual(w.step_icons[1].property('state'),'queued')
