from unittest.mock import patch

from fastapi.testclient import TestClient

from folder_grant_api.infrastructure.powershell import PowerShellResult
from folder_grant_api.main import create_app
from folder_grant_api.settings import Settings, get_settings
from folder_grant_api.workers.powershell_worker import execute_powershell_job
from test_api import valid_payload


def _client(tmp_path, **extra):
    settings = Settings(_env_file=None, database_url=f"sqlite:///{tmp_path / 'test.db'}",
                        api_key="test-api-key", executor_mode="powershell", **extra)
    app = create_app(settings)
    app.dependency_overrides[get_settings] = lambda: settings
    client = TestClient(app)
    client.headers["X-API-Key"] = "test-api-key"
    return client


def _run_grant(client):
    with patch("folder_grant_api.api.routes.access_jobs.execute_job"):
        job = client.post("/api/v1/access-jobs", json=valid_payload()).json()
    commands = []
    def run(command):
        commands.append(command)
        return PowerShellResult(0, "OK", "")
    with patch("folder_grant_api.workers.powershell_worker.PowerShellRunner.run", side_effect=run):
        execute_powershell_job(client.app.state.session_factory, client.app.state.settings, job["job_id"])
    return client.get("/api/v1/access-jobs/" + job["job_id"]).json(), commands


def test_worker_runs_local_path_but_keeps_unc_in_history(tmp_path):
    local = tmp_path / "share"
    local.mkdir()
    with _client(tmp_path, local_share_unc=r"\\LSK_S010\Study Folder", local_share_path=str(local)) as client:
        final, commands = _run_grant(client)
    assert final["status"] == "succeeded"
    acl = next(s for s in final["steps"] if s["type"] == "grant_folder_acl")
    assert acl["target"].startswith(r"\\LSK_S010\Study Folder")
    assert acl["result"]["execution_target"] == str(local) + r"\26012\Study\STAT"
    assert any(str(local) + r"\26012\Study\STAT" in c for c in commands)
    assert not any("LSK_S010" in c for c in commands)


def test_worker_without_setting_is_unchanged(tmp_path):
    with _client(tmp_path) as client:
        final, commands = _run_grant(client)
    acl = next(s for s in final["steps"] if s["type"] == "grant_folder_acl")
    assert "execution_target" not in acl["result"]
    assert any(r"\\LSK_S010\Study Folder\26012\Study\STAT" in c for c in commands)
