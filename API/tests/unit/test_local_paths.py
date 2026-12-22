from types import SimpleNamespace

import pytest

from folder_grant_api.infrastructure.local_paths import localize_path, localize_step
from folder_grant_api.infrastructure.powershell_commands import build_step_command
from folder_grant_api.settings import Settings

UNC = r"\\LSK_S010\Study Folder"
LOCAL = r"D:\share\Study folder"


@pytest.mark.parametrize(
    ("value", "expected"),
    [
        (r"\\LSK_S010\Study Folder\26049\Study\STAT", r"D:\share\Study folder\26049\Study\STAT"),
        (r"\\lsk_s010\study folder\26049\Study\STAT", r"D:\share\Study folder\26049\Study\STAT"),
        (r"\\LSK_S010\Study folder\_Template", r"D:\share\Study folder\_Template"),
        (r"\\LSK_S010\Study Folder", r"D:\share\Study folder"),
        (r"\\LSK_S010\Study Folder2\26049", r"\\LSK_S010\Study Folder2\26049"),
        (r"\\192.168.1.95\Study_Closed\26049", r"\\192.168.1.95\Study_Closed\26049"),
        ("12345@lskglobal.com", "12345@lskglobal.com"),
    ],
)
def test_localize_path(value, expected):
    assert localize_path(value, UNC, LOCAL) == expected


def test_trailing_backslash_in_settings_is_ignored():
    assert localize_path(UNC + r"\1\2", UNC + "\\", LOCAL + "\\") == LOCAL + r"\1\2"


def test_disabled_when_not_configured():
    step = SimpleNamespace(step_type="revoke_folder_acl", target=UNC + r"\1", details={"principal": "a"})
    assert localize_step(step, "", "") is step


def test_localized_step_keeps_original_and_maps_nested_paths():
    details = {
        "principal": "12345@lskglobal.com",
        "level2_path": UNC + r"\26049\Study",
        "paths": [UNC + r"\26049", r"\\192.168.1.95\Study_Closed\26049"],
    }
    step = SimpleNamespace(step_type="remove_ad_group_member_if_unused", target="LSK 26-049", details=details)
    view = localize_step(step, UNC, LOCAL)
    assert view.target == "LSK 26-049"
    assert view.details["level2_path"] == LOCAL + r"\26049\Study"
    assert view.details["paths"] == [LOCAL + r"\26049", r"\\192.168.1.95\Study_Closed\26049"]
    assert view.details["principal"] == "12345@lskglobal.com"
    assert step.details["level2_path"] == UNC + r"\26049\Study"


@pytest.mark.parametrize(
    ("step_type", "details"),
    [
        ("revoke_folder_acl", {"principal": "12345@lskglobal.com"}),
        ("grant_folder_acl", {"principal": "12345@lskglobal.com", "recursive": True}),
    ],
)
def test_commands_use_local_path(step_type, details):
    step = SimpleNamespace(step_type=step_type, target=UNC + r"\26049\Study\STAT", details=details)
    command = build_step_command(localize_step(step, UNC, LOCAL))
    assert r"'D:\share\Study folder\26049\Study\STAT'" in command
    assert "LSK_S010" not in command


def test_closed_project_paths_are_not_changed():
    step = SimpleNamespace(
        step_type="revoke_closed_acl",
        target=r"\\192.168.1.95\Study_Closed\20001\Study\STAT",
        details={"principal": "12345@lskglobal.com", "candidate_paths": [r"\\192.168.1.95\Study_Closed\20001\Study\STAT"]},
    )
    command = build_step_command(localize_step(step, UNC, LOCAL))
    assert r"\\192.168.1.95\Study_Closed\20001\Study\STAT" in command


def test_settings_require_both_values():
    with pytest.raises(ValueError, match="함께"):
        Settings(_env_file=None, local_share_unc=UNC).validate_runtime_safety()
    with pytest.raises(ValueError, match="함께"):
        Settings(_env_file=None, local_share_path=LOCAL).validate_runtime_safety()


def test_settings_reject_bad_formats():
    with pytest.raises(ValueError, match="UNC"):
        Settings(_env_file=None, local_share_unc=r"D:\share", local_share_path=LOCAL).validate_runtime_safety()
    with pytest.raises(ValueError, match="로컬 드라이브"):
        Settings(_env_file=None, local_share_unc=UNC, local_share_path=r"\\other\share").validate_runtime_safety()


def test_settings_require_existing_folder_in_powershell_mode(tmp_path):
    base = dict(_env_file=None, executor_mode="powershell", api_key="k", local_share_unc=UNC)
    with pytest.raises(ValueError, match="폴더가 없습니다"):
        Settings(**base, local_share_path=str(tmp_path / "missing")).validate_runtime_safety()
    Settings(**base, local_share_path=str(tmp_path)).validate_runtime_safety()


def test_settings_default_is_disabled():
    settings = Settings(_env_file=None)
    assert settings.local_share_unc == "" and settings.local_share_path == ""
    settings.validate_runtime_safety()
