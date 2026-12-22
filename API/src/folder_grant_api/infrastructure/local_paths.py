"""API 서버 자신의 공유 폴더를 네트워크 경로(UNC) 대신 로컬 디스크 경로로 실행하기.

DB·로그·Client에는 UNC 경로를 그대로 남기고, PowerShell 명령을 만들 때만 바꾼다.
같은 서버의 공유를 UNC로 다루면 icacls·robocopy가 항목마다 SMB를 거쳐 느려진다.
"""
from types import SimpleNamespace
from typing import Any


def localize_path(value: str, unc_root: str, local_root: str) -> str:
    """unc_root로 시작하는 경로만 local_root로 바꾼다. 대소문자 무시, '\\' 경계에서만 일치."""
    unc = (unc_root or "").rstrip("\\")
    local = (local_root or "").rstrip("\\")
    if not unc or not local:
        return value
    lowered = value.lower()
    if lowered == unc.lower():
        return local
    if lowered.startswith(unc.lower() + "\\"):
        return local + value[len(unc):]
    return value


def localize_value(value: Any, unc_root: str, local_root: str) -> Any:
    if isinstance(value, str):
        return localize_path(value, unc_root, local_root)
    if isinstance(value, list):
        return [localize_value(item, unc_root, local_root) for item in value]
    if isinstance(value, dict):
        return {key: localize_value(item, unc_root, local_root) for key, item in value.items()}
    return value


def localize_step(step: Any, unc_root: str, local_root: str) -> Any:
    """명령 생성용 사본. 원래 단계(DB 레코드)는 바꾸지 않는다."""
    if not unc_root or not local_root:
        return step
    return SimpleNamespace(
        step_type=step.step_type,
        target=localize_path(step.target, unc_root, local_root) if step.target else step.target,
        details=localize_value(step.details or {}, unc_root, local_root),
    )
