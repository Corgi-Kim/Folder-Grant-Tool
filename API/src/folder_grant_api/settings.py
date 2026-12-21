import os
import re
from functools import lru_cache
from pathlib import Path
from typing import Literal

from pydantic_settings import BaseSettings, SettingsConfigDict


class Settings(BaseSettings):
    environment: str = "development"
    database_url: str = "sqlite:///./data/folder_grant.db"
    api_key: str = "change-me"
    host: str = "0.0.0.0"
    port: int = 8000
    executor_mode: Literal["mock", "powershell"] = "mock"
    powershell_path: str = "powershell.exe"
    powershell_timeout_seconds: int = 10800
    validation_timeout_seconds: int = 20
    template_root: str = r"\\LSK_S010\Study folder\_Template"
    group_ou_path: str = r"OU=Group Project Folder,OU=0.Management Object Group,OU=lskglobal,DC=lskglobal,DC=com"
    share_root: str = r"\\LSK_S010\Study Folder\{proj_seg}\{lv2}\{lv3}"
    closed_root: str = r"\\192.168.1.95\Study_Closed"
    closed_archive_root: str = r"\\192.168.1.95\Study_Archive"
    # API가 공유 폴더와 같은 서버에서 돌 때만 설정: 이 UNC로 시작하는 경로를 로컬 경로로 실행
    local_share_unc: str = ""
    local_share_path: str = ""

    model_config = SettingsConfigDict(
        env_file=".env",
        env_prefix="FGT_",
        extra="ignore",
    )

    def ensure_local_directories(self) -> None:
        if self.database_url.startswith("sqlite:///./"):
            relative_path = self.database_url.removeprefix("sqlite:///./")
            Path(relative_path).parent.mkdir(parents=True, exist_ok=True)

    def validate_runtime_safety(self) -> None:
        if self.executor_mode == "powershell" and self.api_key == "change-me":
            raise ValueError("PowerShell 모드에서는 기본 API Key를 사용할 수 없습니다.")
        if self.powershell_timeout_seconds < 1:
            raise ValueError("PowerShell timeout은 1초 이상이어야 합니다.")
        if not 1 <= self.validation_timeout_seconds <= 25:
            raise ValueError("Validation timeout은 1~25초여야 합니다.")
        if not 1 <= self.port <= 65535:
            raise ValueError("API port는 1~65535 범위여야 합니다.")
        self._validate_local_share()

    def _validate_local_share(self) -> None:
        unc, local = self.local_share_unc.strip(), self.local_share_path.strip()
        if bool(unc) != bool(local):
            raise ValueError("FGT_LOCAL_SHARE_UNC와 FGT_LOCAL_SHARE_PATH는 함께 설정해야 합니다.")
        if not unc:
            return
        if not re.fullmatch(r"\\\\[^\\]+\\[^\\]+.*", unc):
            raise ValueError("FGT_LOCAL_SHARE_UNC는 \\\\서버\\공유 형식이어야 합니다.")
        if not re.match(r"^[A-Za-z]:\\", local):
            raise ValueError("FGT_LOCAL_SHARE_PATH는 D:\\... 같은 로컬 드라이브 경로여야 합니다.")
        if self.executor_mode == "powershell" and not os.path.isdir(local):
            raise ValueError(f"FGT_LOCAL_SHARE_PATH 폴더가 없습니다: {local}")


@lru_cache
def get_settings() -> Settings:
    return Settings()
