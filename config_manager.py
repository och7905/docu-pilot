"""사용자 설정 자동 저장 및 불러오기(`config.json`) 관리 모듈."""

from __future__ import annotations

import base64
from dataclasses import asdict, dataclass, field
import json
import os
from pathlib import Path
import sys

APP_DIR_NAME = "DocuPilot"
CONFIG_FILENAME = "config.json"
MAX_RECENT_PROJECTS = 5


@dataclass
class AppConfig:
    """프로그램 종료 후에도 유지되는 사용자 설정 데이터."""

    recent_projects: list[str] = field(default_factory=list)
    exec_mode: str = "웹 AI 연동 (무료/구독 계정 사용 - 추천)"
    web_ai_site: str = "Gemini 웹"
    api_provider: str = "Gemini"
    api_model: str = "gemini/gemini-3.8-flash"
    ollama_model: str = "qwen2.5"
    save_api_key: bool = True
    api_keys_b64: dict[str, str] = field(default_factory=dict)
    appearance_mode: str = "Light"
    first_run_completed: bool = False


def get_default_config_path() -> Path:
    """OS별 사용자 앱데이터 폴더 내 `config.json` 경로를 반환한다."""
    if sys.platform == "win32":
        appdata = os.getenv("APPDATA")
        base_dir = Path(appdata) if appdata else (Path.home() / "AppData" / "Roaming")
    elif sys.platform == "darwin":
        base_dir = Path.home() / "Library" / "Application Support"
    else:
        xdg = os.getenv("XDG_CONFIG_HOME")
        base_dir = Path(xdg) if xdg else (Path.home() / ".config")

    return base_dir / APP_DIR_NAME / CONFIG_FILENAME


def encode_secret(plain_text: str) -> str:
    """API 키 평문 노출을 최소화하기 위해 Base64 문자열로 인코딩한다."""
    cleaned = (plain_text or "").strip()
    if not cleaned:
        return ""
    return base64.b64encode(cleaned.encode("utf-8")).decode("ascii")


def decode_secret(encoded_text: str) -> str:
    """Base64로 인코딩된 API 키를 복원한다."""
    cleaned = (encoded_text or "").strip()
    if not cleaned:
        return ""
    try:
        return base64.b64decode(cleaned.encode("ascii")).decode("utf-8")
    except Exception:
        return ""


def get_saved_provider_key(config: AppConfig, provider: str) -> str:
    """설정 객체에서 특정 제공자의 복호화된 API 키를 반환한다."""
    encoded = config.api_keys_b64.get(provider, "")
    return decode_secret(encoded)


def set_saved_provider_key(config: AppConfig, provider: str, plain_key: str) -> None:
    """설정 객체에 특정 제공자의 API 키를 Base64 인코딩해 저장한다."""
    cleaned = (plain_key or "").strip()
    if not cleaned:
        config.api_keys_b64.pop(provider, None)
    else:
        config.api_keys_b64[provider] = encode_secret(cleaned)


def record_recent_project(
    config: AppConfig,
    project_path: str | Path,
    max_items: int = MAX_RECENT_PROJECTS,
) -> list[str]:
    """최근 작업 프로젝트 경로를 중복 없이 맨 앞(index 0)에 추가하고 최대 개수를 유지한다."""
    normalized = str(Path(project_path).resolve())
    norm_key = os.path.normcase(normalized)

    deduped = [normalized]
    for existing in config.recent_projects:
        existing_str = str(existing).strip()
        if not existing_str:
            continue
        if os.path.normcase(str(Path(existing_str))) == norm_key:
            continue
        deduped.append(existing_str)

    config.recent_projects = deduped[:max_items]
    return config.recent_projects


def get_valid_recent_projects(config: AppConfig) -> list[Path]:
    """저장된 최근 프로젝트 목록 중 실제로 존재하는 유효한 폴더만 순서대로 반환한다."""
    valid_paths: list[Path] = []
    seen_keys: set[str] = set()

    for raw_path in config.recent_projects:
        cleaned = str(raw_path).strip()
        if not cleaned:
            continue
        path = Path(cleaned)
        if not path.exists() or not path.is_dir():
            continue
        norm_key = os.path.normcase(str(path.resolve()))
        if norm_key in seen_keys:
            continue
        seen_keys.add(norm_key)
        valid_paths.append(path)

    return valid_paths


def load_config(config_path: Path | None = None) -> AppConfig:
    """로컬 `config.json`에서 사용자 설정을 불러온다. 파일이 없거나 손상되면 기본값을 반환한다."""
    target = config_path or get_default_config_path()
    if not target.exists() or not target.is_file():
        return AppConfig()

    try:
        raw = json.loads(target.read_text(encoding="utf-8"))
    except (OSError, json.JSONDecodeError):
        return AppConfig()

    if not isinstance(raw, dict):
        return AppConfig()

    defaults = AppConfig()
    api_keys_raw = raw.get("api_keys_b64")
    api_keys_b64 = (
        {str(k): str(v) for k, v in api_keys_raw.items()}
        if isinstance(api_keys_raw, dict)
        else {}
    )

    recent_raw = raw.get("recent_projects")
    recent_projects: list[str] = []
    if isinstance(recent_raw, list):
        recent_projects = [str(p).strip() for p in recent_raw if str(p).strip()][:MAX_RECENT_PROJECTS]
    elif raw.get("last_project_path"):
        legacy_last = str(raw.get("last_project_path")).strip()
        if legacy_last:
            recent_projects = [legacy_last]

    return AppConfig(
        recent_projects=recent_projects,
        exec_mode=str(raw.get("exec_mode", defaults.exec_mode)),
        web_ai_site=str(raw.get("web_ai_site", defaults.web_ai_site)),
        api_provider=str(raw.get("api_provider", defaults.api_provider)),
        api_model=str(raw.get("api_model", defaults.api_model)),
        ollama_model=str(raw.get("ollama_model", defaults.ollama_model)),
        save_api_key=bool(raw.get("save_api_key", defaults.save_api_key)),
        api_keys_b64=api_keys_b64,
        appearance_mode=str(raw.get("appearance_mode", defaults.appearance_mode)),
        first_run_completed=bool(raw.get("first_run_completed", defaults.first_run_completed)),
    )


def save_config(config: AppConfig, config_path: Path | None = None) -> Path:
    """현재 사용자 설정을 `config.json`에 저장한다."""
    target = config_path or get_default_config_path()
    target.parent.mkdir(parents=True, exist_ok=True)
    target.write_text(
        json.dumps(asdict(config), ensure_ascii=False, indent=2),
        encoding="utf-8",
    )
    return target
