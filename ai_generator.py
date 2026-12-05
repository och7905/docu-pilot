"""Gemini API 호출 및 구조화된 JSON 응답 파싱 모듈."""

from __future__ import annotations

import json
import os
from pathlib import Path
import re
from typing import Any

DEFAULT_GEMINI_MODEL = "gemini-2.5-flash"

_MODE1_JSON_SCHEMA_GUIDE = """
[필수 JSON 응답 형식]
반드시 아래 JSON 스키마를 따르는 순수 JSON 객체만 반환하세요. 마크다운 코드블록(```json)이나 부연 설명은 포함하지 마세요.
{
  "document_title": "문서 전체 제목",
  "subtitle": "부제목 또는 작성일/작성부서",
  "sections": [
    {
      "heading": "섹션(또는 슬라이드) 제목",
      "bullets": ["핵심 내용 1", "핵심 내용 2"],
      "paragraph": "상세 설명 본문 (Word용)",
      "table": {
        "headers": ["항목", "내용"],
        "rows": [["구분1", "세부내용1"]]
      },
      "speaker_note": "발표자 노트 (PPT용)"
    }
  ]
}
- 표가 필요 없는 섹션은 "table"을 null 또는 생략해도 됩니다.
""".strip()


def load_saved_api_key(env_path: Path | None = None) -> str:
    """`.env` 파일 또는 환경변수에서 `GEMINI_API_KEY`를 읽어 반환한다."""
    try:
        from dotenv import load_dotenv

        target_env = env_path or (Path.cwd() / ".env")
        if target_env.exists():
            load_dotenv(dotenv_path=target_env, override=True)
        else:
            load_dotenv(override=False)
    except ImportError:
        pass
    return os.getenv("GEMINI_API_KEY", "").strip()


def save_api_key_to_env(api_key: str, env_path: Path | None = None) -> Path:
    """사용자가 입력한 `GEMINI_API_KEY`를 `.env` 파일과 현재 프로세스 환경변수에 저장한다."""
    cleaned = api_key.strip()
    if not cleaned:
        raise ValueError("저장할 Gemini API 키를 입력해주세요.")

    try:
        from dotenv import set_key
    except ImportError as exc:
        raise ImportError(
            "python-dotenv 패키지가 설치되어 있지 않습니다. 'pip install -r requirements.txt'를 실행해주세요."
        ) from exc

    target_env = env_path or (Path.cwd() / ".env")
    if not target_env.exists():
        target_env.write_text("", encoding="utf-8")

    set_key(str(target_env), "GEMINI_API_KEY", cleaned)
    os.environ["GEMINI_API_KEY"] = cleaned
    return target_env


def resolve_api_key(ui_api_key: str | None = None) -> str:
    """UI 입력값 또는 `.env`/환경변수에서 유효한 API 키를 결정한다."""
    if ui_api_key and ui_api_key.strip():
        return ui_api_key.strip()

    env_key = load_saved_api_key()
    if env_key:
        return env_key

    raise ValueError(
        "Gemini API 키가 설정되지 않았습니다. 상단 입력칸에 API 키를 입력하거나 .env 파일에 GEMINI_API_KEY를 설정해주세요."
    )


def _strip_json_fences(raw_text: str) -> str:
    cleaned = raw_text.strip()
    fence_match = re.match(r"^```(?:json)?\s*(.*?)\s*```$", cleaned, re.DOTALL | re.IGNORECASE)
    if fence_match:
        return fence_match.group(1).strip()
    return cleaned


def parse_ai_json_response(
    raw_text: str,
    mode: str,
    placeholders: list[str] | None = None,
) -> dict[str, Any]:
    """AI 응답 텍스트를 JSON으로 파싱하고 모드별 구조를 검증한다."""
    if not raw_text or not raw_text.strip():
        raise ValueError("AI로부터 빈 응답을 받았습니다.")

    cleaned = _strip_json_fences(raw_text)
    try:
        data = json.loads(cleaned)
    except json.JSONDecodeError as exc:
        raise ValueError(f"AI 응답을 JSON으로 파싱하지 못했습니다: {exc}") from exc

    if not isinstance(data, dict):
        raise ValueError("AI 응답 JSON의 최상위 구조가 객체(dict) 형태가 아닙니다.")

    if mode == "모드 2":
        normalized: dict[str, str] = {}
        for key, value in data.items():
            normalized[str(key).strip()] = "" if value is None else str(value)
        if placeholders:
            for tag in placeholders:
                normalized.setdefault(tag, "")
        return normalized

    # 모드 1 검증
    sections = data.get("sections")
    if not isinstance(sections, list) or not sections:
        raise ValueError("모드 1 응답 JSON에 'sections' 목록이 비어 있거나 올바르지 않습니다.")
    return data


def _build_request_prompt(full_prompt: str, mode: str, placeholders: list[str] | None) -> str:
    if mode == "모드 1":
        return f"{full_prompt.strip()}\n\n{_MODE1_JSON_SCHEMA_GUIDE}"

    if placeholders:
        keys_guide = ", ".join(placeholders)
        return (
            f"{full_prompt.strip()}\n\n"
            f"[JSON 키 확인]\n반드시 다음 키들을 모두 포함한 순수 JSON 객체만 반환하세요: {keys_guide}"
        )
    return full_prompt.strip()


def generate_document_json(
    full_prompt: str,
    mode: str,
    api_key: str | None = None,
    placeholders: list[str] | None = None,
    model: str = DEFAULT_GEMINI_MODEL,
) -> dict[str, Any]:
    """Gemini API를 호출해 문서 생성용 구조화 JSON 데이터를 반환한다."""
    resolved_key = resolve_api_key(api_key)

    try:
        from google import genai
        from google.genai import types
    except ImportError as exc:
        raise ImportError(
            "google-genai 패키지가 설치되어 있지 않습니다. 'pip install -r requirements.txt'를 실행해주세요."
        ) from exc

    request_prompt = _build_request_prompt(full_prompt, mode, placeholders)
    client = genai.Client(api_key=resolved_key)
    response = client.models.generate_content(
        model=model,
        contents=request_prompt,
        config=types.GenerateContentConfig(
            response_mime_type="application/json",
        ),
    )

    response_text = getattr(response, "text", "") or ""
    return parse_ai_json_response(response_text, mode=mode, placeholders=placeholders)
