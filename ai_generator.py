"""Gemini API 호출 및 구조화된 JSON 응답 파싱 모듈."""

from __future__ import annotations

import json
import os
from pathlib import Path
import re
from typing import Any
from urllib import error as url_error
from urllib import request as url_request

DEFAULT_GEMINI_MODEL = "gemini-2.5-flash"
DEFAULT_OLLAMA_MODEL = "llama3.1"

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


def extract_json_object_text(raw_text: str) -> str:
    """인사말이나 마크다운 코드블록이 섞인 응답에서 `{ ... }` JSON 본문만 안전하게 추출한다."""
    cleaned = (raw_text or "").strip()
    if not cleaned:
        raise ValueError("AI 응답 텍스트가 비어 있습니다.")

    # 1. 마크다운 코드블록(```json ... ``` 또는 ``` ... ```) 내부 우선 추출
    fence_match = re.search(r"```(?:json)?\s*(\{.*?\})\s*```", cleaned, re.DOTALL | re.IGNORECASE)
    if fence_match:
        return fence_match.group(1).strip()

    # 2. 문자열 리터럴/이스케이프를 고려해 최외곽 { ... } 균형 추출
    start_idx = cleaned.find("{")
    if start_idx == -1:
        raise ValueError("응답에서 JSON 객체('{...}')를 찾을 수 없습니다.")

    depth = 0
    in_string = False
    escape_next = False
    for idx in range(start_idx, len(cleaned)):
        ch = cleaned[idx]
        if escape_next:
            escape_next = False
            continue
        if ch == "\\" and in_string:
            escape_next = True
            continue
        if ch == '"':
            in_string = not in_string
            continue
        if not in_string:
            if ch == "{":
                depth += 1
            elif ch == "}":
                depth -= 1
                if depth == 0:
                    return cleaned[start_idx : idx + 1].strip()

    # 닫히지 않은 경우 마지막 '}'까지라도 반환해 JSONDecoder가 정확한 위치 오류를 알리도록 함
    end_idx = cleaned.rfind("}")
    if end_idx > start_idx:
        return cleaned[start_idx : end_idx + 1].strip()
    raise ValueError("올바른 JSON 객체('{...}') 형식을 찾지 못했습니다.")


def parse_ai_json_response(
    raw_text: str,
    mode: str,
    placeholders: list[str] | None = None,
) -> dict[str, Any]:
    """AI 응답 텍스트에서 JSON을 추출·파싱하고 모드별 구조를 검증한다."""
    if not raw_text or not raw_text.strip():
        raise ValueError("AI로부터 빈 응답을 받았습니다.")

    json_body = extract_json_object_text(raw_text)
    try:
        data = json.loads(json_body)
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


def build_ai_request_prompt(
    full_prompt: str,
    mode: str,
    placeholders: list[str] | None = None,
) -> str:
    """모드별 JSON 출력 스키마 강제 지시문을 결합한 최종 AI 전달 프롬프트를 반환한다."""
    if mode == "모드 1":
        return f"{full_prompt.strip()}\n\n{_MODE1_JSON_SCHEMA_GUIDE}"

    if placeholders:
        keys_guide = ", ".join(placeholders)
        return (
            f"{full_prompt.strip()}\n\n"
            f"[JSON 키 확인]\n반드시 다음 키들을 모두 포함한 순수 JSON 객체만 반환하세요: {keys_guide}"
        )
    return full_prompt.strip()


def generate_document_json_ollama(
    full_prompt: str,
    mode: str,
    placeholders: list[str] | None = None,
    model: str = DEFAULT_OLLAMA_MODEL,
    endpoint: str = "http://localhost:11434/api/generate",
) -> dict[str, Any]:
    """로컬 Ollama 서버를 호출해 문서 생성용 구조화 JSON 데이터를 반환한다."""
    request_prompt = build_ai_request_prompt(full_prompt, mode, placeholders)
    payload_bytes = json.dumps(
        {
            "model": model,
            "prompt": request_prompt,
            "format": "json",
            "stream": False,
        }
    ).encode("utf-8")

    req = url_request.Request(
        endpoint,
        data=payload_bytes,
        headers={"Content-Type": "application/json"},
        method="POST",
    )
    try:
        with url_request.urlopen(req, timeout=180) as resp:
            raw_body = resp.read().decode("utf-8")
    except url_error.URLError as exc:
        raise ConnectionError(
            "로컬 Ollama 서버(localhost:11434)에 연결할 수 없습니다. Ollama가 실행 중인지 확인해주세요."
        ) from exc

    outer = json.loads(raw_body)
    response_text = str(outer.get("response") or "")
    return parse_ai_json_response(response_text, mode=mode, placeholders=placeholders)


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

    request_prompt = build_ai_request_prompt(full_prompt, mode, placeholders)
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
