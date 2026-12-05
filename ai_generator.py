"""통합 LLM(litellm) 기반 멀티 AI 호출 및 구조화된 JSON 응답 파싱 모듈."""

from __future__ import annotations

import json
import os
from pathlib import Path
import re
from typing import Any

DEFAULT_OLLAMA_MODEL = "qwen2.5"
OLLAMA_API_BASE = "http://localhost:11434"

PROVIDER_CONFIGS: dict[str, dict[str, str]] = {
    "Gemini": {
        "prefix": "gemini/",
        "default_model": "gemini/gemini-3.8-flash",
        "env_var": "GEMINI_API_KEY",
    },
    "OpenAI": {
        "prefix": "openai/",
        "default_model": "openai/gpt-5.6-terra",
        "env_var": "OPENAI_API_KEY",
    },
    "Claude": {
        "prefix": "anthropic/",
        "default_model": "anthropic/claude-sonnet-5",
        "env_var": "ANTHROPIC_API_KEY",
    },
    "Ollama (로컬)": {
        "prefix": "ollama/",
        "default_model": "ollama/qwen2.5",
        "env_var": "",
    },
}

DEFAULT_GEMINI_MODEL = PROVIDER_CONFIGS["Gemini"]["default_model"]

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


def get_default_model_for_provider(provider: str) -> str:
    """제공자 이름에 해당하는 추천 기본 모델명을 반환한다."""
    cfg = PROVIDER_CONFIGS.get(provider)
    if cfg:
        return cfg["default_model"]
    return DEFAULT_GEMINI_MODEL


def normalize_provider_model(provider: str, model_name: str | None = None) -> str:
    """제공자별 litellm 모델명 규격(provider/model)으로 정규화한다."""
    cfg = PROVIDER_CONFIGS.get(provider)
    if not cfg:
        raise ValueError(f"지원하지 않는 AI 제공자입니다: {provider}")

    cleaned = (model_name or "").strip()
    if not cleaned:
        return cfg["default_model"]

    known_prefixes = ("gemini/", "openai/", "anthropic/", "ollama/")
    if cleaned.startswith(known_prefixes):
        return cleaned
    return f"{cfg['prefix']}{cleaned}"


def load_saved_api_key(provider: str = "Gemini", env_path: Path | None = None) -> str:
    """`.env` 파일 또는 환경변수에서 해당 제공자의 API 키를 읽어 반환한다."""
    cfg = PROVIDER_CONFIGS.get(provider, PROVIDER_CONFIGS["Gemini"])
    env_var = cfg["env_var"]
    if not env_var:
        return ""

    try:
        from dotenv import load_dotenv

        target_env = env_path or (Path.cwd() / ".env")
        if target_env.exists():
            load_dotenv(dotenv_path=target_env, override=True)
        else:
            load_dotenv(override=False)
    except ImportError:
        pass
    return os.getenv(env_var, "").strip()


def save_api_key_to_env(
    api_key: str,
    provider: str = "Gemini",
    env_path: Path | None = None,
) -> Path:
    """사용자가 입력한 API 키를 `.env` 파일과 현재 프로세스 환경변수에 저장한다."""
    cfg = PROVIDER_CONFIGS.get(provider)
    if not cfg or not cfg["env_var"]:
        raise ValueError(f"'{provider}' 제공자는 API 키 저장이 필요하지 않습니다.")

    cleaned = api_key.strip()
    if not cleaned:
        raise ValueError(f"저장할 {provider} API 키를 입력해주세요.")

    try:
        from dotenv import set_key
    except ImportError as exc:
        raise ImportError(
            "python-dotenv 패키지가 설치되어 있지 않습니다. 'pip install -r requirements.txt'를 실행해주세요."
        ) from exc

    target_env = env_path or (Path.cwd() / ".env")
    if not target_env.exists():
        target_env.write_text("", encoding="utf-8")

    env_var = cfg["env_var"]
    set_key(str(target_env), env_var, cleaned)
    os.environ[env_var] = cleaned
    return target_env


def resolve_api_key(ui_api_key: str | None = None, provider: str = "Gemini") -> str | None:
    """UI 입력값 또는 `.env`/환경변수에서 해당 제공자의 API 키를 결정한다."""
    cfg = PROVIDER_CONFIGS.get(provider)
    if not cfg:
        raise ValueError(f"지원하지 않는 AI 제공자입니다: {provider}")

    if not cfg["env_var"]:
        return None

    if ui_api_key and ui_api_key.strip():
        return ui_api_key.strip()

    env_key = load_saved_api_key(provider=provider)
    if env_key:
        return env_key

    raise ValueError(
        f"{provider} API 키가 설정되지 않았습니다. API 키를 입력하거나 .env 파일에 {cfg['env_var']}를 설정해주세요."
    )


def extract_json_object_text(raw_text: str) -> str:
    """인사말이나 마크다운 코드블록이 섞인 응답에서 `{ ... }` JSON 본문만 안전하게 추출한다."""
    cleaned = (raw_text or "").strip()
    if not cleaned:
        raise ValueError("AI 응답 텍스트가 비어 있습니다.")

    fence_match = re.search(r"```(?:json)?\s*(\{.*?\})\s*```", cleaned, re.DOTALL | re.IGNORECASE)
    if fence_match:
        return fence_match.group(1).strip()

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


def _translate_llm_error(exc: Exception, provider: str) -> Exception:
    """litellm/네트워크/인증 예외를 사용자가 이해하기 쉬운 한글 예외로 변환한다."""
    msg = str(exc) or exc.__class__.__name__
    lower_msg = msg.lower()

    if provider == "Ollama (로컬)" and (
        "connection" in lower_msg
        or "refused" in lower_msg
        or "11434" in lower_msg
        or "connecterror" in exc.__class__.__name__.lower()
    ):
        return ConnectionError(
            "로컬 Ollama가 실행 중이지 않습니다. Ollama를 먼저 실행해 주세요."
        )

    if (
        "authentication" in exc.__class__.__name__.lower()
        or "401" in lower_msg
        or "invalid_api_key" in lower_msg
        or "incorrect api key" in lower_msg
        or "api key not valid" in lower_msg
    ):
        return ValueError(f"{provider} API 키가 올바르지 않습니다. 키를 다시 확인해 주세요.")

    if "rate" in lower_msg and "limit" in lower_msg:
        return RuntimeError(f"{provider} 요청 한도(Rate Limit)를 초과했습니다. 잠시 후 다시 시도해 주세요.")

    if "not found" in lower_msg or "404" in lower_msg:
        return ValueError(f"{provider} 모델명을 찾을 수 없습니다. 모델명을 확인해 주세요. ({msg})")

    return RuntimeError(f"{provider} 호출 중 오류가 발생했습니다: {msg}")


def generate_document_json(
    full_prompt: str,
    mode: str,
    api_key: str | None = None,
    placeholders: list[str] | None = None,
    model: str | None = None,
    provider: str = "Gemini",
) -> dict[str, Any]:
    """litellm.completion()을 통해 Gemini, OpenAI, Claude, 로컬 Ollama를 통합 호출한다."""
    resolved_model = normalize_provider_model(provider, model)
    resolved_key = resolve_api_key(api_key, provider=provider)

    try:
        import litellm
    except ImportError as exc:
        raise ImportError(
            "litellm 패키지가 설치되어 있지 않습니다. 'pip install -r requirements.txt'를 실행해주세요."
        ) from exc

    request_prompt = build_ai_request_prompt(full_prompt, mode, placeholders)
    kwargs: dict[str, Any] = {
        "model": resolved_model,
        "messages": [{"role": "user", "content": request_prompt}],
    }

    if provider == "Ollama (로컬)":
        kwargs["api_base"] = OLLAMA_API_BASE
        kwargs["format"] = "json"
    else:
        kwargs["api_key"] = resolved_key
        if provider in {"OpenAI", "Gemini"}:
            kwargs["response_format"] = {"type": "json_object"}

    try:
        response = litellm.completion(**kwargs)
    except Exception as exc:
        raise _translate_llm_error(exc, provider=provider) from exc

    response_text = ""
    try:
        response_text = response.choices[0].message.content or ""
    except (AttributeError, IndexError, TypeError):
        response_text = str(response)

    return parse_ai_json_response(response_text, mode=mode, placeholders=placeholders)


def generate_document_json_ollama(
    full_prompt: str,
    mode: str,
    placeholders: list[str] | None = None,
    model: str = DEFAULT_OLLAMA_MODEL,
) -> dict[str, Any]:
    """로컬 Ollama 서버를 호출해 문서 생성용 구조화 JSON 데이터를 반환한다."""
    return generate_document_json(
        full_prompt=full_prompt,
        mode=mode,
        api_key=None,
        placeholders=placeholders,
        model=model,
        provider="Ollama (로컬)",
    )
