"""페르소나(문서 규칙) 관리 및 프롬프트 조립 모듈.

`00_페르소나_설정` 폴더의 마크다운(.md) 프리셋 파일을 관리하고,
출력 형식·페르소나·사용자 요구사항·참고자료 목록을 조합해 최종 프롬프트를 생성한다.
"""

from __future__ import annotations

from dataclasses import dataclass, field
import json
import os
from pathlib import Path
import subprocess
import sys

DEFAULT_PERSONA_PRESETS: dict[str, str] = {
    "01_비즈니스_보고서.md": """# 페르소나: 비즈니스 보고서 전문가

## 역할 및 톤앤매너
- 의사결정자가 핵심을 빠르게 파악할 수 있도록 간결하고 명확한 비즈니스 문체를 사용합니다.
- 추상적인 표현을 피하고, 참고자료에 근거한 사실·수치·핵심 요점을 중심으로 작성합니다.

## 작성 규칙
1. **결론 우선(두괄식) 구조**: 각 섹션의 첫 문단이나 요약에서 핵심 결론을 먼저 제시합니다.
2. **개조식 작성**: 장문의 서술형 대신 핵심 키워드 중심의 개조식 항목(`-`, `•`)으로 정리합니다.
3. **표와 목차 적극 활용**: 비교 데이터, 일정, 현황 정리는 마크다운 표(Table)로 구조화하고 문서 상단에 목차를 포함합니다.
4. **실행 가능성 강조**: 보고서 마지막에는 향후 추진 계획(Action Item)과 기대 효과를 명확히 제시합니다.
""",
    "02_기획서_제안서.md": """# 페르소나: 전략 기획 및 제안서 전문가

## 역할 및 톤앤매너
- 독자(고객, 경영진, 유관 부서)를 설득할 수 있는 논리적이고 신뢰감 있는 톤앤매너를 유지합니다.
- 왜 지금 이 프로젝트가 필요한지 맥락을 분명히 전달합니다.

## 작성 규칙
1. **논리적 4단 구조**:
   - **배경 및 현황**: 시장/내부 상황과 참고자료의 핵심 인사이트 정리
   - **문제 정의**: 해결해야 할 핵심 과제와 원인 분석
   - **해결 방안**: 구체적인 실행 전략, 추진 내용, 차별화 포인트 제시
   - **기대 효과**: 정량적·정성적 성과 목표 및 로드맵 제안
2. **가독성 강화**: 핵심 메시지는 굵게(**강조**) 표시하고, 필요시 비교 표나 단계별 요약을 포함합니다.
3. **근거 기반 서술**: 참고자료의 수치, 사례, 조건을 빠짐없이 반영합니다.
""",
    "03_PPT_발표자료_초안.md": """# 페르소나: 프레젠테이션(PPT) 구성 전문가

## 역할 및 톤앤매너
- 청중이 화면을 한눈에 이해할 수 있도록 짧고 임팩트 있는 문장을 사용합니다.
- 한 슬라이드에는 하나의 핵심 메시지만 담습니다.

## 작성 규칙
1. **슬라이드 단위 구성**: `## 슬라이드 N: [슬라이드 제목]` 형식으로 전체 흐름을 구성합니다.
2. **핵심 불릿 3~4줄 요약**: 본문은 슬라이드당 3~4개의 짧은 불릿 포인트로 압축해 작성합니다.
3. **시각 자료 가이드**: 각 슬라이드에 어울리는 도표, 그래프, 아이콘 배치를 한 줄로 제안합니다.
4. **발표자 노트 포함**: 모든 슬라이드 하단에 `> [발표자 노트]` 형식으로 실제 발표 시 읽을 수 있는 구어체 설명을 추가합니다.
""",
}


@dataclass(frozen=True)
class DocumentExecutionPayload:
    """문서 생성 실행 단계로 전달되는 최종 요청 묶음."""

    output_format: str
    output_dir: Path
    reference_files: list[Path]
    final_prompt: str
    mode: str = "모드 1"
    template_path: Path | None = None
    placeholders: list[str] = field(default_factory=list)
    parsed_reference_text: str = ""
    full_prompt: str = ""


def ensure_default_personas(persona_dir: Path) -> list[str]:
    """`00_페르소나_설정` 폴더에 기본 페르소나 .md 파일 3종을 생성한다.

    이미 파일이 존재하면 덮어쓰지 않고 유지하며, 새로 생성한 파일명 목록을 반환한다.
    """
    persona_dir.mkdir(parents=True, exist_ok=True)
    created_files: list[str] = []

    for filename, content in DEFAULT_PERSONA_PRESETS.items():
        target_path = persona_dir / filename
        if not target_path.exists():
            target_path.write_text(content.strip() + "\n", encoding="utf-8")
            created_files.append(filename)

    return created_files


def list_persona_files(persona_dir: Path) -> list[Path]:
    """`00_페르소나_설정` 폴더 내의 마크다운(.md) 파일 목록을 이름순으로 반환한다."""
    if not persona_dir.exists() or not persona_dir.is_dir():
        return []
    return sorted(
        (
            path
            for path in persona_dir.iterdir()
            if path.is_file() and path.suffix.lower() == ".md"
        ),
        key=lambda p: p.name.lower(),
    )


def read_persona_content(persona_path: Path) -> str:
    """선택한 페르소나 마크다운 파일의 전체 내용을 읽어 반환한다."""
    if not persona_path.exists() or not persona_path.is_file():
        raise FileNotFoundError(f"페르소나 파일을 찾을 수 없습니다: {persona_path}")
    return persona_path.read_text(encoding="utf-8").strip()


def open_file_in_default_editor(file_path: Path) -> None:
    """선택한 파일을 OS 기본 텍스트 에디터(메모장 등)로 연다."""
    if not file_path.exists():
        raise FileNotFoundError(f"열려는 파일이 존재하지 않습니다: {file_path}")

    if sys.platform == "win32":
        os.startfile(str(file_path))  # type: ignore[attr-defined]
    elif sys.platform == "darwin":
        subprocess.Popen(["open", str(file_path)])
    else:
        subprocess.Popen(["xdg-open", str(file_path)])


def build_prompt(
    output_format: str,
    persona_name: str,
    persona_content: str,
    user_topic: str,
    reference_files: list[Path],
    reference_summary: str | None = None,
) -> str:
    """출력 형식, 페르소나 규칙, 사용자 요구사항, 참고자료 요약을 조합해 프롬프트를 생성한다."""
    cleaned_topic = user_topic.strip()
    if not cleaned_topic:
        raise ValueError("작성할 문서 주제 및 핵심 요구사항을 입력해주세요.")

    if reference_files:
        ref_lines = "\n".join(f"- {path.name}" for path in reference_files)
    else:
        ref_lines = "- (첨부된 참고자료 없음)"

    ref_section_lines = [ref_lines]
    if reference_summary:
        ref_section_lines.append(reference_summary)

    prompt_sections = [
        "[문서 생성 요청]",
        f"- 목표 출력 형식: {output_format}",
        f"- 적용 페르소나: {persona_name}",
        "",
        "[작성할 문서 주제 및 핵심 요구사항]",
        cleaned_topic,
        "",
        "[참고자료 파일 목록 (01_참고자료)]",
        *ref_section_lines,
        "",
        "[페르소나 및 문서 작성 규칙]",
        persona_content.strip() if persona_content.strip() else "(지정된 페르소나 규칙 없음)",
        "",
        "[추가 지침]",
        f"- 위 참고자료의 내용을 충실히 반영하여 '{output_format}' 형식에 적합한 구조로 작성해주세요.",
        "- 참고자료에 없는 사실이나 수치는 임의로 지어내지 말고, 확인이 필요한 부분은 표시해주세요.",
    ]
    return "\n".join(prompt_sections).strip() + "\n"


def build_template_fill_prompt(
    output_format: str,
    template_name: str,
    placeholders: list[str],
    user_topic: str,
    reference_files: list[Path],
    persona_name: str | None = None,
    persona_content: str = "",
    reference_summary: str | None = None,
) -> str:
    """양식 채우기(모드 2)용 JSON 응답 구조화 프롬프트를 생성한다."""
    if not placeholders:
        raise ValueError("양식 파일에서 감지된 {{태그}} 항목이 없습니다. 양식을 다시 확인해주세요.")

    ref_lines = (
        "\n".join(f"- {path.name}" for path in reference_files)
        if reference_files
        else "- (첨부된 참고자료 없음)"
    )
    ref_section_lines = [ref_lines]
    if reference_summary:
        ref_section_lines.append(reference_summary)

    tag_lines = "\n".join(f"- {{{{{tag}}}}}" for tag in placeholders)
    json_skeleton = json.dumps(
        {tag: f"<{tag}에 들어갈 내용 작성>" for tag in placeholders},
        ensure_ascii=False,
        indent=2,
    )

    sections = [
        "[양식 채우기 요청]",
        "제공된 참고자료를 바탕으로 아래 양식 항목({{태그}} 목록)에 들어갈 내용을 각각 작성해 줘. 반드시 JSON 형식으로만 응답해 줘.",
        "",
        f"- 대상 양식 파일: {template_name} ({output_format})",
        f"- 참고 페르소나: {persona_name or '선택 안 함'}",
        "",
        "[채워 넣을 양식 항목 ({{태그}} 목록)]",
        tag_lines,
        "",
        "[추가 주제 및 핵심 요구사항]",
        user_topic.strip() if user_topic.strip() else "(별도 추가 요구사항 없음 - 참고자료 중심으로 작성)",
        "",
        "[참고자료 파일 목록 (01_참고자료)]",
        *ref_section_lines,
    ]

    if persona_content.strip():
        sections.extend(
            [
                "",
                "[문체 및 작성 스타일 참고 규칙]",
                persona_content.strip(),
            ]
        )

    sections.extend(
        [
            "",
            "[필수 출력 형식 (JSON Only)]",
            "- 설명 문구, 마크다운 코드블록(```json) 외의 불필요한 텍스트 없이 순수 JSON 객체만 출력해주세요.",
            "- 모든 키(Key)는 아래 예시의 항목명과 정확히 일치해야 합니다.",
            json_skeleton,
        ]
    )
    return "\n".join(sections).strip() + "\n"


def prepare_execution_payload(
    final_prompt: str,
    reference_files: list[Path],
    output_format: str,
    output_dir: Path,
    mode: str = "모드 1",
    template_path: Path | None = None,
    placeholders: list[str] | None = None,
    parsed_reference_text: str = "",
) -> DocumentExecutionPayload:
    """실행 직전 최종 프롬프트와 추출된 참고자료 전체 본문을 결합해 실행 페이로드를 생성한다."""
    cleaned_prompt = final_prompt.strip()
    if not cleaned_prompt:
        raise ValueError("실행할 프롬프트가 비어 있습니다. 먼저 프롬프트를 생성하거나 입력해주세요.")

    cleaned_ref_text = parsed_reference_text.strip()
    if cleaned_ref_text:
        full_prompt = f"{cleaned_prompt}\n\n[참고자료 전체 본문]\n{cleaned_ref_text}"
    else:
        full_prompt = cleaned_prompt

    return DocumentExecutionPayload(
        output_format=output_format,
        output_dir=output_dir,
        reference_files=list(reference_files),
        final_prompt=cleaned_prompt,
        mode=mode,
        template_path=template_path,
        placeholders=list(placeholders or []),
        parsed_reference_text=cleaned_ref_text,
        full_prompt=full_prompt,
    )
