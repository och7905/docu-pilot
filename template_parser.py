"""양식 템플릿(.docx, .pptx) 플레이스홀더(`{{태그}}`) 스캐너 모듈."""

from __future__ import annotations

from pathlib import Path
import re
from typing import Iterable

PLACEHOLDER_PATTERN = re.compile(r"\{\{(.*?)\}\}")


def _extract_tags_from_text(text: str) -> list[str]:
    """문자열에서 `{{항목명}}` 형태의 태그를 추출해 공백 제거 후 반환한다."""
    if not text:
        return []
    tags: list[str] = []
    for match in PLACEHOLDER_PATTERN.findall(text):
        cleaned = match.strip()
        if cleaned:
            tags.append(cleaned)
    return tags


def _deduplicate_preserve_order(tags: Iterable[str]) -> list[str]:
    """추출 순서를 유지하면서 중복 태그를 제거한다."""
    return list(dict.fromkeys(tags))


def _collect_docx_table_tags(table: object, collected: list[str]) -> None:
    """Word 표(중첩 표 포함)의 모든 셀에서 플레이스홀더를 수집한다."""
    for row in table.rows:  # type: ignore[attr-defined]
        for cell in row.cells:
            for paragraph in cell.paragraphs:
                collected.extend(_extract_tags_from_text(paragraph.text))
            for nested_table in cell.tables:
                _collect_docx_table_tags(nested_table, collected)


def extract_placeholders_from_docx(docx_path: Path) -> list[str]:
    """`.docx` 파일의 일반 문단, 표, 머리글/바닥글에서 `{{태그}}`를 추출한다."""
    try:
        from docx import Document
    except ImportError as exc:
        raise ImportError(
            "python-docx 패키지가 설치되어 있지 않습니다. 'pip install -r requirements.txt'를 실행해주세요."
        ) from exc

    doc = Document(str(docx_path))
    collected: list[str] = []

    for paragraph in doc.paragraphs:
        collected.extend(_extract_tags_from_text(paragraph.text))

    for table in doc.tables:
        _collect_docx_table_tags(table, collected)

    for section in doc.sections:
        for container in (section.header, section.footer):
            for paragraph in container.paragraphs:
                collected.extend(_extract_tags_from_text(paragraph.text))
            for table in container.tables:
                _collect_docx_table_tags(table, collected)

    return _deduplicate_preserve_order(collected)


def _collect_pptx_shape_tags(shape: object, collected: list[str]) -> None:
    """PowerPoint 도형(텍스트 박스, 표, 그룹 도형)에서 플레이스홀더를 수집한다."""
    if getattr(shape, "has_text_frame", False):
        for paragraph in shape.text_frame.paragraphs:  # type: ignore[attr-defined]
            collected.extend(_extract_tags_from_text(paragraph.text))

    if getattr(shape, "has_table", False):
        for row in shape.table.rows:  # type: ignore[attr-defined]
            for cell in row.cells:
                if cell.text_frame:
                    for paragraph in cell.text_frame.paragraphs:
                        collected.extend(_extract_tags_from_text(paragraph.text))
                else:
                    collected.extend(_extract_tags_from_text(cell.text))

    if hasattr(shape, "shapes"):
        for child_shape in shape.shapes:  # type: ignore[attr-defined]
            _collect_pptx_shape_tags(child_shape, collected)


def extract_placeholders_from_pptx(pptx_path: Path) -> list[str]:
    """`.pptx` 파일의 모든 슬라이드 내 텍스트 박스 및 표에서 `{{태그}}`를 추출한다."""
    try:
        from pptx import Presentation
    except ImportError as exc:
        raise ImportError(
            "python-pptx 패키지가 설치되어 있지 않습니다. 'pip install -r requirements.txt'를 실행해주세요."
        ) from exc

    prs = Presentation(str(pptx_path))
    collected: list[str] = []

    for slide in prs.slides:
        for shape in slide.shapes:
            _collect_pptx_shape_tags(shape, collected)

    return _deduplicate_preserve_order(collected)


def extract_placeholders(template_path: str | Path) -> list[str]:
    """양식 파일(`.docx` 또는 `.pptx`)에서 중복 없는 `{{태그}}` 목록을 추출한다."""
    path = Path(template_path)
    if not path.exists() or not path.is_file():
        raise FileNotFoundError(f"양식 파일을 찾을 수 없습니다: {path}")

    suffix = path.suffix.lower()
    if suffix == ".docx":
        return extract_placeholders_from_docx(path)
    if suffix == ".pptx":
        return extract_placeholders_from_pptx(path)

    raise ValueError(f"지원하지 않는 양식 파일 형식입니다: {path.suffix} (.docx 또는 .pptx만 지원)")
