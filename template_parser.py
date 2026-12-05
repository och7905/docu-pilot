"""양식 템플릿(.docx, .pptx) 2단계 하이브리드 분석기.

1단계: `{{항목명}}` 플레이스홀더 태그를 우선 스캔한다. (`mode="tag"`)
2단계: 태그가 0개이면 표(Table)의 헤더/라벨 셀 오른쪽(`col+1`) 또는 아래쪽(`row+1`)의
       빈칸을 자동 감지한다. (`mode="auto_table"`)
"""

from __future__ import annotations

from dataclasses import dataclass, field
from pathlib import Path
import re
from typing import Iterable, Literal

PLACEHOLDER_PATTERN = re.compile(r"\{\{(.*?)\}\}")

_BLANK_HINT_TEXTS: frozenset[str] = frozenset(
    {
        "",
        "-",
        "--",
        "---",
        "...",
        "작성란",
        "입력",
        "입력란",
        "기재",
        "기재란",
        "내용 입력",
        "내용입력",
        "(작성)",
        "(입력)",
        "(기재)",
        "o",
        "○",
    }
)


@dataclass(frozen=True)
class TableCellTarget:
    """표 빈칸 자동 감지 모드에서 채워 넣을 셀 위치 좌표."""

    label: str
    table_index: int
    row_index: int
    col_index: int
    slide_index: int | None = None


@dataclass(frozen=True)
class TemplateAnalysisResult:
    """양식 파일 분석 결과."""

    template_path: Path
    scan_mode: Literal["tag", "auto_table"]
    fields: list[str] = field(default_factory=list)
    cell_mappings: dict[str, list[TableCellTarget]] = field(default_factory=dict)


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


def _normalize_label_text(raw_text: str) -> str:
    """표 헤더/라벨 텍스트를 깔끔한 항목명으로 정규화한다.

    예: `"사 용 목 적 :"` -> `"사용목적"`
    """
    collapsed = " ".join((raw_text or "").split())
    # 한글 음절 사이의 불필요한 띄어쓰기 제거 ("사 용 목 적" -> "사용목적")
    collapsed = re.sub(r"(?<=[가-힣])\s+(?=[가-힣])", "", collapsed)
    cleaned = collapsed.strip(" :：*•·\t\r\n")
    return cleaned


def _is_blank_or_placeholder_cell(raw_text: str) -> bool:
    """셀이 비어 있거나 '작성란', '입력' 등 기본 안내 문구만 있는지 판별한다."""
    normalized = " ".join((raw_text or "").split()).strip().lower()
    if normalized in _BLANK_HINT_TEXTS:
        return True
    # 밑줄/공백만으로 구성된 빈칸 표시 (예: "____")
    if re.fullmatch(r"[_\s.\-·]+", normalized):
        return True
    return False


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


def _scan_table_blank_cells(
    table: object,
    table_index: int,
    slide_index: int | None,
    fields: list[str],
    cell_mappings: dict[str, list[TableCellTarget]],
    claimed_target_tcs: set[object],
) -> None:
    """단일 표(`docx` 또는 `pptx`)에서 라벨 셀 옆/아래의 빈칸을 찾아 매핑한다."""
    rows = list(table.rows)  # type: ignore[attr-defined]
    visited_label_tcs: set[object] = set()

    for r_idx, row in enumerate(rows):
        cells = list(row.cells)
        for c_idx, cell in enumerate(cells):
            cell_tc = getattr(cell, "_tc", None)
            if cell_tc is not None:
                if cell_tc in visited_label_tcs:
                    continue
                visited_label_tcs.add(cell_tc)

            raw_text = getattr(cell, "text", "") or ""
            if _is_blank_or_placeholder_cell(raw_text):
                continue

            label = _normalize_label_text(raw_text)
            if not label or len(label) > 30:
                continue

            # 오른쪽(col + 1) 또는 아래쪽(row + 1) 빈 셀 탐색
            candidates: list[tuple[int, int, object]] = []
            if c_idx + 1 < len(cells):
                candidates.append((r_idx, c_idx + 1, cells[c_idx + 1]))
            if r_idx + 1 < len(rows):
                next_row_cells = list(rows[r_idx + 1].cells)
                if c_idx < len(next_row_cells):
                    candidates.append((r_idx + 1, c_idx, next_row_cells[c_idx]))

            for t_row, t_col, target_cell in candidates:
                target_tc = getattr(target_cell, "_tc", None)
                if cell_tc is not None and target_tc is cell_tc:
                    continue  # 동일 병합 셀 내부 건너뛰기
                if target_tc is not None and target_tc in claimed_target_tcs:
                    continue

                target_text = getattr(target_cell, "text", "") or ""
                if not _is_blank_or_placeholder_cell(target_text):
                    continue

                if target_tc is not None:
                    claimed_target_tcs.add(target_tc)

                field_name = label
                if field_name in cell_mappings:
                    suffix_num = 2
                    while f"{label}_{suffix_num}" in cell_mappings:
                        suffix_num += 1
                    field_name = f"{label}_{suffix_num}"

                fields.append(field_name)
                cell_mappings[field_name] = [
                    TableCellTarget(
                        label=field_name,
                        table_index=table_index,
                        row_index=t_row,
                        col_index=t_col,
                        slide_index=slide_index,
                    )
                ]
                break


def _detect_auto_table_fields_docx(docx_path: Path) -> tuple[list[str], dict[str, list[TableCellTarget]]]:
    from docx import Document

    doc = Document(str(docx_path))
    fields: list[str] = []
    cell_mappings: dict[str, list[TableCellTarget]] = {}
    claimed_tcs: set[object] = set()

    for t_idx, table in enumerate(doc.tables):
        _scan_table_blank_cells(
            table=table,
            table_index=t_idx,
            slide_index=None,
            fields=fields,
            cell_mappings=cell_mappings,
            claimed_target_tcs=claimed_tcs,
        )

    return fields, cell_mappings


def _iter_pptx_tables_in_shape(shape: object) -> Iterable[object]:
    if getattr(shape, "has_table", False):
        yield shape.table  # type: ignore[attr-defined]
    if hasattr(shape, "shapes"):
        for child in shape.shapes:  # type: ignore[attr-defined]
            yield from _iter_pptx_tables_in_shape(child)


def _detect_auto_table_fields_pptx(pptx_path: Path) -> tuple[list[str], dict[str, list[TableCellTarget]]]:
    from pptx import Presentation

    prs = Presentation(str(pptx_path))
    fields: list[str] = []
    cell_mappings: dict[str, list[TableCellTarget]] = {}
    claimed_tcs: set[object] = set()

    for s_idx, slide in enumerate(prs.slides):
        slide_table_idx = 0
        for shape in slide.shapes:
            for table in _iter_pptx_tables_in_shape(shape):
                _scan_table_blank_cells(
                    table=table,
                    table_index=slide_table_idx,
                    slide_index=s_idx,
                    fields=fields,
                    cell_mappings=cell_mappings,
                    claimed_target_tcs=claimed_tcs,
                )
                slide_table_idx += 1

    return fields, cell_mappings


def analyze_template(template_path: str | Path) -> TemplateAnalysisResult:
    """양식 파일을 2단계 하이브리드로 분석한다.

    1) `{{태그}}`가 1개 이상 있으면 `scan_mode="tag"` 반환
    2) `{{태그}}`가 없으면 표 빈칸을 자동 스캔해 `scan_mode="auto_table"` 반환
    """
    path = Path(template_path)
    if not path.exists() or not path.is_file():
        raise FileNotFoundError(f"양식 파일을 찾을 수 없습니다: {path}")

    suffix = path.suffix.lower()
    if suffix not in {".docx", ".pptx"}:
        raise ValueError(f"지원하지 않는 양식 파일 형식입니다: {path.suffix} (.docx 또는 .pptx만 지원)")

    tags = extract_placeholders(path)
    if tags:
        return TemplateAnalysisResult(
            template_path=path,
            scan_mode="tag",
            fields=tags,
            cell_mappings={},
        )

    if suffix == ".docx":
        fields, mappings = _detect_auto_table_fields_docx(path)
    else:
        fields, mappings = _detect_auto_table_fields_pptx(path)

    return TemplateAnalysisResult(
        template_path=path,
        scan_mode="auto_table",
        fields=fields,
        cell_mappings=mappings,
    )
