"""AI JSON 응답 기반 Word(.docx) 및 PowerPoint(.pptx) 문서 생성·양식 채우기 모듈."""

from __future__ import annotations

from datetime import datetime
from pathlib import Path
import re
from typing import Any

_PLACEHOLDER_PATTERN = re.compile(r"\{\{(.*?)\}\}")
_INVALID_FILENAME_CHARS_RE = re.compile(r'[<>:"/\\|?*\x00-\x1f]')


def _sanitize_filename(name: str, fallback: str = "생성된_문서") -> str:
    cleaned = _INVALID_FILENAME_CHARS_RE.sub("_", (name or "").strip()).strip(". ")
    return cleaned[:80] if cleaned else fallback


def _timestamp_str() -> str:
    return datetime.now().strftime("%Y%m%d_%H%M%S")


def _replace_placeholders_in_paragraph(paragraph: object, replacements: dict[str, str]) -> int:
    """문단 내 `{{태그}}`를 run 서식(폰트/크기/굵기/색상)을 유지한 채 치환한다.

    `{{태그}}`가 여러 개의 run으로 쪼개져 저장된 경우에도 첫 번째 겹치는 run의 서식을
    유지하면서 정확하게 치환한다.
    """
    full_text = getattr(paragraph, "text", "") or ""
    if "{{" not in full_text:
        return 0

    runs = list(getattr(paragraph, "runs", []))
    if not runs:
        return 0

    matches = [
        match
        for match in _PLACEHOLDER_PATTERN.finditer(full_text)
        if match.group(1).strip() in replacements
    ]
    if not matches:
        return 0

    # 각 run의 [start, end) 문자 인덱스 범위 계산
    run_spans: list[tuple[int, int, object]] = []
    cursor = 0
    for run in runs:
        run_text = getattr(run, "text", "") or ""
        next_cursor = cursor + len(run_text)
        run_spans.append((cursor, next_cursor, run))
        cursor = next_cursor

    # 뒤에서부터 치환해 앞쪽 문자 인덱스 오프셋이 밀리지 않도록 처리
    replaced_count = 0
    for match in reversed(matches):
        key = match.group(1).strip()
        replacement_text = replacements.get(key, "")
        m_start, m_end = match.start(), match.end()

        first_overlapping = True
        for idx, (r_start, r_end, run) in enumerate(run_spans):
            if r_end <= m_start or r_start >= m_end:
                continue

            cur_text = getattr(run, "text", "") or ""
            local_start = max(0, m_start - r_start)
            local_end = min(len(cur_text), m_end - r_start)

            if first_overlapping:
                new_text = cur_text[:local_start] + replacement_text + cur_text[local_end:]
                first_overlapping = False
            else:
                new_text = cur_text[:local_start] + cur_text[local_end:]

            run.text = new_text  # type: ignore[attr-defined]
            run_spans[idx] = (r_start, r_start + len(new_text), run)

        replaced_count += 1

    return replaced_count


def _replace_in_docx_table(table: object, replacements: dict[str, str]) -> int:
    count = 0
    for row in table.rows:  # type: ignore[attr-defined]
        for cell in row.cells:
            for paragraph in cell.paragraphs:
                count += _replace_placeholders_in_paragraph(paragraph, replacements)
            for nested_table in cell.tables:
                count += _replace_in_docx_table(nested_table, replacements)
    return count


def _replace_in_pptx_shape(shape: object, replacements: dict[str, str]) -> int:
    count = 0
    if getattr(shape, "has_text_frame", False):
        for paragraph in shape.text_frame.paragraphs:  # type: ignore[attr-defined]
            count += _replace_placeholders_in_paragraph(paragraph, replacements)

    if getattr(shape, "has_table", False):
        for row in shape.table.rows:  # type: ignore[attr-defined]
            for cell in row.cells:
                if cell.text_frame:
                    for paragraph in cell.text_frame.paragraphs:
                        count += _replace_placeholders_in_paragraph(paragraph, replacements)

    if hasattr(shape, "shapes"):
        for child_shape in shape.shapes:  # type: ignore[attr-defined]
            count += _replace_in_pptx_shape(child_shape, replacements)

    return count


def _save_office_document(doc_or_prs: object, output_path: Path) -> Path:
    """Word/PowerPoint 문서를 저장하며 파일 잠금(PermissionError) 시 안내 메시지를 반환한다."""
    try:
        doc_or_prs.save(str(output_path))  # type: ignore[attr-defined]
    except PermissionError as exc:
        raise PermissionError(
            f"파일이 열려 있습니다. 파일을 닫은 후 다시 시도해 주세요.\n({output_path})"
        ) from exc
    return output_path


def _append_content_to_docx(doc: object, data: dict[str, Any]) -> None:
    """`Document` 객체 끝에 제목, 부제목, 섹션(본문·불릿·표)을 추가한다."""
    from docx.shared import RGBColor

    title = str(data.get("document_title") or "AI_생성_문서").strip()
    subtitle = str(data.get("subtitle") or "").strip()
    sections = data.get("sections") or []

    doc.add_heading(title, level=0)  # type: ignore[attr-defined]

    if subtitle:
        sub_para = doc.add_paragraph()  # type: ignore[attr-defined]
        sub_run = sub_para.add_run(subtitle)
        sub_run.italic = True
        sub_run.font.color.rgb = RGBColor(0x55, 0x55, 0x55)

    for section in sections:
        if not isinstance(section, dict):
            continue

        heading = str(section.get("heading") or "").strip()
        if heading:
            doc.add_heading(heading, level=1)  # type: ignore[attr-defined]

        paragraph_text = str(section.get("paragraph") or "").strip()
        if paragraph_text:
            doc.add_paragraph(paragraph_text)  # type: ignore[attr-defined]

        bullets = section.get("bullets") or []
        if isinstance(bullets, list):
            for item in bullets:
                item_text = str(item or "").strip()
                if item_text:
                    doc.add_paragraph(item_text, style="List Bullet")  # type: ignore[attr-defined]

        table_data = section.get("table")
        if isinstance(table_data, dict):
            headers = [str(h) for h in (table_data.get("headers") or [])]
            rows = table_data.get("rows") or []
            col_count = max(
                len(headers),
                max((len(r) for r in rows if isinstance(r, list)), default=0),
            )
            if col_count > 0 and (headers or rows):
                total_rows = (1 if headers else 0) + len(rows)
                table = doc.add_table(rows=total_rows, cols=col_count)  # type: ignore[attr-defined]
                table.style = "Table Grid"

                row_offset = 0
                if headers:
                    for col_idx, header_text in enumerate(headers):
                        cell = table.cell(0, col_idx)
                        cell.text = ""
                        run = cell.paragraphs[0].add_run(header_text)
                        run.bold = True
                    row_offset = 1

                for r_idx, row_values in enumerate(rows):
                    if not isinstance(row_values, list):
                        continue
                    for col_idx in range(min(col_count, len(row_values))):
                        table.cell(r_idx + row_offset, col_idx).text = str(row_values[col_idx])

                doc.add_paragraph()  # type: ignore[attr-defined]


def write_freeform_docx(data: dict[str, Any], output_dir: Path) -> Path:
    """모드 1 JSON 데이터를 바탕으로 새 Word(.docx) 문서를 생성해 저장한다."""
    try:
        from docx import Document
    except ImportError as exc:
        raise ImportError(
            "python-docx 패키지가 설치되어 있지 않습니다. 'pip install -r requirements.txt'를 실행해주세요."
        ) from exc

    output_dir.mkdir(parents=True, exist_ok=True)
    title = str(data.get("document_title") or "AI_생성_문서").strip()

    doc = Document()
    _append_content_to_docx(doc, data)

    filename = f"{_sanitize_filename(title)}_{_timestamp_str()}.docx"
    output_path = output_dir / filename
    return _save_office_document(doc, output_path)


def _append_content_to_pptx(prs: object, data: dict[str, Any]) -> None:
    """`Presentation` 객체 끝에 표지 슬라이드 및 섹션별 본문 슬라이드를 추가한다."""
    from pptx.util import Inches, Pt

    title = str(data.get("document_title") or "AI_생성_발표자료").strip()
    subtitle = str(data.get("subtitle") or "").strip()
    sections = data.get("sections") or []

    # 표지 슬라이드
    cover_layout = prs.slide_layouts[0]  # type: ignore[attr-defined]
    cover_slide = prs.slides.add_slide(cover_layout)  # type: ignore[attr-defined]
    if cover_slide.shapes.title is not None:
        cover_slide.shapes.title.text = title
    if len(cover_slide.placeholders) > 1:
        cover_slide.placeholders[1].text = subtitle

    # 본문 슬라이드
    for section in sections:
        if not isinstance(section, dict):
            continue

        heading = str(section.get("heading") or "").strip()
        bullets = [str(b).strip() for b in (section.get("bullets") or []) if str(b).strip()]
        paragraph_text = str(section.get("paragraph") or "").strip()
        table_data = section.get("table")
        speaker_note = str(section.get("speaker_note") or "").strip()

        has_table = isinstance(table_data, dict) and bool(
            table_data.get("headers") or table_data.get("rows")
        )

        layout_idx = 1 if not has_table else 5
        if layout_idx >= len(prs.slide_layouts):  # type: ignore[attr-defined]
            layout_idx = 0
        slide = prs.slides.add_slide(prs.slide_layouts[layout_idx])  # type: ignore[attr-defined]

        if slide.shapes.title is not None:
            slide.shapes.title.text = heading or title

        if not has_table and len(slide.placeholders) > 1:
            body_tf = slide.placeholders[1].text_frame
            body_tf.clear()
            lines = bullets if bullets else ([paragraph_text] if paragraph_text else [])
            for idx, line in enumerate(lines):
                p = body_tf.paragraphs[0] if idx == 0 else body_tf.add_paragraph()
                p.text = line
                p.level = 0
                p.font.size = Pt(18)
        elif has_table:
            content_lines = bullets if bullets else ([paragraph_text] if paragraph_text else [])
            top_for_table = Inches(1.6)
            if content_lines:
                tb = slide.shapes.add_textbox(Inches(0.6), Inches(1.4), Inches(8.8), Inches(1.8))
                tf = tb.text_frame
                tf.word_wrap = True
                for idx, line in enumerate(content_lines[:4]):
                    p = tf.paragraphs[0] if idx == 0 else tf.add_paragraph()
                    p.text = f"• {line}"
                    p.font.size = Pt(15)
                top_for_table = Inches(3.3)

            headers = [str(h) for h in (table_data.get("headers") or [])]
            rows = table_data.get("rows") or []
            col_count = max(
                len(headers),
                max((len(r) for r in rows if isinstance(r, list)), default=0),
            )
            if col_count > 0:
                total_rows = (1 if headers else 0) + len(rows)
                row_height = Inches(min(3.5, 0.45 * max(total_rows, 1)))
                tbl_shape = slide.shapes.add_table(
                    total_rows, col_count, Inches(0.6), top_for_table, Inches(8.8), row_height
                )
                tbl = tbl_shape.table
                row_offset = 0
                if headers:
                    for c_idx, h_text in enumerate(headers):
                        cell = tbl.cell(0, c_idx)
                        cell.text = h_text
                        for p in cell.text_frame.paragraphs:
                            p.font.bold = True
                            p.font.size = Pt(12)
                    row_offset = 1
                for r_idx, row_vals in enumerate(rows):
                    if not isinstance(row_vals, list):
                        continue
                    for c_idx in range(min(col_count, len(row_vals))):
                        cell = tbl.cell(r_idx + row_offset, c_idx)
                        cell.text = str(row_vals[c_idx])
                        for p in cell.text_frame.paragraphs:
                            p.font.size = Pt(12)

        if speaker_note:
            notes_slide = slide.notes_slide
            notes_slide.notes_text_frame.text = speaker_note


def write_freeform_pptx(data: dict[str, Any], output_dir: Path) -> Path:
    """모드 1 JSON 데이터를 바탕으로 새 PowerPoint(.pptx) 문서를 생성해 저장한다."""
    try:
        from pptx import Presentation
    except ImportError as exc:
        raise ImportError(
            "python-pptx 패키지가 설치되어 있지 않습니다. 'pip install -r requirements.txt'를 실행해주세요."
        ) from exc

    output_dir.mkdir(parents=True, exist_ok=True)
    title = str(data.get("document_title") or "AI_생성_발표자료").strip()

    prs = Presentation()
    _append_content_to_pptx(prs, data)

    filename = f"{_sanitize_filename(title)}_{_timestamp_str()}.pptx"
    output_path = output_dir / filename
    return _save_office_document(prs, output_path)


def append_to_existing_docx(target_path: Path, data: dict[str, Any]) -> Path:
    """기존 `.docx` 파일을 열어 페이지 나누기 후 AI 생성 섹션·표를 끝에 이어 붙인다."""
    try:
        from docx import Document
    except ImportError as exc:
        raise ImportError(
            "python-docx 패키지가 설치되어 있지 않습니다. 'pip install -r requirements.txt'를 실행해주세요."
        ) from exc

    if not target_path.exists() or not target_path.is_file():
        raise FileNotFoundError(f"이어 붙일 대상 파일을 찾을 수 없습니다: {target_path}")

    doc = Document(str(target_path))
    doc.add_page_break()
    _append_content_to_docx(doc, data)
    return _save_office_document(doc, target_path)


def append_to_existing_pptx(target_path: Path, data: dict[str, Any]) -> Path:
    """기존 `.pptx` 파일을 열어 끝에 AI 생성 슬라이드를 이어 붙인다."""
    try:
        from pptx import Presentation
    except ImportError as exc:
        raise ImportError(
            "python-pptx 패키지가 설치되어 있지 않습니다. 'pip install -r requirements.txt'를 실행해주세요."
        ) from exc

    if not target_path.exists() or not target_path.is_file():
        raise FileNotFoundError(f"이어 붙일 대상 파일을 찾을 수 없습니다: {target_path}")

    prs = Presentation(str(target_path))
    _append_content_to_pptx(prs, data)
    return _save_office_document(prs, target_path)


def fill_template_docx(
    template_path: Path,
    replacements: dict[str, str],
    output_dir: Path,
    overwrite_original: bool = False,
) -> Path:
    """모드 2: 기존 `.docx` 양식의 서식을 유지한 채 `{{태그}}`를 치환해 저장한다."""
    try:
        from docx import Document
    except ImportError as exc:
        raise ImportError(
            "python-docx 패키지가 설치되어 있지 않습니다. 'pip install -r requirements.txt'를 실행해주세요."
        ) from exc

    doc = Document(str(template_path))

    for paragraph in doc.paragraphs:
        _replace_placeholders_in_paragraph(paragraph, replacements)

    for table in doc.tables:
        _replace_in_docx_table(table, replacements)

    for section in doc.sections:
        for container in (section.header, section.footer):
            for paragraph in container.paragraphs:
                _replace_placeholders_in_paragraph(paragraph, replacements)
            for table in container.tables:
                _replace_in_docx_table(table, replacements)

    if overwrite_original:
        output_path = template_path
    else:
        output_dir.mkdir(parents=True, exist_ok=True)
        out_name = f"{_sanitize_filename(template_path.stem)}_완성_{_timestamp_str()}.docx"
        output_path = output_dir / out_name
    return _save_office_document(doc, output_path)


def fill_template_pptx(
    template_path: Path,
    replacements: dict[str, str],
    output_dir: Path,
    overwrite_original: bool = False,
) -> Path:
    """모드 2: 기존 `.pptx` 양식의 서식을 유지한 채 `{{태그}}`를 치환해 저장한다."""
    try:
        from pptx import Presentation
    except ImportError as exc:
        raise ImportError(
            "python-pptx 패키지가 설치되어 있지 않습니다. 'pip install -r requirements.txt'를 실행해주세요."
        ) from exc

    prs = Presentation(str(template_path))

    for slide in prs.slides:
        for shape in slide.shapes:
            _replace_in_pptx_shape(shape, replacements)

    if overwrite_original:
        output_path = template_path
    else:
        output_dir.mkdir(parents=True, exist_ok=True)
        out_name = f"{_sanitize_filename(template_path.stem)}_완성_{_timestamp_str()}.pptx"
        output_path = output_dir / out_name
    return _save_office_document(prs, output_path)


def _set_paragraphs_text_preserve_format(paragraphs: list[object], new_text: str) -> None:
    """셀 내부 문단의 기존 폰트·정렬 서식을 유지하면서 텍스트를 교체한다."""
    if not paragraphs:
        return

    first_para = paragraphs[0]
    runs = list(getattr(first_para, "runs", []))
    if runs:
        runs[0].text = new_text  # type: ignore[attr-defined]
        for extra_run in runs[1:]:
            extra_run.text = ""  # type: ignore[attr-defined]
    elif hasattr(first_para, "add_run"):
        first_para.add_run(new_text)  # type: ignore[attr-defined]
    else:
        first_para.text = new_text  # type: ignore[attr-defined]

    for extra_para in paragraphs[1:]:
        for run in getattr(extra_para, "runs", []):
            run.text = ""


def fill_template_auto_table_docx(
    template_path: Path,
    replacements: dict[str, str],
    cell_mappings: dict[str, list[Any]],
    output_dir: Path,
    overwrite_original: bool = False,
) -> Path:
    """모드 2(auto_table): `.docx` 표의 감지된 빈 셀 좌표에 서식을 유지하며 값을 채운다."""
    try:
        from docx import Document
    except ImportError as exc:
        raise ImportError(
            "python-docx 패키지가 설치되어 있지 않습니다. 'pip install -r requirements.txt'를 실행해주세요."
        ) from exc

    doc = Document(str(template_path))

    for field_name, targets in cell_mappings.items():
        value = replacements.get(field_name, "")
        for target in targets:
            t_idx = target.table_index
            r_idx = target.row_index
            c_idx = target.col_index
            if 0 <= t_idx < len(doc.tables):
                table = doc.tables[t_idx]
                if 0 <= r_idx < len(table.rows) and 0 <= c_idx < len(table.rows[r_idx].cells):
                    cell = table.cell(r_idx, c_idx)
                    _set_paragraphs_text_preserve_format(list(cell.paragraphs), value)

    if overwrite_original:
        output_path = template_path
    else:
        output_dir.mkdir(parents=True, exist_ok=True)
        out_name = f"{_sanitize_filename(template_path.stem)}_완성_{_timestamp_str()}.docx"
        output_path = output_dir / out_name
    return _save_office_document(doc, output_path)


def fill_template_auto_table_pptx(
    template_path: Path,
    replacements: dict[str, str],
    cell_mappings: dict[str, list[Any]],
    output_dir: Path,
    overwrite_original: bool = False,
) -> Path:
    """모드 2(auto_table): `.pptx` 표의 감지된 빈 셀 좌표에 서식을 유지하며 값을 채운다."""
    try:
        from pptx import Presentation
    except ImportError as exc:
        raise ImportError(
            "python-pptx 패키지가 설치되어 있지 않습니다. 'pip install -r requirements.txt'를 실행해주세요."
        ) from exc

    def _iter_tables(shape: object):
        if getattr(shape, "has_table", False):
            yield shape.table  # type: ignore[attr-defined]
        if hasattr(shape, "shapes"):
            for child in shape.shapes:  # type: ignore[attr-defined]
                yield from _iter_tables(child)

    prs = Presentation(str(template_path))

    slide_tables: dict[int, list[object]] = {}
    for s_idx, slide in enumerate(prs.slides):
        tables_on_slide: list[object] = []
        for shape in slide.shapes:
            tables_on_slide.extend(_iter_tables(shape))
        slide_tables[s_idx] = tables_on_slide

    for field_name, targets in cell_mappings.items():
        value = replacements.get(field_name, "")
        for target in targets:
            s_idx = target.slide_index if target.slide_index is not None else 0
            t_idx = target.table_index
            r_idx = target.row_index
            c_idx = target.col_index
            tables = slide_tables.get(s_idx, [])
            if 0 <= t_idx < len(tables):
                table = tables[t_idx]
                if 0 <= r_idx < len(table.rows) and 0 <= c_idx < len(table.rows[r_idx].cells):  # type: ignore[attr-defined]
                    cell = table.cell(r_idx, c_idx)  # type: ignore[attr-defined]
                    if cell.text_frame:
                        _set_paragraphs_text_preserve_format(list(cell.text_frame.paragraphs), value)
                    else:
                        cell.text = value

    if overwrite_original:
        output_path = template_path
    else:
        output_dir.mkdir(parents=True, exist_ok=True)
        out_name = f"{_sanitize_filename(template_path.stem)}_완성_{_timestamp_str()}.pptx"
        output_path = output_dir / out_name
    return _save_office_document(prs, output_path)


def generate_document_file(
    data: dict[str, Any],
    output_format: str,
    output_dir: Path,
    mode: str = "모드 1",
    template_path: Path | None = None,
    scan_mode: str = "tag",
    cell_mappings: dict[str, list[Any]] | None = None,
    save_mode: str = "새 파일로 저장 (원본 보호 - 기본값)",
    append_target_path: Path | None = None,
) -> Path:
    """모드·저장 방식·출력 형식에 맞춰 최종 `.docx` 또는 `.pptx` 파일을 생성·저장한다."""
    if save_mode.startswith("기존 파일에 이어서 추가하기"):
        if append_target_path is None:
            raise ValueError("이어서 추가할 대상 파일(.docx 또는 .pptx)을 선택해주세요.")
        append_data = data
        if mode == "모드 2" and "sections" not in data:
            append_data = {
                "document_title": "AI 양식 작성 결과",
                "subtitle": "",
                "sections": [
                    {
                        "heading": "작성 항목 요약",
                        "bullets": [f"{k}: {v}" for k, v in data.items()],
                    }
                ],
            }
        suffix = append_target_path.suffix.lower()
        if suffix == ".docx":
            return append_to_existing_docx(append_target_path, append_data)
        if suffix == ".pptx":
            return append_to_existing_pptx(append_target_path, append_data)
        raise ValueError(f"이어서 추가하기는 .docx 또는 .pptx 파일만 지원합니다: {suffix}")

    overwrite_original = save_mode.startswith("원본 파일에 직접 덮어쓰기")

    if mode == "모드 2":
        if template_path is None:
            raise ValueError("양식 채우기 모드에서는 원본 양식 파일 경로가 필요합니다.")
        replacements = {str(k): "" if v is None else str(v) for k, v in data.items()}
        suffix = template_path.suffix.lower()

        if scan_mode == "auto_table":
            mappings = cell_mappings or {}
            if suffix == ".docx":
                return fill_template_auto_table_docx(
                    template_path, replacements, mappings, output_dir, overwrite_original=overwrite_original
                )
            if suffix == ".pptx":
                return fill_template_auto_table_pptx(
                    template_path, replacements, mappings, output_dir, overwrite_original=overwrite_original
                )
            raise ValueError(f"지원하지 않는 양식 확장자입니다: {suffix}")

        if suffix == ".docx":
            return fill_template_docx(
                template_path, replacements, output_dir, overwrite_original=overwrite_original
            )
        if suffix == ".pptx":
            return fill_template_pptx(
                template_path, replacements, output_dir, overwrite_original=overwrite_original
            )
        raise ValueError(f"지원하지 않는 양식 확장자입니다: {suffix}")

    if overwrite_original:
        raise ValueError("'원본 파일에 직접 덮어쓰기'는 양식 채우기 모드(모드 2)에서만 사용할 수 있습니다.")

    if "pptx" in output_format.lower():
        return write_freeform_pptx(data, output_dir)
    return write_freeform_docx(data, output_dir)
