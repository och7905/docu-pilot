"""참고자료 파싱 엔진 모듈.

`01_참고자료` 폴더 내의 `.pdf`, `.docx`, `.pptx`, `.txt`, `.md`, `.csv` 파일에서
텍스트와 표 데이터를 추출해 AI 전달용 단일 문자열로 병합한다.
"""

from __future__ import annotations

from dataclasses import dataclass, field
from pathlib import Path

SUPPORTED_REFERENCE_EXTENSIONS: frozenset[str] = frozenset(
    {".pdf", ".docx", ".pptx", ".txt", ".md", ".csv"}
)


@dataclass(frozen=True)
class ParsedFileInfo:
    """개별 참고자료 파일의 파싱 결과."""

    file_path: Path
    file_name: str
    success: bool
    char_count: int = 0
    text: str = ""
    error: str | None = None


@dataclass(frozen=True)
class ReferenceParseResult:
    """참고자료 폴더 전체 파싱 결과."""

    combined_text: str
    parsed_files: list[ParsedFileInfo] = field(default_factory=list)
    total_chars: int = 0
    success_count: int = 0
    failed_files: list[ParsedFileInfo] = field(default_factory=list)

    def __str__(self) -> str:
        return self.combined_text


def _parse_pdf(file_path: Path) -> str:
    try:
        import fitz  # PyMuPDF
    except ImportError as exc:
        raise ImportError(
            "pymupdf(fitz) 패키지가 설치되어 있지 않습니다. 'pip install -r requirements.txt'를 실행해주세요."
        ) from exc

    pages_text: list[str] = []
    with fitz.open(str(file_path)) as doc:
        if getattr(doc, "is_encrypted", False):
            # 빈 비밀번호로 열리지 않는 암호화 PDF는 명확한 오류 반환
            if not doc.authenticate(""):
                raise PermissionError("암호로 보호된 PDF 파일이어서 텍스트를 추출할 수 없습니다.")

        for page_num, page in enumerate(doc, start=1):
            content = (page.get_text("text") or "").strip()
            if content:
                pages_text.append(f"[페이지 {page_num}]\n{content}")

    return "\n\n".join(pages_text)


def _extract_docx_table_lines(table: object) -> list[str]:
    lines: list[str] = []
    for row in table.rows:  # type: ignore[attr-defined]
        cell_texts: list[str] = []
        for cell in row.cells:
            cleaned = " ".join(cell.text.split())
            cell_texts.append(cleaned)
        if any(cell_texts):
            lines.append(" | ".join(cell_texts))
    return lines


def _parse_docx(file_path: Path) -> str:
    try:
        from docx import Document
    except ImportError as exc:
        raise ImportError(
            "python-docx 패키지가 설치되어 있지 않습니다. 'pip install -r requirements.txt'를 실행해주세요."
        ) from exc

    doc = Document(str(file_path))
    parts: list[str] = []

    for paragraph in doc.paragraphs:
        text = paragraph.text.strip()
        if text:
            parts.append(text)

    for table_idx, table in enumerate(doc.tables, start=1):
        table_lines = _extract_docx_table_lines(table)
        if table_lines:
            parts.append(f"[표 {table_idx}]\n" + "\n".join(table_lines))

    return "\n\n".join(parts)


def _extract_pptx_shape_lines(shape: object, lines: list[str]) -> None:
    if getattr(shape, "has_text_frame", False):
        text = "\n".join(
            p.text.strip()
            for p in shape.text_frame.paragraphs  # type: ignore[attr-defined]
            if p.text.strip()
        )
        if text:
            lines.append(text)

    if getattr(shape, "has_table", False):
        for row in shape.table.rows:  # type: ignore[attr-defined]
            row_cells = [" ".join(cell.text.split()) for cell in row.cells]
            if any(row_cells):
                lines.append(" | ".join(row_cells))

    if hasattr(shape, "shapes"):
        for child in shape.shapes:  # type: ignore[attr-defined]
            _extract_pptx_shape_lines(child, lines)


def _parse_pptx(file_path: Path) -> str:
    try:
        from pptx import Presentation
    except ImportError as exc:
        raise ImportError(
            "python-pptx 패키지가 설치되어 있지 않습니다. 'pip install -r requirements.txt'를 실행해주세요."
        ) from exc

    prs = Presentation(str(file_path))
    slides_text: list[str] = []

    for slide_num, slide in enumerate(prs.slides, start=1):
        lines: list[str] = []
        title_shape = getattr(slide.shapes, "title", None)
        if title_shape is not None and getattr(title_shape, "has_text_frame", False):
            title_text = title_shape.text_frame.text.strip()
            if title_text:
                lines.append(f"제목: {title_text}")

        for shape in slide.shapes:
            if title_shape is not None and shape == title_shape:
                continue
            _extract_pptx_shape_lines(shape, lines)

        if lines:
            slides_text.append(f"[슬라이드 {slide_num}]\n" + "\n".join(lines))

    return "\n\n".join(slides_text)


def _parse_plain_text(file_path: Path) -> str:
    raw_bytes = file_path.read_bytes()
    for encoding in ("utf-8-sig", "utf-8", "cp949", "euc-kr"):
        try:
            return raw_bytes.decode(encoding).strip()
        except UnicodeDecodeError:
            continue
    raise ValueError("지원되는 텍스트 인코딩(UTF-8, CP949, EUC-KR)으로 읽을 수 없습니다.")


def parse_single_file(file_path: Path) -> ParsedFileInfo:
    """단일 참고자료 파일에서 텍스트를 추출한다."""
    suffix = file_path.suffix.lower()
    try:
        if suffix == ".pdf":
            extracted = _parse_pdf(file_path)
        elif suffix == ".docx":
            extracted = _parse_docx(file_path)
        elif suffix == ".pptx":
            extracted = _parse_pptx(file_path)
        elif suffix in {".txt", ".md", ".csv"}:
            extracted = _parse_plain_text(file_path)
        else:
            return ParsedFileInfo(
                file_path=file_path,
                file_name=file_path.name,
                success=False,
                error=f"지원하지 않는 파일 형식입니다: {suffix}",
            )

        return ParsedFileInfo(
            file_path=file_path,
            file_name=file_path.name,
            success=True,
            char_count=len(extracted),
            text=extracted,
        )
    except Exception as exc:
        return ParsedFileInfo(
            file_path=file_path,
            file_name=file_path.name,
            success=False,
            error=str(exc) or exc.__class__.__name__,
        )


def parse_reference_folder(folder_path: str | Path) -> ReferenceParseResult:
    """지정된 폴더 내 지원 가능한 모든 참고자료 파일의 텍스트를 추출해 병합한다."""
    folder = Path(folder_path)
    if not folder.exists() or not folder.is_dir():
        return ReferenceParseResult(combined_text="")

    target_files = sorted(
        (
            path
            for path in folder.iterdir()
            if path.is_file() and path.suffix.lower() in SUPPORTED_REFERENCE_EXTENSIONS
        ),
        key=lambda p: p.name.lower(),
    )

    parsed_files: list[ParsedFileInfo] = []
    failed_files: list[ParsedFileInfo] = []
    merged_blocks: list[str] = []
    total_chars = 0
    success_idx = 0

    for file_path in target_files:
        info = parse_single_file(file_path)
        parsed_files.append(info)
        if info.success:
            success_idx += 1
            total_chars += info.char_count
            body = info.text if info.text else "(추출된 텍스트 없음)"
            merged_blocks.append(f"=== 참고자료 {success_idx}: {info.file_name} ===\n{body}")
        else:
            failed_files.append(info)

    return ReferenceParseResult(
        combined_text="\n\n".join(merged_blocks),
        parsed_files=parsed_files,
        total_chars=total_chars,
        success_count=success_idx,
        failed_files=failed_files,
    )
