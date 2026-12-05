"""파일 및 폴더 관리 모듈.

OS에 관계없이 사용자의 바탕화면(Desktop) 경로를 탐색하고,
프로젝트 루트 폴더 및 하위 폴더 생성, 참고자료 파일 복사/조회/삭제를 담당한다.
"""

from __future__ import annotations

import ctypes
from dataclasses import dataclass, field
from pathlib import Path
import re
import shutil
import sys
from typing import Iterable

from prompt_builder import ensure_default_personas

SUBFOLDER_NAMES: tuple[str, ...] = (
    "00_페르소나_설정",
    "01_참고자료",
    "02_작성할_문서",
    "03_양식_템플릿",
)

SUPPORTED_TEMPLATE_EXTENSIONS: tuple[str, ...] = (".docx", ".pptx")

_INVALID_FILENAME_CHARS_RE = re.compile(r'[<>:"/\\|?*\x00-\x1f]')


@dataclass(frozen=True)
class ProjectSetupResult:
    """프로젝트 폴더 생성 또는 연결 결과."""

    project_name: str
    root_path: Path
    subfolders: dict[str, Path]
    already_existed: bool
    created_subfolders: list[str] = field(default_factory=list)
    created_personas: list[str] = field(default_factory=list)


@dataclass(frozen=True)
class CopyFilesResult:
    """참고자료 파일 복사 결과."""

    copied_files: list[Path] = field(default_factory=list)
    failed_files: list[tuple[Path, str]] = field(default_factory=list)


def get_desktop_path() -> Path:
    """현재 사용자의 바탕화면(Desktop) 경로를 반환한다.

    Windows에서는 OneDrive 등으로 바탕화면 경로가 변경된 경우를 포함해
    Shell Folder API를 우선 조회하고, 그 외 OS에서는 홈 디렉터리 기준으로 탐색한다.
    """
    if sys.platform == "win32":
        try:
            # CSIDL_DESKTOPDIRECTORY = 0x0010
            buf = ctypes.create_unicode_buffer(260)
            result = ctypes.windll.shell32.SHGetFolderPathW(None, 0x0010, None, 0, buf)
            if result == 0 and buf.value:
                desktop = Path(buf.value)
                if desktop.exists():
                    return desktop
        except Exception:
            pass

    home_desktop = Path.home() / "Desktop"
    if home_desktop.exists():
        return home_desktop

    # Linux 등에서 XDG_DESKTOP_DIR 설정이 다를 수 있으므로 마지막으로 홈 폴더 반환
    return home_desktop


def validate_project_name(name: str) -> str:
    """프로젝트 폴더 이름으로 사용할 문자열을 검증하고 정규화한다."""
    cleaned = name.strip()
    if not cleaned:
        raise ValueError("프로젝트 이름을 입력해주세요.")
    if cleaned in {".", ".."}:
        raise ValueError("프로젝트 이름으로 '.' 또는 '..'은 사용할 수 없습니다.")
    if _INVALID_FILENAME_CHARS_RE.search(cleaned):
        raise ValueError('프로젝트 이름에 사용할 수 없는 문자가 포함되어 있습니다. (< > : " / \\ | ? *)')
    # Windows에서 끝 공백이나 마침표로 끝나는 폴더명 방지
    if cleaned.endswith("."):
        raise ValueError("프로젝트 이름은 마침표(.)로 끝날 수 없습니다.")
    return cleaned


def _initialize_project_structure(root_path: Path, already_existed: bool) -> ProjectSetupResult:
    """프로젝트 루트 폴더 내부에 필수 하위 폴더 4개와 기본 페르소나를 초기화한다."""
    subfolders: dict[str, Path] = {}
    created_subfolders: list[str] = []
    for folder_name in SUBFOLDER_NAMES:
        sub_path = root_path / folder_name
        if not sub_path.exists():
            sub_path.mkdir(parents=True, exist_ok=True)
            created_subfolders.append(folder_name)
        subfolders[folder_name] = sub_path

    created_personas = ensure_default_personas(subfolders["00_페르소나_설정"])

    return ProjectSetupResult(
        project_name=root_path.name,
        root_path=root_path,
        subfolders=subfolders,
        already_existed=already_existed,
        created_subfolders=created_subfolders,
        created_personas=created_personas,
    )


def create_or_connect_project(
    project_name: str,
    base_dir: Path | None = None,
) -> ProjectSetupResult:
    """바탕화면에 프로젝트 루트 폴더와 4개의 하위 폴더를 생성하거나 기존 폴더에 연결한다."""
    valid_name = validate_project_name(project_name)
    desktop_dir = base_dir if base_dir is not None else get_desktop_path()
    if not desktop_dir.exists():
        desktop_dir.mkdir(parents=True, exist_ok=True)

    root_path = desktop_dir / valid_name
    already_existed = root_path.exists()
    if already_existed and not root_path.is_dir():
        raise FileExistsError(f"같은 이름의 파일이 이미 존재하여 폴더를 생성할 수 없습니다: {root_path}")

    if not already_existed:
        root_path.mkdir(parents=True, exist_ok=True)

    return _initialize_project_structure(root_path=root_path, already_existed=already_existed)


def connect_existing_project(folder_path: str | Path) -> ProjectSetupResult:
    """PC에 이미 존재하는 기존 폴더를 선택해 프로젝트로 연결하고 누락된 하위 폴더·페르소나만 보완한다."""
    target = Path(folder_path).resolve()
    if not target.exists() or not target.is_dir():
        raise NotADirectoryError(f"유효한 폴더 경로가 아닙니다: {folder_path}")

    return _initialize_project_structure(root_path=target, already_existed=True)


def _resolve_unique_destination(dest_dir: Path, filename: str) -> Path:
    """대상 폴더에 동일 파일명이 있을 경우 덮어쓰지 않고 고유한 파일 경로를 반환한다."""
    candidate = dest_dir / filename
    if not candidate.exists():
        return candidate

    stem = candidate.stem
    suffix = candidate.suffix
    counter = 1
    while True:
        next_candidate = dest_dir / f"{stem}_{counter}{suffix}"
        if not next_candidate.exists():
            return next_candidate
        counter += 1


def copy_reference_files(
    source_paths: Iterable[str | Path],
    reference_dir: Path,
) -> CopyFilesResult:
    """선택한 참고자료 파일들을 `01_참고자료` 폴더로 복사한다."""
    reference_dir.mkdir(parents=True, exist_ok=True)

    copied_files: list[Path] = []
    failed_files: list[tuple[Path, str]] = []

    for raw_path in source_paths:
        src = Path(raw_path)
        if not src.exists() or not src.is_file():
            failed_files.append((src, "파일을 찾을 수 없거나 일반 파일이 아닙니다."))
            continue

        dest = _resolve_unique_destination(reference_dir, src.name)
        try:
            shutil.copy2(src, dest)
            copied_files.append(dest)
        except OSError as exc:
            failed_files.append((src, str(exc)))

    return CopyFilesResult(copied_files=copied_files, failed_files=failed_files)


def list_reference_files(reference_dir: Path) -> list[Path]:
    """`01_참고자료` 폴더 내의 파일 목록을 이름순으로 반환한다."""
    if not reference_dir.exists() or not reference_dir.is_dir():
        return []
    return sorted(
        (path for path in reference_dir.iterdir() if path.is_file()),
        key=lambda p: p.name.lower(),
    )


def delete_reference_file(file_path: Path) -> None:
    """참고자료 파일을 삭제한다."""
    if file_path.exists() and file_path.is_file():
        file_path.unlink()


def copy_template_file(source_path: str | Path, template_dir: Path) -> Path:
    """선택한 양식 파일(.docx, .pptx)을 `03_양식_템플릿` 폴더로 복사한다."""
    src = Path(source_path)
    if not src.exists() or not src.is_file():
        raise FileNotFoundError(f"양식 파일을 찾을 수 없습니다: {src}")

    if src.suffix.lower() not in SUPPORTED_TEMPLATE_EXTENSIONS:
        raise ValueError("지원하지 않는 양식 파일 형식입니다. (.docx 또는 .pptx 파일만 가능)")

    template_dir.mkdir(parents=True, exist_ok=True)

    # 이미 `03_양식_템플릿` 폴더 내부의 파일을 선택한 경우 중복 복사하지 않고 그대로 사용
    try:
        if src.resolve().parent == template_dir.resolve():
            return src
    except OSError:
        pass

    dest = _resolve_unique_destination(template_dir, src.name)
    shutil.copy2(src, dest)
    return dest
