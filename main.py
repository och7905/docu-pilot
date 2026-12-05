"""AI 문서 자동화 데스크톱 프로그램 - 1단계 프로토타입 GUI."""

from __future__ import annotations

from datetime import datetime
from pathlib import Path
import sys
from tkinter import filedialog, messagebox

import customtkinter as ctk

from file_manager import (
    ProjectSetupResult,
    copy_reference_files,
    create_or_connect_project,
    delete_reference_file,
    get_desktop_path,
    list_reference_files,
)


def _get_ui_font_family() -> str:
    """OS별로 한글 가독성이 좋은 기본 UI 폰트를 반환한다."""
    if sys.platform == "win32":
        return "Malgun Gothic"
    if sys.platform == "darwin":
        return "Apple SD Gothic Neo"
    return "Sans"


def _format_file_size(size_bytes: int) -> str:
    """바이트 단위 파일 크기를 읽기 쉬운 문자열로 변환한다."""
    if size_bytes < 1024:
        return f"{size_bytes} B"
    if size_bytes < 1024 * 1024:
        return f"{size_bytes / 1024:.1f} KB"
    return f"{size_bytes / (1024 * 1024):.1f} MB"


class AIDocAutomationApp(ctk.CTk):
    """비전공자를 위한 AI 문서 자동화 데스크톱 프로그램 메인 창."""

    def __init__(self) -> None:
        super().__init__()

        ctk.set_appearance_mode("Light")
        ctk.set_default_color_theme("blue")

        self.font_family = _get_ui_font_family()
        self.current_project: ProjectSetupResult | None = None

        self.title("AI 문서 자동화 도우미 (1단계 프로토타입)")
        self.geometry("800x600")
        self.minsize(720, 540)

        self.grid_columnconfigure(0, weight=1)
        self.grid_rowconfigure(2, weight=1)  # 중단 영역(파일 목록) 확장

        self._build_header()
        self._build_project_section()
        self._build_reference_section()
        self._build_log_section()

        desktop_path = get_desktop_path()
        self._append_log(f"프로그램이 준비되었습니다. (기본 바탕화면 경로: {desktop_path})")
        self._append_log("상단에 프로젝트 이름을 입력한 뒤 [작업 폴더 생성] 버튼을 눌러주세요.")

    def _font(self, size: int = 13, weight: str = "normal") -> ctk.CTkFont:
        return ctk.CTkFont(family=self.font_family, size=size, weight=weight)

    def _build_header(self) -> None:
        header = ctk.CTkFrame(self, fg_color="transparent")
        header.grid(row=0, column=0, padx=20, pady=(16, 6), sticky="ew")
        header.grid_columnconfigure(0, weight=1)

        title_label = ctk.CTkLabel(
            header,
            text="AI 문서 자동화 작업 공간 설정",
            font=self._font(size=20, weight="bold"),
            anchor="w",
        )
        title_label.grid(row=0, column=0, sticky="w")

        self.theme_switch = ctk.CTkSwitch(
            header,
            text="다크 모드",
            font=self._font(size=12),
            command=self._toggle_appearance_mode,
        )
        self.theme_switch.grid(row=0, column=1, sticky="e")

    def _build_project_section(self) -> None:
        card = ctk.CTkFrame(self, corner_radius=12)
        card.grid(row=1, column=0, padx=20, pady=6, sticky="ew")
        card.grid_columnconfigure(0, weight=1)

        section_title = ctk.CTkLabel(
            card,
            text="1. 작업 프로젝트 폴더",
            font=self._font(size=14, weight="bold"),
            anchor="w",
        )
        section_title.grid(row=0, column=0, columnspan=2, padx=16, pady=(12, 6), sticky="w")

        self.project_entry = ctk.CTkEntry(
            card,
            placeholder_text="예: 2026_마케팅_제안서",
            height=38,
            font=self._font(size=13),
        )
        self.project_entry.grid(row=1, column=0, padx=(16, 8), pady=(0, 8), sticky="ew")
        self.project_entry.bind("<Return>", lambda _event: self._on_create_project_folder())

        self.create_folder_btn = ctk.CTkButton(
            card,
            text="작업 폴더 생성",
            width=140,
            height=38,
            font=self._font(size=13, weight="bold"),
            command=self._on_create_project_folder,
        )
        self.create_folder_btn.grid(row=1, column=1, padx=(0, 16), pady=(0, 8), sticky="e")

        self.project_status_label = ctk.CTkLabel(
            card,
            text="연결된 프로젝트: 없음",
            font=self._font(size=12),
            text_color=("gray40", "gray70"),
            anchor="w",
        )
        self.project_status_label.grid(row=2, column=0, columnspan=2, padx=16, pady=(0, 12), sticky="w")

    def _build_reference_section(self) -> None:
        card = ctk.CTkFrame(self, corner_radius=12)
        card.grid(row=2, column=0, padx=20, pady=6, sticky="nsew")
        card.grid_columnconfigure(0, weight=1)
        card.grid_rowconfigure(1, weight=1)

        top_bar = ctk.CTkFrame(card, fg_color="transparent")
        top_bar.grid(row=0, column=0, padx=16, pady=(12, 8), sticky="ew")
        top_bar.grid_columnconfigure(0, weight=1)

        section_title = ctk.CTkLabel(
            top_bar,
            text="2. 참고자료 파일 목록 (01_참고자료)",
            font=self._font(size=14, weight="bold"),
            anchor="w",
        )
        section_title.grid(row=0, column=0, sticky="w")

        self.select_files_btn = ctk.CTkButton(
            top_bar,
            text="참고자료 파일 선택 (다중 선택 가능)",
            height=34,
            font=self._font(size=13, weight="bold"),
            command=self._on_select_reference_files,
        )
        self.select_files_btn.grid(row=0, column=1, sticky="e")

        self.file_list_frame = ctk.CTkScrollableFrame(
            card,
            corner_radius=8,
            fg_color=("gray95", "gray17"),
        )
        self.file_list_frame.grid(row=1, column=0, padx=16, pady=(0, 14), sticky="nsew")
        self.file_list_frame.grid_columnconfigure(0, weight=1)

        self._refresh_reference_list()

    def _build_log_section(self) -> None:
        card = ctk.CTkFrame(self, corner_radius=12)
        card.grid(row=3, column=0, padx=20, pady=(6, 16), sticky="ew")
        card.grid_columnconfigure(0, weight=1)

        section_title = ctk.CTkLabel(
            card,
            text="3. 작업 로그 및 상태",
            font=self._font(size=13, weight="bold"),
            anchor="w",
        )
        section_title.grid(row=0, column=0, padx=16, pady=(10, 4), sticky="w")

        self.log_textbox = ctk.CTkTextbox(
            card,
            height=115,
            font=self._font(size=12),
            corner_radius=8,
            wrap="word",
        )
        self.log_textbox.grid(row=1, column=0, padx=16, pady=(0, 12), sticky="ew")
        self.log_textbox.configure(state="disabled")

    def _toggle_appearance_mode(self) -> None:
        mode = "Dark" if self.theme_switch.get() == 1 else "Light"
        ctk.set_appearance_mode(mode)

    def _append_log(self, message: str) -> None:
        timestamp = datetime.now().strftime("%H:%M:%S")
        self.log_textbox.configure(state="normal")
        self.log_textbox.insert("end", f"[{timestamp}] {message}\n")
        self.log_textbox.see("end")
        self.log_textbox.configure(state="disabled")

    def _on_create_project_folder(self) -> None:
        raw_name = self.project_entry.get()
        try:
            result = create_or_connect_project(raw_name)
        except ValueError as exc:
            messagebox.showwarning("입력 확인", str(exc))
            self._append_log(f"경고: {exc}")
            return
        except OSError as exc:
            messagebox.showerror("폴더 생성 오류", f"폴더를 생성하는 중 오류가 발생했습니다:\n{exc}")
            self._append_log(f"오류: 폴더 생성 실패 ({exc})")
            return

        self.current_project = result
        self.project_status_label.configure(
            text=f"연결된 프로젝트: {result.root_path}",
            text_color=("#1f6aa5", "#5dade2"),
        )

        if result.already_existed:
            if result.created_subfolders:
                added = ", ".join(result.created_subfolders)
                msg = (
                    f"이미 존재하는 '{result.project_name}' 폴더에 연결되었습니다. "
                    f"(누락된 하위 폴더 생성: {added})"
                )
            else:
                msg = f"이미 존재하는 '{result.project_name}' 폴더에 연결되었습니다. (기존 파일 유지)"
            messagebox.showinfo("기존 폴더 연결", msg)
            self._append_log(msg)
        else:
            self._append_log(f"바탕화면에 '{result.project_name}' 폴더가 생성되었습니다.")
            self._append_log("하위 폴더(00_페르소나_설정, 01_참고자료, 02_작성할_문서)가 생성되었습니다.")

        self._refresh_reference_list()

    def _on_select_reference_files(self) -> None:
        if self.current_project is None:
            warning_msg = "먼저 프로젝트 이름을 입력하고 [작업 폴더 생성]을 눌러 폴더를 연결해주세요."
            messagebox.showwarning("프로젝트 미연결", warning_msg)
            self._append_log(f"안내: {warning_msg}")
            return

        selected_paths = filedialog.askopenfilenames(
            title="참고자료 파일 선택 (다중 선택 가능)",
            filetypes=[
                ("모든 파일", "*.*"),
                ("문서 파일", "*.pdf *.docx *.doc *.txt *.md *.hwp"),
                ("데이터/표", "*.xlsx *.xls *.csv"),
            ],
        )
        if not selected_paths:
            return

        reference_dir = self.current_project.subfolders["01_참고자료"]
        copy_result = copy_reference_files(selected_paths, reference_dir)

        copied_count = len(copy_result.copied_files)
        if copied_count > 0:
            self._append_log(f"파일 {copied_count}개가 '01_참고자료' 폴더로 복사되었습니다.")

        for src_path, err in copy_result.failed_files:
            self._append_log(f"복사 실패 ({src_path.name}): {err}")

        if copy_result.failed_files:
            messagebox.showwarning(
                "일부 파일 복사 실패",
                f"{len(copy_result.failed_files)}개 파일을 복사하지 못했습니다. 하단 로그를 확인해주세요.",
            )

        self._refresh_reference_list()

    def _on_delete_reference_file(self, file_path: Path) -> None:
        try:
            delete_reference_file(file_path)
        except OSError as exc:
            messagebox.showerror("삭제 오류", f"파일을 삭제하는 중 오류가 발생했습니다:\n{exc}")
            self._append_log(f"오류: '{file_path.name}' 삭제 실패 ({exc})")
            return

        self._append_log(f"참고자료 '{file_path.name}'이(가) 목록에서 삭제되었습니다.")
        self._refresh_reference_list()

    def _refresh_reference_list(self) -> None:
        for widget in self.file_list_frame.winfo_children():
            widget.destroy()

        if self.current_project is None:
            empty_label = ctk.CTkLabel(
                self.file_list_frame,
                text="작업 폴더를 먼저 생성하거나 연결하면 여기에 참고자료 목록이 표시됩니다.",
                font=self._font(size=12),
                text_color=("gray45", "gray65"),
            )
            empty_label.grid(row=0, column=0, padx=12, pady=36)
            return

        reference_dir = self.current_project.subfolders["01_참고자료"]
        files = list_reference_files(reference_dir)

        if not files:
            empty_label = ctk.CTkLabel(
                self.file_list_frame,
                text="추가된 참고자료가 없습니다. 우측 상단 버튼으로 파일을 추가해보세요.",
                font=self._font(size=12),
                text_color=("gray45", "gray65"),
            )
            empty_label.grid(row=0, column=0, padx=12, pady=36)
            return

        for idx, file_path in enumerate(files):
            row_frame = ctk.CTkFrame(
                self.file_list_frame,
                corner_radius=8,
                fg_color=("white", "gray22"),
            )
            row_frame.grid(row=idx, column=0, padx=4, pady=4, sticky="ew")
            row_frame.grid_columnconfigure(0, weight=1)

            size_text = _format_file_size(file_path.stat().st_size)
            name_label = ctk.CTkLabel(
                row_frame,
                text=f"{file_path.name}  ({size_text})",
                font=self._font(size=13),
                anchor="w",
            )
            name_label.grid(row=0, column=0, padx=12, pady=8, sticky="w")

            delete_btn = ctk.CTkButton(
                row_frame,
                text="삭제",
                width=64,
                height=28,
                font=self._font(size=12),
                fg_color=("#d9534f", "#c9302c"),
                hover_color=("#c9302c", "#ac2925"),
                command=lambda p=file_path: self._on_delete_reference_file(p),
            )
            delete_btn.grid(row=0, column=1, padx=10, pady=6, sticky="e")


def main() -> None:
    app = AIDocAutomationApp()
    app.mainloop()


if __name__ == "__main__":
    main()
