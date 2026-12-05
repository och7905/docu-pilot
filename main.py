"""AI 문서 자동화 데스크톱 프로그램 - 2단계 프로토타입 GUI."""

from __future__ import annotations

from datetime import datetime
import os
from pathlib import Path
import subprocess
import sys
import threading
from tkinter import filedialog, messagebox

import customtkinter as ctk

from ai_generator import (
    generate_document_json,
    load_saved_api_key,
    save_api_key_to_env,
)
from doc_writer import generate_document_file
from document_parser import ReferenceParseResult, parse_reference_folder
from file_manager import (
    ProjectSetupResult,
    copy_reference_files,
    copy_template_file,
    create_or_connect_project,
    delete_reference_file,
    get_desktop_path,
    list_reference_files,
)
from prompt_builder import (
    build_prompt,
    build_template_fill_prompt,
    list_persona_files,
    open_file_in_default_editor,
    prepare_execution_payload,
    read_persona_content,
)
from template_parser import extract_placeholders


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
        self.persona_map: dict[str, Path] = {}
        self.selected_template_path: Path | None = None
        self.detected_placeholders: list[str] = []
        self._is_generating = False

        self.mode_var = ctk.StringVar(value="모드 1")
        self.output_format_var = ctk.StringVar(value="Word (.docx)")
        self.persona_var = ctk.StringVar(value="프로젝트를 먼저 연결하세요")

        self.title("AI 문서 자동화 도우미")
        self.geometry("1000x820")
        self.minsize(920, 740)

        self.grid_columnconfigure(0, weight=4, uniform="col")
        self.grid_columnconfigure(1, weight=6, uniform="col")
        self.grid_rowconfigure(1, weight=1)

        self._build_header()
        self._build_left_column()
        self._build_right_column()
        self._build_log_section()

        self.bind("<FocusIn>", self._on_window_focus_in)

        desktop_path = get_desktop_path()
        self._append_log(f"프로그램이 준비되었습니다. (기본 바탕화면 경로: {desktop_path})")
        self._append_log("좌측 상단에서 프로젝트 이름을 입력하고 [작업 폴더 생성]을 눌러주세요.")

    def _font(self, size: int = 13, weight: str = "normal") -> ctk.CTkFont:
        return ctk.CTkFont(family=self.font_family, size=size, weight=weight)

    def _build_header(self) -> None:
        header = ctk.CTkFrame(self, fg_color="transparent")
        header.grid(row=0, column=0, columnspan=2, padx=20, pady=(12, 6), sticky="ew")
        header.grid_columnconfigure(0, weight=1)

        title_label = ctk.CTkLabel(
            header,
            text="AI 문서 자동화 작업 공간",
            font=self._font(size=20, weight="bold"),
            anchor="w",
        )
        title_label.grid(row=0, column=0, sticky="w")

        right_controls = ctk.CTkFrame(header, fg_color="transparent")
        right_controls.grid(row=0, column=1, sticky="e")

        api_label = ctk.CTkLabel(
            right_controls,
            text="Gemini API Key:",
            font=self._font(size=12, weight="bold"),
        )
        api_label.pack(side="left", padx=(0, 6))

        self.api_key_entry = ctk.CTkEntry(
            right_controls,
            placeholder_text="AIza... (.env 자동 로드)",
            width=210,
            height=30,
            show="*",
            font=self._font(size=12),
        )
        self.api_key_entry.pack(side="left", padx=(0, 6))

        saved_key = load_saved_api_key()
        if saved_key:
            self.api_key_entry.insert(0, saved_key)

        self.save_api_btn = ctk.CTkButton(
            right_controls,
            text="키 저장",
            width=64,
            height=30,
            font=self._font(size=12),
            command=self._on_save_api_key,
        )
        self.save_api_btn.pack(side="left", padx=(0, 14))

        self.theme_switch = ctk.CTkSwitch(
            right_controls,
            text="다크 모드",
            font=self._font(size=12),
            command=self._toggle_appearance_mode,
        )
        self.theme_switch.pack(side="left")

    def _build_left_column(self) -> None:
        left_frame = ctk.CTkFrame(self, fg_color="transparent")
        left_frame.grid(row=1, column=0, padx=(20, 8), pady=4, sticky="nsew")
        left_frame.grid_columnconfigure(0, weight=1)
        left_frame.grid_rowconfigure(1, weight=1)

        self._build_project_section(left_frame)
        self._build_reference_section(left_frame)

    def _build_right_column(self) -> None:
        right_frame = ctk.CTkFrame(self, fg_color="transparent")
        right_frame.grid(row=1, column=1, padx=(8, 20), pady=4, sticky="nsew")
        right_frame.grid_columnconfigure(0, weight=1)
        right_frame.grid_rowconfigure(1, weight=1)

        self._build_doc_settings_section(right_frame)
        self._build_prompt_section(right_frame)

    def _build_project_section(self, parent: ctk.CTkFrame) -> None:
        card = ctk.CTkFrame(parent, corner_radius=12)
        card.grid(row=0, column=0, pady=(0, 8), sticky="ew")
        card.grid_columnconfigure(0, weight=1)

        section_title = ctk.CTkLabel(
            card,
            text="1. 작업 프로젝트 폴더",
            font=self._font(size=14, weight="bold"),
            anchor="w",
        )
        section_title.grid(row=0, column=0, columnspan=2, padx=14, pady=(12, 6), sticky="w")

        self.project_entry = ctk.CTkEntry(
            card,
            placeholder_text="예: 2026_신규사업_기획서",
            height=36,
            font=self._font(size=13),
        )
        self.project_entry.grid(row=1, column=0, padx=(14, 8), pady=(0, 8), sticky="ew")
        self.project_entry.bind("<Return>", lambda _event: self._on_create_project_folder())

        self.create_folder_btn = ctk.CTkButton(
            card,
            text="작업 폴더 생성",
            width=120,
            height=36,
            font=self._font(size=13, weight="bold"),
            command=self._on_create_project_folder,
        )
        self.create_folder_btn.grid(row=1, column=1, padx=(0, 14), pady=(0, 8), sticky="e")

        self.project_status_label = ctk.CTkLabel(
            card,
            text="연결된 프로젝트: 없음",
            font=self._font(size=12),
            text_color=("gray40", "gray70"),
            anchor="w",
            wraplength=330,
            justify="left",
        )
        self.project_status_label.grid(row=2, column=0, columnspan=2, padx=14, pady=(0, 12), sticky="w")

    def _build_reference_section(self, parent: ctk.CTkFrame) -> None:
        card = ctk.CTkFrame(parent, corner_radius=12)
        card.grid(row=1, column=0, sticky="nsew")
        card.grid_columnconfigure(0, weight=1)
        card.grid_rowconfigure(2, weight=1)

        section_title = ctk.CTkLabel(
            card,
            text="2. 참고자료 관리 (01_참고자료)",
            font=self._font(size=14, weight="bold"),
            anchor="w",
        )
        section_title.grid(row=0, column=0, padx=14, pady=(12, 6), sticky="w")

        self.select_files_btn = ctk.CTkButton(
            card,
            text="참고자료 파일 선택 (다중 선택 가능)",
            height=34,
            font=self._font(size=13, weight="bold"),
            command=self._on_select_reference_files,
        )
        self.select_files_btn.grid(row=1, column=0, padx=14, pady=(0, 8), sticky="ew")

        self.file_list_frame = ctk.CTkScrollableFrame(
            card,
            corner_radius=8,
            fg_color=("gray95", "gray17"),
        )
        self.file_list_frame.grid(row=2, column=0, padx=14, pady=(0, 12), sticky="nsew")
        self.file_list_frame.grid_columnconfigure(0, weight=1)

        self._refresh_reference_list()

    def _build_doc_settings_section(self, parent: ctk.CTkFrame) -> None:
        card = ctk.CTkFrame(parent, corner_radius=12)
        card.grid(row=0, column=0, pady=(0, 8), sticky="ew")
        card.grid_columnconfigure(0, weight=1)

        section_title = ctk.CTkLabel(
            card,
            text="3. 문서 및 페르소나 설정",
            font=self._font(size=14, weight="bold"),
            anchor="w",
        )
        section_title.grid(row=0, column=0, padx=14, pady=(12, 6), sticky="w")

        # 작성 방식 선택 (모드 1 / 모드 2)
        mode_frame = ctk.CTkFrame(card, corner_radius=8, fg_color=("gray94", "gray20"))
        mode_frame.grid(row=1, column=0, padx=14, pady=(0, 8), sticky="ew")
        mode_frame.grid_columnconfigure(0, weight=1)

        mode_title = ctk.CTkLabel(
            mode_frame,
            text="작성 방식 선택",
            font=self._font(size=12, weight="bold"),
            anchor="w",
        )
        mode_title.grid(row=0, column=0, padx=10, pady=(6, 2), sticky="w")

        mode1_radio = ctk.CTkRadioButton(
            mode_frame,
            text="모드 1: 자유 생성 (페르소나 기반 새 문서 작성)",
            variable=self.mode_var,
            value="모드 1",
            font=self._font(size=12),
            command=self._on_mode_changed,
        )
        mode1_radio.grid(row=1, column=0, padx=10, pady=2, sticky="w")

        mode2_radio = ctk.CTkRadioButton(
            mode_frame,
            text="모드 2: 양식 채우기 (기존 .docx / .pptx 양식의 {{태그}}에 내용 채우기)",
            variable=self.mode_var,
            value="모드 2",
            font=self._font(size=12),
            command=self._on_mode_changed,
        )
        mode2_radio.grid(row=2, column=0, padx=10, pady=(2, 8), sticky="w")

        # 양식 파일 선택 및 감지된 {{태그}} 표시 영역 (모드 2 활성화)
        template_frame = ctk.CTkFrame(card, corner_radius=8, fg_color=("gray95", "gray18"))
        template_frame.grid(row=2, column=0, padx=14, pady=(0, 8), sticky="ew")
        template_frame.grid_columnconfigure(1, weight=1)

        self.select_template_btn = ctk.CTkButton(
            template_frame,
            text="양식 파일 선택",
            width=120,
            height=30,
            font=self._font(size=12, weight="bold"),
            state="disabled",
            command=self._on_select_template_file,
        )
        self.select_template_btn.grid(row=0, column=0, padx=(10, 8), pady=(8, 4), sticky="w")

        self.template_name_label = ctk.CTkLabel(
            template_frame,
            text="선택된 양식: 없음 (모드 2 선택 시 활성화)",
            font=self._font(size=12),
            text_color=("gray40", "gray70"),
            anchor="w",
        )
        self.template_name_label.grid(row=0, column=1, padx=(0, 10), pady=(8, 4), sticky="ew")

        self.template_tags_label = ctk.CTkLabel(
            template_frame,
            text="감지된 입력 항목: -",
            font=self._font(size=11),
            text_color=("gray45", "gray65"),
            anchor="w",
            wraplength=500,
            justify="left",
        )
        self.template_tags_label.grid(row=1, column=0, columnspan=2, padx=10, pady=(0, 8), sticky="ew")

        # 출력 문서 형식 선택
        format_row = ctk.CTkFrame(card, fg_color="transparent")
        format_row.grid(row=3, column=0, padx=14, pady=(0, 6), sticky="ew")

        format_label = ctk.CTkLabel(
            format_row,
            text="출력 형식:",
            font=self._font(size=13, weight="bold"),
        )
        format_label.pack(side="left", padx=(0, 14))

        word_radio = ctk.CTkRadioButton(
            format_row,
            text="Word (.docx)",
            variable=self.output_format_var,
            value="Word (.docx)",
            font=self._font(size=13),
        )
        word_radio.pack(side="left", padx=(0, 16))

        ppt_radio = ctk.CTkRadioButton(
            format_row,
            text="PPT (.pptx)",
            variable=self.output_format_var,
            value="PPT (.pptx)",
            font=self._font(size=13),
        )
        ppt_radio.pack(side="left")

        # 페르소나 선택 및 직접 열기
        persona_label = ctk.CTkLabel(
            card,
            text="페르소나(문서 규칙) 선택 (00_페르소나_설정)",
            font=self._font(size=12, weight="bold"),
            anchor="w",
        )
        persona_label.grid(row=4, column=0, padx=14, pady=(2, 4), sticky="w")

        persona_row = ctk.CTkFrame(card, fg_color="transparent")
        persona_row.grid(row=5, column=0, padx=14, pady=(0, 8), sticky="ew")
        persona_row.grid_columnconfigure(0, weight=1)

        self.persona_dropdown = ctk.CTkOptionMenu(
            persona_row,
            variable=self.persona_var,
            values=["프로젝트를 먼저 연결하세요"],
            height=32,
            font=self._font(size=12),
            state="disabled",
        )
        self.persona_dropdown.grid(row=0, column=0, padx=(0, 6), sticky="ew")

        self.refresh_persona_btn = ctk.CTkButton(
            persona_row,
            text="새로고침",
            width=72,
            height=32,
            font=self._font(size=12),
            fg_color=("gray75", "gray30"),
            text_color=("gray10", "gray90"),
            hover_color=("gray65", "gray40"),
            command=self._refresh_persona_list,
        )
        self.refresh_persona_btn.grid(row=0, column=1, padx=(0, 6))

        self.open_persona_btn = ctk.CTkButton(
            persona_row,
            text="페르소나 파일 직접 열기/수정",
            width=165,
            height=32,
            font=self._font(size=12, weight="bold"),
            command=self._on_open_persona_file,
        )
        self.open_persona_btn.grid(row=0, column=2)

        # 주제 및 핵심 요구사항 입력
        topic_label = ctk.CTkLabel(
            card,
            text="작성할 문서 주제 및 핵심 요구사항",
            font=self._font(size=12, weight="bold"),
            anchor="w",
        )
        topic_label.grid(row=6, column=0, padx=14, pady=(2, 2), sticky="w")

        topic_hint = ctk.CTkLabel(
            card,
            text="예: 참고자료를 바탕으로 2026년 신규 사업 기획서 초안을 작성해줘",
            font=self._font(size=11),
            text_color=("gray45", "gray65"),
            anchor="w",
        )
        topic_hint.grid(row=7, column=0, padx=14, pady=(0, 4), sticky="w")

        self.topic_textbox = ctk.CTkTextbox(
            card,
            height=64,
            font=self._font(size=12),
            corner_radius=8,
            wrap="word",
        )
        self.topic_textbox.grid(row=8, column=0, padx=14, pady=(0, 12), sticky="ew")

    def _build_prompt_section(self, parent: ctk.CTkFrame) -> None:
        card = ctk.CTkFrame(parent, corner_radius=12)
        card.grid(row=1, column=0, sticky="nsew")
        card.grid_columnconfigure(0, weight=1)
        card.grid_rowconfigure(1, weight=1)

        top_bar = ctk.CTkFrame(card, fg_color="transparent")
        top_bar.grid(row=0, column=0, padx=14, pady=(12, 6), sticky="ew")
        top_bar.grid_columnconfigure(0, weight=1)

        section_title = ctk.CTkLabel(
            top_bar,
            text="4. 프롬프트 미리보기 및 수정",
            font=self._font(size=14, weight="bold"),
            anchor="w",
        )
        section_title.grid(row=0, column=0, sticky="w")

        self.generate_prompt_btn = ctk.CTkButton(
            top_bar,
            text="프롬프트 자동 생성",
            width=140,
            height=32,
            font=self._font(size=12, weight="bold"),
            command=self._on_generate_prompt,
        )
        self.generate_prompt_btn.grid(row=0, column=1, sticky="e")

        self.prompt_textbox = ctk.CTkTextbox(
            card,
            font=self._font(size=12),
            corner_radius=8,
            wrap="word",
        )
        self.prompt_textbox.grid(row=1, column=0, padx=14, pady=(0, 8), sticky="nsew")

        bottom_bar = ctk.CTkFrame(card, fg_color="transparent")
        bottom_bar.grid(row=2, column=0, padx=14, pady=(0, 12), sticky="ew")
        bottom_bar.grid_columnconfigure(0, weight=1)

        hint_label = ctk.CTkLabel(
            bottom_bar,
            text="생성된 프롬프트 내용을 직접 수정한 뒤 실행할 수 있습니다.",
            font=self._font(size=11),
            text_color=("gray45", "gray65"),
            anchor="w",
        )
        hint_label.grid(row=0, column=0, sticky="w")

        self.open_output_btn = ctk.CTkButton(
            bottom_bar,
            text="결과 폴더 열기",
            width=120,
            height=36,
            font=self._font(size=12, weight="bold"),
            state="disabled",
            fg_color=("#1f6aa5", "#1f6aa5"),
            hover_color=("#144870", "#144870"),
            command=self._on_open_output_folder,
        )
        self.open_output_btn.grid(row=0, column=1, padx=(0, 8), sticky="e")

        self.execute_btn = ctk.CTkButton(
            bottom_bar,
            text="문서 생성 실행",
            width=140,
            height=36,
            font=self._font(size=13, weight="bold"),
            fg_color=("#2e7d32", "#2e7d32"),
            hover_color=("#1b5e20", "#1b5e20"),
            command=self._on_execute_document_generation,
        )
        self.execute_btn.grid(row=0, column=2, sticky="e")

    def _build_log_section(self) -> None:
        card = ctk.CTkFrame(self, corner_radius=12)
        card.grid(row=2, column=0, columnspan=2, padx=20, pady=(4, 16), sticky="ew")
        card.grid_columnconfigure(0, weight=1)

        section_title = ctk.CTkLabel(
            card,
            text="작업 로그 및 상태",
            font=self._font(size=13, weight="bold"),
            anchor="w",
        )
        section_title.grid(row=0, column=0, padx=14, pady=(10, 4), sticky="w")

        self.log_textbox = ctk.CTkTextbox(
            card,
            height=110,
            font=self._font(size=12),
            corner_radius=8,
            wrap="word",
        )
        self.log_textbox.grid(row=1, column=0, padx=14, pady=(0, 12), sticky="ew")
        self.log_textbox.configure(state="disabled")

    def _on_save_api_key(self) -> None:
        raw_key = self.api_key_entry.get()
        try:
            env_path = save_api_key_to_env(raw_key)
        except ValueError as exc:
            messagebox.showwarning("API 키 확인", str(exc))
            return
        except OSError as exc:
            messagebox.showerror("저장 오류", f".env 파일 저장 중 오류가 발생했습니다:\n{exc}")
            return

        self._append_log(f"Gemini API 키가 안전하게 저장되었습니다. ({env_path})")
        messagebox.showinfo("저장 완료", "Gemini API 키가 .env 파일에 저장되었습니다.")

    def _on_open_output_folder(self) -> None:
        if self.current_project is None:
            return
        output_dir = self.current_project.subfolders["02_작성할_문서"]
        output_dir.mkdir(parents=True, exist_ok=True)
        try:
            if sys.platform == "win32":
                os.startfile(str(output_dir))  # type: ignore[attr-defined]
            elif sys.platform == "darwin":
                subprocess.Popen(["open", str(output_dir)])
            else:
                subprocess.Popen(["xdg-open", str(output_dir)])
        except OSError as exc:
            messagebox.showerror("폴더 열기 오류", f"결과 폴더를 여는 중 오류가 발생했습니다:\n{exc}")

    def _toggle_appearance_mode(self) -> None:
        mode = "Dark" if self.theme_switch.get() == 1 else "Light"
        ctk.set_appearance_mode(mode)

    def _append_log(self, message: str) -> None:
        timestamp = datetime.now().strftime("%H:%M:%S")
        self.log_textbox.configure(state="normal")
        self.log_textbox.insert("end", f"[{timestamp}] {message}\n")
        self.log_textbox.see("end")
        self.log_textbox.configure(state="disabled")

    def _on_window_focus_in(self, event: object) -> None:
        # 외부 에디터에서 페르소나 .md 파일을 추가/수정한 뒤 창으로 복귀할 때 목록 자동 반영
        if getattr(event, "widget", None) is self and self.current_project is not None:
            self._refresh_persona_list(silent=True)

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
            msg = f"이미 존재하는 '{result.project_name}' 폴더에 연결되었습니다. (기존 파일 유지)"
            messagebox.showinfo("기존 폴더 연결", msg)
            self._append_log(msg)
        else:
            self._append_log(f"바탕화면에 '{result.project_name}' 폴더가 생성되었습니다.")
            self._append_log(
                "하위 폴더(00_페르소나_설정, 01_참고자료, 02_작성할_문서, 03_양식_템플릿)가 생성되었습니다."
            )

        if result.created_personas:
            created_list = ", ".join(result.created_personas)
            self._append_log(f"기본 페르소나 파일이 생성되었습니다: {created_list}")

        self.selected_template_path = None
        self.detected_placeholders = []
        self.open_output_btn.configure(state="normal")
        self._update_template_status_ui()
        self._refresh_reference_list()
        self._refresh_persona_list()

    def _on_mode_changed(self) -> None:
        is_template_mode = self.mode_var.get() == "모드 2"
        self.select_template_btn.configure(state="normal" if is_template_mode else "disabled")
        self._update_template_status_ui()

    def _update_template_status_ui(self) -> None:
        is_template_mode = self.mode_var.get() == "모드 2"
        if self.selected_template_path is None:
            hint = "선택된 양식: 없음" if is_template_mode else "선택된 양식: 없음 (모드 2 선택 시 활성화)"
            self.template_name_label.configure(
                text=hint,
                text_color=("gray40", "gray70"),
            )
            self.template_tags_label.configure(text="감지된 입력 항목: -")
            return

        self.template_name_label.configure(
            text=f"선택된 양식: {self.selected_template_path.name}",
            text_color=("#1f6aa5", "#5dade2"),
        )
        if self.detected_placeholders:
            tags_preview = ", ".join(self.detected_placeholders)
            self.template_tags_label.configure(text=f"감지된 입력 항목: {tags_preview}")
        else:
            self.template_tags_label.configure(
                text="감지된 입력 항목: 없음 ({{태그}}가 포함된 양식을 사용해주세요)"
            )

    def _on_select_template_file(self) -> None:
        if self.current_project is None:
            warning_msg = "먼저 프로젝트 이름을 입력하고 [작업 폴더 생성]을 눌러 폴더를 연결해주세요."
            messagebox.showwarning("프로젝트 미연결", warning_msg)
            self._append_log(f"안내: {warning_msg}")
            return

        selected_path = filedialog.askopenfilename(
            title="양식 파일 선택 (.docx / .pptx)",
            filetypes=[
                ("지원 양식 파일", "*.docx *.pptx"),
                ("Word 양식", "*.docx"),
                ("PowerPoint 양식", "*.pptx"),
            ],
        )
        if not selected_path:
            return

        template_dir = self.current_project.subfolders["03_양식_템플릿"]
        try:
            copied_template = copy_template_file(selected_path, template_dir)
            placeholders = extract_placeholders(copied_template)
        except (FileNotFoundError, ValueError, ImportError, OSError) as exc:
            messagebox.showerror("양식 파일 처리 오류", str(exc))
            self._append_log(f"오류: 양식 파일 처리 실패 ({exc})")
            return

        self.selected_template_path = copied_template
        self.detected_placeholders = placeholders

        if copied_template.suffix.lower() == ".docx":
            self.output_format_var.set("Word (.docx)")
        elif copied_template.suffix.lower() == ".pptx":
            self.output_format_var.set("PPT (.pptx)")

        self._update_template_status_ui()
        self._append_log(f"양식 파일이 '03_양식_템플릿'에 준비되었습니다: {copied_template.name}")
        if placeholders:
            self._append_log(f"감지된 {{태그}} 항목 ({len(placeholders)}개): {', '.join(placeholders)}")
        else:
            self._append_log("경고: 선택한 양식에서 {{태그}} 형식의 항목을 찾지 못했습니다.")
            messagebox.showwarning(
                "태그 미감지",
                "선택한 양식 파일에서 {{항목명}} 형태의 태그를 찾지 못했습니다.\n양식 파일 내용을 확인해주세요.",
            )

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
                text="작업 폴더를 먼저 연결하면 참고자료 목록이 표시됩니다.",
                font=self._font(size=12),
                text_color=("gray45", "gray65"),
            )
            empty_label.grid(row=0, column=0, padx=10, pady=28)
            return

        reference_dir = self.current_project.subfolders["01_참고자료"]
        files = list_reference_files(reference_dir)

        if not files:
            empty_label = ctk.CTkLabel(
                self.file_list_frame,
                text="추가된 참고자료가 없습니다.\n상단 버튼으로 파일을 추가해보세요.",
                font=self._font(size=12),
                text_color=("gray45", "gray65"),
            )
            empty_label.grid(row=0, column=0, padx=10, pady=28)
            return

        for idx, file_path in enumerate(files):
            row_frame = ctk.CTkFrame(
                self.file_list_frame,
                corner_radius=8,
                fg_color=("white", "gray22"),
            )
            row_frame.grid(row=idx, column=0, padx=3, pady=3, sticky="ew")
            row_frame.grid_columnconfigure(0, weight=1)

            size_text = _format_file_size(file_path.stat().st_size)
            name_label = ctk.CTkLabel(
                row_frame,
                text=f"{file_path.name} ({size_text})",
                font=self._font(size=12),
                anchor="w",
            )
            name_label.grid(row=0, column=0, padx=10, pady=6, sticky="w")

            delete_btn = ctk.CTkButton(
                row_frame,
                text="삭제",
                width=54,
                height=26,
                font=self._font(size=11),
                fg_color=("#d9534f", "#c9302c"),
                hover_color=("#c9302c", "#ac2925"),
                command=lambda p=file_path: self._on_delete_reference_file(p),
            )
            delete_btn.grid(row=0, column=1, padx=8, pady=5, sticky="e")

    def _refresh_persona_list(self, silent: bool = False) -> None:
        if self.current_project is None:
            self.persona_map = {}
            self.persona_dropdown.configure(
                values=["프로젝트를 먼저 연결하세요"],
                state="disabled",
            )
            self.persona_var.set("프로젝트를 먼저 연결하세요")
            return

        persona_dir = self.current_project.subfolders["00_페르소나_설정"]
        persona_files = list_persona_files(persona_dir)
        self.persona_map = {path.name: path for path in persona_files}

        if not persona_files:
            self.persona_dropdown.configure(
                values=["(.md 파일 없음)"],
                state="disabled",
            )
            self.persona_var.set("(.md 파일 없음)")
            if not silent:
                self._append_log("안내: '00_페르소나_설정' 폴더에 .md 파일이 없습니다.")
            return

        names = list(self.persona_map.keys())
        current_selected = self.persona_var.get()
        self.persona_dropdown.configure(values=names, state="normal")
        if current_selected in self.persona_map:
            self.persona_var.set(current_selected)
        else:
            self.persona_var.set(names[0])

        if not silent:
            self._append_log(f"페르소나 목록을 불러왔습니다. (총 {len(names)}개)")

    def _on_open_persona_file(self) -> None:
        if self.current_project is None:
            warning_msg = "먼저 프로젝트 폴더를 생성하거나 연결해주세요."
            messagebox.showwarning("프로젝트 미연결", warning_msg)
            self._append_log(f"안내: {warning_msg}")
            return

        selected_name = self.persona_var.get()
        persona_path = self.persona_map.get(selected_name)
        if persona_path is None:
            messagebox.showwarning("페르소나 없음", "열 수 있는 페르소나(.md) 파일이 선택되지 않았습니다.")
            return

        try:
            open_file_in_default_editor(persona_path)
            self._append_log(f"페르소나 파일을 기본 에디터로 열었습니다: {persona_path.name}")
        except OSError as exc:
            messagebox.showerror("파일 열기 오류", f"페르소나 파일을 여는 중 오류가 발생했습니다:\n{exc}")
            self._append_log(f"오류: 페르소나 파일 열기 실패 ({exc})")

    def _parse_and_log_references(self, reference_dir: Path) -> ReferenceParseResult:
        parse_res = parse_reference_folder(reference_dir)
        success_items = [
            f"{info.file_name} ({info.char_count:,}자)"
            for info in parse_res.parsed_files
            if info.success
        ]
        if success_items:
            self._append_log(
                f"파싱 완료: {', '.join(success_items)} (총 {parse_res.total_chars:,}자)"
            )
        else:
            self._append_log("안내: '01_참고자료' 폴더에 파싱할 지원 파일이 없습니다.")

        for failed in parse_res.failed_files:
            self._append_log(f"파싱 실패 ({failed.file_name}): {failed.error}")

        return parse_res

    def _on_generate_prompt(self) -> None:
        if self.current_project is None:
            warning_msg = "먼저 프로젝트 폴더를 생성하거나 연결해주세요."
            messagebox.showwarning("프로젝트 미연결", warning_msg)
            self._append_log(f"안내: {warning_msg}")
            return

        mode = self.mode_var.get()
        self._refresh_persona_list(silent=True)
        selected_name = self.persona_var.get()
        persona_path = self.persona_map.get(selected_name)
        user_topic = self.topic_textbox.get("1.0", "end")
        reference_dir = self.current_project.subfolders["01_참고자료"]
        reference_files = list_reference_files(reference_dir)

        parse_res = self._parse_and_log_references(reference_dir)
        reference_summary = (
            f"[참고자료 본문 첨부됨: 총 {parse_res.success_count}개 파일, 약 {parse_res.total_chars:,}자]"
            if parse_res.success_count > 0
            else None
        )

        if mode == "모드 2":
            if self.selected_template_path is None:
                warning_msg = "모드 2에서는 먼저 [양식 파일 선택] 버튼으로 .docx 또는 .pptx 양식을 선택해주세요."
                messagebox.showwarning("양식 미선택", warning_msg)
                self._append_log(f"안내: {warning_msg}")
                return

            persona_content = ""
            if persona_path is not None:
                try:
                    persona_content = read_persona_content(persona_path)
                except OSError:
                    persona_content = ""

            try:
                generated = build_template_fill_prompt(
                    output_format=self.output_format_var.get(),
                    template_name=self.selected_template_path.name,
                    placeholders=self.detected_placeholders,
                    user_topic=user_topic,
                    reference_files=reference_files,
                    persona_name=selected_name if persona_path is not None else None,
                    persona_content=persona_content,
                    reference_summary=reference_summary,
                )
            except ValueError as exc:
                messagebox.showwarning("양식 확인", str(exc))
                self._append_log(f"경고: {exc}")
                return

            self.prompt_textbox.delete("1.0", "end")
            self.prompt_textbox.insert("1.0", generated)
            self._append_log(
                f"[모드 2] 양식 채우기 프롬프트가 생성되었습니다. "
                f"(양식: {self.selected_template_path.name}, 항목: {len(self.detected_placeholders)}개, "
                f"참고자료: {parse_res.success_count}개)"
            )
            return

        if persona_path is None:
            messagebox.showwarning("페르소나 선택", "적용할 페르소나(.md) 파일을 선택해주세요.")
            return

        try:
            persona_content = read_persona_content(persona_path)
            generated = build_prompt(
                output_format=self.output_format_var.get(),
                persona_name=selected_name,
                persona_content=persona_content,
                user_topic=user_topic,
                reference_files=reference_files,
                reference_summary=reference_summary,
            )
        except ValueError as exc:
            messagebox.showwarning("입력 확인", str(exc))
            self._append_log(f"경고: {exc}")
            return
        except OSError as exc:
            messagebox.showerror("페르소나 읽기 오류", f"페르소나 파일을 읽는 중 오류가 발생했습니다:\n{exc}")
            self._append_log(f"오류: 페르소나 읽기 실패 ({exc})")
            return

        self.prompt_textbox.delete("1.0", "end")
        self.prompt_textbox.insert("1.0", generated)
        self._append_log(
            f"[모드 1] 프롬프트가 자동 생성되었습니다. (형식: {self.output_format_var.get()}, "
            f"페르소나: {selected_name}, 참고자료: {parse_res.success_count}개)"
        )

    def _on_execute_document_generation(self) -> None:
        if self._is_generating:
            return

        if self.current_project is None:
            warning_msg = "먼저 프로젝트 폴더를 생성하거나 연결해주세요."
            messagebox.showwarning("프로젝트 미연결", warning_msg)
            self._append_log(f"안내: {warning_msg}")
            return

        mode = self.mode_var.get()
        if mode == "모드 2" and self.selected_template_path is None:
            warning_msg = "모드 2에서는 먼저 [양식 파일 선택] 버튼으로 .docx 또는 .pptx 양식을 선택해주세요."
            messagebox.showwarning("양식 미선택", warning_msg)
            self._append_log(f"안내: {warning_msg}")
            return

        final_prompt = self.prompt_textbox.get("1.0", "end")
        reference_dir = self.current_project.subfolders["01_참고자료"]
        reference_files = list_reference_files(reference_dir)
        output_dir = self.current_project.subfolders["02_작성할_문서"]
        parse_res = self._parse_and_log_references(reference_dir)

        try:
            payload = prepare_execution_payload(
                final_prompt=final_prompt,
                reference_files=reference_files,
                output_format=self.output_format_var.get(),
                output_dir=output_dir,
                mode=mode,
                template_path=self.selected_template_path if mode == "모드 2" else None,
                placeholders=self.detected_placeholders if mode == "모드 2" else [],
                parsed_reference_text=parse_res.combined_text,
            )
        except ValueError as exc:
            messagebox.showwarning("프롬프트 확인", str(exc))
            self._append_log(f"경고: {exc}")
            return

        api_key = self.api_key_entry.get().strip()
        self._is_generating = True
        self.execute_btn.configure(state="disabled", text="AI 생성 중...")
        self._append_log(
            f"Gemini API 호출을 시작합니다... (모드: {payload.mode}, 형식: {payload.output_format})"
        )

        worker = threading.Thread(
            target=self._run_generation_worker,
            args=(payload, api_key),
            daemon=True,
        )
        worker.start()

    def _run_generation_worker(self, payload: object, api_key: str) -> None:
        try:
            ai_data = generate_document_json(
                full_prompt=payload.full_prompt,  # type: ignore[attr-defined]
                mode=payload.mode,  # type: ignore[attr-defined]
                api_key=api_key,
                placeholders=payload.placeholders,  # type: ignore[attr-defined]
            )
            saved_path = generate_document_file(
                data=ai_data,
                output_format=payload.output_format,  # type: ignore[attr-defined]
                output_dir=payload.output_dir,  # type: ignore[attr-defined]
                mode=payload.mode,  # type: ignore[attr-defined]
                template_path=payload.template_path,  # type: ignore[attr-defined]
            )
            self.after(0, lambda p=saved_path: self._on_generation_success(p))
        except Exception as exc:
            err_msg = str(exc) or exc.__class__.__name__
            self.after(0, lambda msg=err_msg: self._on_generation_error(msg))

    def _on_generation_success(self, saved_path: Path) -> None:
        self._is_generating = False
        self.execute_btn.configure(state="normal", text="문서 생성 실행")
        self.open_output_btn.configure(state="normal")
        self._append_log(f"문서 생성 완료! 저장 경로: {saved_path}")
        messagebox.showinfo(
            "문서 생성 완료",
            f"문서가 성공적으로 생성되었습니다.\n\n저장 경로:\n{saved_path}",
        )

    def _on_generation_error(self, error_message: str) -> None:
        self._is_generating = False
        self.execute_btn.configure(state="normal", text="문서 생성 실행")
        self._append_log(f"오류: 문서 생성 실패 - {error_message}")
        messagebox.showerror("문서 생성 실패", f"문서 생성 중 오류가 발생했습니다:\n{error_message}")

        messagebox.showinfo(
            "프롬프트 확정 완료",
            "최종 프롬프트와 참고자료 경로가 정상적으로 준비되었습니다.\n하단 작업 로그에서 상세 내용을 확인할 수 있습니다.",
        )


def main() -> None:
    app = AIDocAutomationApp()
    app.mainloop()


if __name__ == "__main__":
    main()
