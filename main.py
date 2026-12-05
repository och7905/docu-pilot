"""DocuPilot - 비전공자를 위한 AI 문서 자동화 데스크톱 프로그램 GUI."""

from __future__ import annotations

from datetime import datetime
import os
from pathlib import Path
import subprocess
import sys
import threading
from tkinter import filedialog, messagebox
import webbrowser

import customtkinter as ctk

from ai_generator import (
    DEFAULT_OLLAMA_MODEL,
    build_ai_request_prompt,
    generate_document_json,
    get_default_model_for_provider,
    load_saved_api_key,
    parse_ai_json_response,
    save_api_key_to_env,
)
from config_manager import (
    AppConfig,
    get_saved_provider_key,
    get_valid_recent_projects,
    load_config,
    record_recent_project,
    save_config,
    set_saved_provider_key,
)
from doc_writer import generate_document_file
from document_parser import ReferenceParseResult, parse_reference_folder
from file_manager import (
    ProjectSetupResult,
    connect_existing_project,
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
from template_parser import TemplateAnalysisResult, analyze_template

# 모던 디자인 토큰 (Light, Dark)
THEME: dict[str, tuple[str, str]] = {
    "bg": ("#F8FAFC", "#0B0F19"),
    "surface": ("#FFFFFF", "#111827"),
    "surface_subtle": ("#F1F5F9", "#1E293B"),
    "border": ("#E2E8F0", "#1F2937"),
    "border_strong": ("#CBD5E1", "#334155"),
    "text_primary": ("#0F172A", "#F8FAFC"),
    "text_secondary": ("#475569", "#CBD5E1"),
    "text_muted": ("#64748B", "#94A3B8"),
    "accent": ("#4F46E5", "#6366F1"),
    "accent_hover": ("#4338CA", "#4F46E5"),
    "badge_bg": ("#EEF2FF", "#1E1B4B"),
    "badge_text": ("#4338CA", "#A5B4FC"),
    "secondary_btn": ("#FFFFFF", "#1E293B"),
    "secondary_hover": ("#F1F5F9", "#334155"),
    "danger": ("#DC2626", "#EF4444"),
    "danger_hover": ("#B91C1C", "#DC2626"),
}

EXECUTION_MODES: tuple[str, ...] = (
    "웹 AI 연동 (무료/구독 계정 사용 - 추천)",
    "로컬 AI (Ollama - 오프라인 무료)",
    "API 키 직접 연결 (개발자/고급)",
)

WEB_AI_SITES: dict[str, str] = {
    "Gemini 웹": "https://gemini.google.com/",
    "ChatGPT 웹": "https://chatgpt.com/",
    "Claude 웹": "https://claude.ai/",
}

API_PROVIDERS: tuple[str, ...] = ("Gemini", "OpenAI", "Claude")

SAVE_MODES: tuple[str, ...] = (
    "새 파일로 저장 (원본 보호 - 기본값)",
    "원본 파일에 직접 덮어쓰기 (양식 채우기 모드 전용)",
    "기존 파일에 이어서 추가하기 (문서 끝부분에 새 섹션/슬라이드 병합)",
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

        self.app_config: AppConfig = load_config()
        initial_appearance = (
            self.app_config.appearance_mode
            if self.app_config.appearance_mode in ("Light", "Dark")
            else "Light"
        )
        ctk.set_appearance_mode(initial_appearance)
        ctk.set_default_color_theme("blue")

        self.font_family = _get_ui_font_family()
        self.current_project: ProjectSetupResult | None = None
        self.persona_map: dict[str, Path] = {}
        self.selected_template_path: Path | None = None
        self.original_template_path: Path | None = None
        self.append_target_path: Path | None = None
        self.detected_placeholders: list[str] = []
        self.template_analysis: TemplateAnalysisResult | None = None
        self.recent_project_map: dict[str, Path] = {}
        self._is_generating = False
        self._api_drawer_open = False

        self.mode_var = ctk.StringVar(value="모드 1")
        self.output_format_var = ctk.StringVar(value="Word (.docx)")
        self.persona_var = ctk.StringVar(value="프로젝트를 먼저 연결하세요")
        self.save_mode_var = ctk.StringVar(value=SAVE_MODES[0])
        self.recent_project_var = ctk.StringVar(value="최근 작업 프로젝트 선택")

        initial_exec_mode = (
            self.app_config.exec_mode
            if self.app_config.exec_mode in EXECUTION_MODES
            else EXECUTION_MODES[0]
        )
        initial_site = (
            self.app_config.web_ai_site
            if self.app_config.web_ai_site in WEB_AI_SITES
            else "Gemini 웹"
        )
        initial_provider = (
            self.app_config.api_provider
            if self.app_config.api_provider in API_PROVIDERS
            else "Gemini"
        )

        self.exec_mode_var = ctk.StringVar(value=initial_exec_mode)
        self.web_ai_site_var = ctk.StringVar(value=initial_site)
        self.api_provider_var = ctk.StringVar(value=initial_provider)
        self.save_api_key_var = ctk.BooleanVar(value=self.app_config.save_api_key)

        self.title("DocuPilot — AI 문서 자동화 워크스페이스")
        self.geometry("1200x820")
        self.minsize(1100, 760)
        self.configure(fg_color=THEME["bg"])

        self.grid_columnconfigure(0, weight=4, uniform="col")
        self.grid_columnconfigure(1, weight=6, uniform="col")
        self.grid_rowconfigure(2, weight=1)

        self._build_header()
        self._build_api_drawer()
        self._build_left_column()
        self._build_right_column()
        self._build_log_section()

        if initial_appearance == "Dark":
            self.theme_switch.select()

        self.bind("<FocusIn>", self._on_window_focus_in)
        self.protocol("WM_DELETE_WINDOW", self._on_app_close)

        desktop_path = get_desktop_path()
        self._append_log(f"프로그램이 준비되었습니다. (기본 바탕화면 경로: {desktop_path})")
        self._append_log("기본 모드: '웹 AI 연동' (API 키 없이 무료/구독 웹 AI로 문서를 생성할 수 있습니다)")

        self._restore_saved_state()
        if not self.app_config.first_run_completed:
            self.after(300, self._show_first_run_guide)

    def _font(self, size: int = 13, weight: str = "normal") -> ctk.CTkFont:
        return ctk.CTkFont(family=self.font_family, size=size, weight=weight)

    def _secondary_btn_kwargs(self) -> dict[str, object]:
        return {
            "fg_color": THEME["secondary_btn"],
            "hover_color": THEME["secondary_hover"],
            "text_color": THEME["text_primary"],
            "text_color_disabled": ("#94A3B8", "#64748B"),
            "border_width": 1,
            "border_color": THEME["border_strong"],
        }

    def _primary_btn_kwargs(self) -> dict[str, object]:
        return {
            "fg_color": THEME["accent"],
            "hover_color": THEME["accent_hover"],
            "text_color": "#FFFFFF",
            "text_color_disabled": "#CBD5E1",
        }

    def _option_menu_kwargs(self) -> dict[str, object]:
        return {
            "fg_color": THEME["secondary_btn"],
            "button_color": THEME["surface_subtle"],
            "button_hover_color": THEME["border_strong"],
            "text_color": THEME["text_primary"],
            "text_color_disabled": ("#94A3B8", "#64748B"),
            "dropdown_fg_color": THEME["surface"],
            "dropdown_hover_color": THEME["surface_subtle"],
            "dropdown_text_color": THEME["text_primary"],
        }

    def _create_step_header(
        self,
        parent: ctk.CTkFrame,
        step_text: str,
        title_text: str,
    ) -> ctk.CTkFrame:
        row = ctk.CTkFrame(parent, fg_color="transparent")
        row.grid_columnconfigure(1, weight=1)

        badge = ctk.CTkLabel(
            row,
            text=step_text,
            font=self._font(size=10, weight="bold"),
            fg_color=THEME["badge_bg"],
            text_color=THEME["badge_text"],
            corner_radius=6,
            padx=8,
            pady=2,
        )
        badge.grid(row=0, column=0, padx=(0, 8), sticky="w")

        title = ctk.CTkLabel(
            row,
            text=title_text,
            font=self._font(size=14, weight="bold"),
            text_color=THEME["text_primary"],
            anchor="w",
        )
        title.grid(row=0, column=1, sticky="w")
        return row

    def _build_header(self) -> None:
        header = ctk.CTkFrame(self, fg_color="transparent")
        header.grid(row=0, column=0, columnspan=2, padx=20, pady=(12, 6), sticky="ew")
        header.grid_columnconfigure(0, weight=1)

        title_box = ctk.CTkFrame(header, fg_color="transparent")
        title_box.grid(row=0, column=0, sticky="w")

        ctk.CTkLabel(
            title_box,
            text="DocuPilot",
            font=self._font(size=20, weight="bold"),
            text_color=THEME["text_primary"],
            anchor="w",
        ).pack(side="left", padx=(0, 10))

        ctk.CTkLabel(
            title_box,
            text="AI 문서 자동화 워크스페이스",
            font=self._font(size=13),
            text_color=THEME["text_secondary"],
            anchor="w",
        ).pack(side="left")

        right_controls = ctk.CTkFrame(header, fg_color="transparent")
        right_controls.grid(row=0, column=1, sticky="e")

        self.guide_btn = ctk.CTkButton(
            right_controls,
            text="사용법 안내",
            width=96,
            height=30,
            corner_radius=8,
            font=self._font(size=12, weight="bold"),
            command=self._show_beginner_guide,
            **self._secondary_btn_kwargs(),
        )
        self.guide_btn.pack(side="left", padx=(0, 8))

        self.api_toggle_btn = ctk.CTkButton(
            right_controls,
            text="고급 설정: API 직접 연결",
            width=165,
            height=30,
            corner_radius=8,
            font=self._font(size=12),
            command=self._toggle_api_drawer,
            **self._secondary_btn_kwargs(),
        )
        self.api_toggle_btn.pack(side="left", padx=(0, 12))

        self.theme_switch = ctk.CTkSwitch(
            right_controls,
            text="다크 모드",
            font=self._font(size=12),
            text_color=THEME["text_secondary"],
            progress_color=THEME["accent"],
            command=self._toggle_appearance_mode,
        )
        self.theme_switch.pack(side="left")

    def _build_api_drawer(self) -> None:
        self.api_drawer = ctk.CTkFrame(
            self,
            corner_radius=10,
            fg_color=THEME["surface"],
            border_width=1,
            border_color=THEME["border"],
        )
        self.api_drawer.grid_columnconfigure(3, weight=1)

        ctk.CTkLabel(
            self.api_drawer,
            text="제공자:",
            font=self._font(size=12, weight="bold"),
            text_color=THEME["text_primary"],
        ).grid(row=0, column=0, padx=(14, 6), pady=8, sticky="w")

        self.drawer_provider_menu = ctk.CTkOptionMenu(
            self.api_drawer,
            variable=self.api_provider_var,
            values=list(API_PROVIDERS),
            width=105,
            height=30,
            font=self._font(size=12),
            command=self._on_api_provider_changed,
            **self._option_menu_kwargs(),
        )
        self.drawer_provider_menu.grid(row=0, column=1, padx=(0, 10), pady=8, sticky="w")

        ctk.CTkLabel(
            self.api_drawer,
            text="API Key:",
            font=self._font(size=12, weight="bold"),
            text_color=THEME["text_primary"],
        ).grid(row=0, column=2, padx=(0, 6), pady=8, sticky="w")

        self.api_key_entry = ctk.CTkEntry(
            self.api_drawer,
            placeholder_text="API 키 입력 (.env 파일에서 자동 로드)",
            height=30,
            show="*",
            font=self._font(size=12),
            fg_color=THEME["surface_subtle"],
            border_color=THEME["border"],
            text_color=THEME["text_primary"],
        )
        self.api_key_entry.grid(row=0, column=3, padx=(0, 8), pady=8, sticky="ew")

        saved_key = load_saved_api_key(provider=self.api_provider_var.get())
        if saved_key:
            self.api_key_entry.insert(0, saved_key)

        self.save_api_btn = ctk.CTkButton(
            self.api_drawer,
            text="키 저장 (.env)",
            width=100,
            height=30,
            corner_radius=8,
            font=self._font(size=12),
            command=self._on_save_api_key,
            **self._secondary_btn_kwargs(),
        )
        self.save_api_btn.grid(row=0, column=4, padx=(0, 8), pady=8, sticky="e")

        self.drawer_save_key_chk = ctk.CTkCheckBox(
            self.api_drawer,
            text="API 키 자동 저장",
            variable=self.save_api_key_var,
            font=self._font(size=11),
            text_color=THEME["text_secondary"],
            fg_color=THEME["accent"],
            hover_color=THEME["accent_hover"],
            command=self._persist_current_config,
        )
        self.drawer_save_key_chk.grid(row=0, column=5, padx=(0, 14), pady=8, sticky="e")

    def _toggle_api_drawer(self) -> None:
        self._api_drawer_open = not self._api_drawer_open
        if self._api_drawer_open:
            self.api_drawer.grid(row=1, column=0, columnspan=2, padx=20, pady=(0, 8), sticky="ew")
        else:
            self.api_drawer.grid_forget()

    def _build_left_column(self) -> None:
        left_frame = ctk.CTkFrame(self, fg_color="transparent")
        left_frame.grid(row=2, column=0, padx=(16, 8), pady=4, sticky="nsew")
        left_frame.grid_columnconfigure(0, weight=1)
        left_frame.grid_rowconfigure(1, weight=1)

        self._build_project_section(left_frame)
        self._build_reference_section(left_frame)

    def _build_right_column(self) -> None:
        right_scroll = ctk.CTkScrollableFrame(
            self,
            fg_color="transparent",
            corner_radius=0,
            scrollbar_button_color=THEME["border_strong"],
            scrollbar_button_hover_color=THEME["text_muted"],
        )
        right_scroll.grid(row=2, column=1, padx=(8, 16), pady=4, sticky="nsew")
        right_scroll.grid_columnconfigure(0, weight=1)

        self._build_doc_settings_section(right_scroll)
        self._build_prompt_and_exec_section(right_scroll)

    def _build_project_section(self, parent: ctk.CTkFrame) -> None:
        card = ctk.CTkFrame(
            parent,
            corner_radius=12,
            fg_color=THEME["surface"],
            border_width=1,
            border_color=THEME["border"],
        )
        card.grid(row=0, column=0, pady=(0, 10), sticky="ew")
        card.grid_columnconfigure(0, weight=1)

        header_row = self._create_step_header(card, "STEP 01", "작업 프로젝트 폴더")
        header_row.grid(row=0, column=0, columnspan=3, padx=14, pady=(12, 8), sticky="ew")

        self.reset_workspace_btn = ctk.CTkButton(
            header_row,
            text="초기화 (새 작업)",
            width=106,
            height=26,
            corner_radius=6,
            font=self._font(size=11, weight="bold"),
            command=self._on_reset_workspace,
            **self._secondary_btn_kwargs(),
        )
        self.reset_workspace_btn.grid(row=0, column=2, sticky="e")

        self.project_entry = ctk.CTkEntry(
            card,
            placeholder_text="예: 2026_신규사업_기획서",
            height=34,
            font=self._font(size=12),
            fg_color=THEME["surface_subtle"],
            border_color=THEME["border"],
            text_color=THEME["text_primary"],
        )
        self.project_entry.grid(row=1, column=0, padx=(14, 6), pady=(0, 8), sticky="ew")
        self.project_entry.bind("<Return>", lambda _event: self._on_create_project_folder())

        self.create_folder_btn = ctk.CTkButton(
            card,
            text="작업 폴더 생성",
            width=105,
            height=34,
            corner_radius=8,
            font=self._font(size=12, weight="bold"),
            command=self._on_create_project_folder,
            **self._secondary_btn_kwargs(),
        )
        self.create_folder_btn.grid(row=1, column=1, padx=(0, 6), pady=(0, 8), sticky="e")

        self.connect_folder_btn = ctk.CTkButton(
            card,
            text="기존 폴더 연결",
            width=105,
            height=34,
            corner_radius=8,
            font=self._font(size=12, weight="bold"),
            command=self._on_connect_existing_folder,
            **self._secondary_btn_kwargs(),
        )
        self.connect_folder_btn.grid(row=1, column=2, padx=(0, 14), pady=(0, 8), sticky="e")

        recent_row = ctk.CTkFrame(card, fg_color="transparent")
        recent_row.grid(row=2, column=0, columnspan=3, padx=14, pady=(0, 6), sticky="ew")
        recent_row.grid_columnconfigure(1, weight=1)

        ctk.CTkLabel(
            recent_row,
            text="최근 작업:",
            font=self._font(size=12, weight="bold"),
            text_color=THEME["text_secondary"],
        ).grid(row=0, column=0, padx=(0, 8), sticky="w")

        self.recent_projects_menu = ctk.CTkOptionMenu(
            recent_row,
            variable=self.recent_project_var,
            values=["최근 기록 없음"],
            height=30,
            font=self._font(size=11),
            state="disabled",
            command=self._on_select_recent_project,
            **self._option_menu_kwargs(),
        )
        self.recent_projects_menu.grid(row=0, column=1, sticky="ew")

        self.project_status_label = ctk.CTkLabel(
            card,
            text="연결된 프로젝트: 없음",
            font=self._font(size=11),
            text_color=THEME["text_muted"],
            anchor="w",
            wraplength=410,
            justify="left",
        )
        self.project_status_label.grid(row=3, column=0, columnspan=3, padx=14, pady=(0, 12), sticky="w")

    def _build_reference_section(self, parent: ctk.CTkFrame) -> None:
        card = ctk.CTkFrame(
            parent,
            corner_radius=12,
            fg_color=THEME["surface"],
            border_width=1,
            border_color=THEME["border"],
        )
        card.grid(row=1, column=0, sticky="nsew")
        card.grid_columnconfigure(0, weight=1)
        card.grid_rowconfigure(2, weight=1)

        header_row = self._create_step_header(card, "STEP 02", "참고자료 관리 (01_참고자료)")
        header_row.grid(row=0, column=0, padx=14, pady=(12, 8), sticky="ew")

        self.select_files_btn = ctk.CTkButton(
            card,
            text="참고자료 파일 선택 (다중 선택 가능)",
            height=34,
            corner_radius=8,
            font=self._font(size=12, weight="bold"),
            command=self._on_select_reference_files,
            **self._secondary_btn_kwargs(),
        )
        self.select_files_btn.grid(row=1, column=0, padx=14, pady=(0, 8), sticky="ew")

        self.file_list_frame = ctk.CTkScrollableFrame(
            card,
            corner_radius=8,
            fg_color=THEME["surface_subtle"],
            border_width=1,
            border_color=THEME["border"],
        )
        self.file_list_frame.grid(row=2, column=0, padx=14, pady=(0, 12), sticky="nsew")
        self.file_list_frame.grid_columnconfigure(0, weight=1)

        self._refresh_reference_list()

    def _build_doc_settings_section(self, parent: ctk.CTkFrame) -> None:
        card = ctk.CTkFrame(
            parent,
            corner_radius=12,
            fg_color=THEME["surface"],
            border_width=1,
            border_color=THEME["border"],
        )
        card.grid(row=0, column=0, pady=(0, 10), sticky="ew")
        card.grid_columnconfigure(0, weight=1)

        header_row = self._create_step_header(card, "STEP 03", "문서 및 페르소나 설정")
        header_row.grid(row=0, column=0, padx=14, pady=(10, 6), sticky="ew")

        # 작성 방식 선택 (모드 1 / 모드 2)
        mode_frame = ctk.CTkFrame(
            card,
            corner_radius=8,
            fg_color=THEME["surface_subtle"],
            border_width=1,
            border_color=THEME["border"],
        )
        mode_frame.grid(row=1, column=0, padx=14, pady=(0, 6), sticky="ew")
        mode_frame.grid_columnconfigure(0, weight=1)

        ctk.CTkRadioButton(
            mode_frame,
            text="모드 1: 자유 생성 (페르소나 기반 새 문서 작성)",
            variable=self.mode_var,
            value="모드 1",
            font=self._font(size=12),
            text_color=THEME["text_primary"],
            fg_color=THEME["accent"],
            hover_color=THEME["accent_hover"],
            command=self._on_mode_changed,
        ).grid(row=0, column=0, padx=10, pady=(6, 2), sticky="w")

        ctk.CTkRadioButton(
            mode_frame,
            text="모드 2: 양식 채우기 (기존 .docx / .pptx 양식의 {{태그}} 또는 표 빈칸 채우기)",
            variable=self.mode_var,
            value="모드 2",
            font=self._font(size=12),
            text_color=THEME["text_primary"],
            fg_color=THEME["accent"],
            hover_color=THEME["accent_hover"],
            command=self._on_mode_changed,
        ).grid(row=1, column=0, padx=10, pady=(2, 6), sticky="w")

        # 양식 파일 선택 영역
        template_frame = ctk.CTkFrame(
            card,
            corner_radius=8,
            fg_color=THEME["surface_subtle"],
            border_width=1,
            border_color=THEME["border"],
        )
        template_frame.grid(row=2, column=0, padx=14, pady=(0, 6), sticky="ew")
        template_frame.grid_columnconfigure(1, weight=1)

        self.select_template_btn = ctk.CTkButton(
            template_frame,
            text="양식 파일 선택",
            width=110,
            height=28,
            corner_radius=6,
            font=self._font(size=11, weight="bold"),
            state="disabled",
            command=self._on_select_template_file,
            **self._secondary_btn_kwargs(),
        )
        self.select_template_btn.grid(row=0, column=0, padx=(10, 8), pady=(6, 2), sticky="w")

        self.template_name_label = ctk.CTkLabel(
            template_frame,
            text="선택된 양식: 없음 (모드 2 선택 시 활성화)",
            font=self._font(size=11),
            text_color=THEME["text_secondary"],
            anchor="w",
        )
        self.template_name_label.grid(row=0, column=1, padx=(0, 10), pady=(6, 2), sticky="ew")

        self.template_tags_label = ctk.CTkLabel(
            template_frame,
            text="감지된 입력 항목: -",
            font=self._font(size=11),
            text_color=THEME["text_muted"],
            anchor="w",
            wraplength=580,
            justify="left",
        )
        self.template_tags_label.grid(row=1, column=0, columnspan=2, padx=10, pady=(0, 6), sticky="ew")

        # 출력 형식 + 페르소나 선택 (1행 컴팩트 배치)
        format_persona_row = ctk.CTkFrame(card, fg_color="transparent")
        format_persona_row.grid(row=3, column=0, padx=14, pady=(0, 6), sticky="ew")
        format_persona_row.grid_columnconfigure(3, weight=1)

        ctk.CTkLabel(
            format_persona_row,
            text="출력 형식:",
            font=self._font(size=12, weight="bold"),
            text_color=THEME["text_primary"],
        ).grid(row=0, column=0, padx=(0, 8), sticky="w")

        ctk.CTkRadioButton(
            format_persona_row,
            text="Word (.docx)",
            variable=self.output_format_var,
            value="Word (.docx)",
            font=self._font(size=12),
            text_color=THEME["text_primary"],
            fg_color=THEME["accent"],
            hover_color=THEME["accent_hover"],
        ).grid(row=0, column=1, padx=(0, 10), sticky="w")

        ctk.CTkRadioButton(
            format_persona_row,
            text="PPT (.pptx)",
            variable=self.output_format_var,
            value="PPT (.pptx)",
            font=self._font(size=12),
            text_color=THEME["text_primary"],
            fg_color=THEME["accent"],
            hover_color=THEME["accent_hover"],
        ).grid(row=0, column=2, padx=(0, 14), sticky="w")

        self.persona_dropdown = ctk.CTkOptionMenu(
            format_persona_row,
            variable=self.persona_var,
            values=["프로젝트를 먼저 연결하세요"],
            height=28,
            font=self._font(size=11),
            state="disabled",
            **self._option_menu_kwargs(),
        )
        self.persona_dropdown.grid(row=0, column=3, padx=(0, 6), sticky="ew")

        self.refresh_persona_btn = ctk.CTkButton(
            format_persona_row,
            text="새로고침",
            width=64,
            height=28,
            corner_radius=6,
            font=self._font(size=11),
            command=self._refresh_persona_list,
            **self._secondary_btn_kwargs(),
        )
        self.refresh_persona_btn.grid(row=0, column=4, padx=(0, 6))

        self.open_persona_btn = ctk.CTkButton(
            format_persona_row,
            text="페르소나 편집",
            width=96,
            height=28,
            corner_radius=6,
            font=self._font(size=11, weight="bold"),
            command=self._on_open_persona_file,
            **self._secondary_btn_kwargs(),
        )
        self.open_persona_btn.grid(row=0, column=5)

        # 주제 및 핵심 요구사항 입력
        ctk.CTkLabel(
            card,
            text="작성할 문서 주제 및 핵심 요구사항 (예: 참고자료를 바탕으로 2026년 사업 기획서 초안 작성)",
            font=self._font(size=11, weight="bold"),
            text_color=THEME["text_secondary"],
            anchor="w",
        ).grid(row=4, column=0, padx=14, pady=(0, 2), sticky="w")

        self.topic_textbox = ctk.CTkTextbox(
            card,
            height=40,
            font=self._font(size=12),
            corner_radius=8,
            fg_color=THEME["surface_subtle"],
            border_width=1,
            border_color=THEME["border"],
            text_color=THEME["text_primary"],
            wrap="word",
        )
        self.topic_textbox.grid(row=5, column=0, padx=12, pady=(0, 8), sticky="ew")

    def _build_prompt_and_exec_section(self, parent: ctk.CTkFrame) -> None:
        card = ctk.CTkFrame(
            parent,
            corner_radius=12,
            fg_color=THEME["surface"],
            border_width=1,
            border_color=THEME["border"],
        )
        card.grid(row=1, column=0, sticky="ew")
        card.grid_columnconfigure(0, weight=1)

        # 프롬프트 미리보기 헤더
        header_row = self._create_step_header(card, "STEP 04", "프롬프트 미리보기 & AI 실행")
        header_row.grid(row=0, column=0, padx=12, pady=(8, 4), sticky="ew")

        self.generate_prompt_btn = ctk.CTkButton(
            header_row,
            text="프롬프트 자동 생성",
            width=130,
            height=28,
            corner_radius=8,
            font=self._font(size=11, weight="bold"),
            command=self._on_generate_prompt,
            **self._secondary_btn_kwargs(),
        )
        self.generate_prompt_btn.grid(row=0, column=2, sticky="e")

        self.prompt_textbox = ctk.CTkTextbox(
            card,
            height=58,
            font=self._font(size=11),
            corner_radius=8,
            fg_color=THEME["surface_subtle"],
            border_width=1,
            border_color=THEME["border"],
            text_color=THEME["text_primary"],
            wrap="word",
        )
        self.prompt_textbox.grid(row=1, column=0, padx=12, pady=(0, 6), sticky="ew")

        # 저장 방식 + 실행 방식 컴팩트 설정 영역
        options_frame = ctk.CTkFrame(
            card,
            fg_color=THEME["surface_subtle"],
            border_width=1,
            border_color=THEME["border"],
            corner_radius=8,
        )
        options_frame.grid(row=2, column=0, padx=14, pady=(0, 6), sticky="ew")
        options_frame.grid_columnconfigure(1, weight=1)

        ctk.CTkLabel(
            options_frame,
            text="저장 방식:",
            font=self._font(size=11, weight="bold"),
            text_color=THEME["text_primary"],
        ).grid(row=0, column=0, padx=(10, 6), pady=(6, 4), sticky="w")

        self.save_mode_menu = ctk.CTkOptionMenu(
            options_frame,
            variable=self.save_mode_var,
            values=list(SAVE_MODES),
            height=26,
            font=self._font(size=11),
            command=self._on_save_mode_changed,
            **self._option_menu_kwargs(),
        )
        self.save_mode_menu.grid(row=0, column=1, columnspan=2, padx=(0, 10), pady=(6, 4), sticky="ew")

        self.select_append_target_btn = ctk.CTkButton(
            options_frame,
            text="대상 파일 선택",
            width=100,
            height=24,
            corner_radius=6,
            font=self._font(size=11, weight="bold"),
            state="disabled",
            command=self._on_select_append_target_file,
            **self._secondary_btn_kwargs(),
        )
        self.select_append_target_btn.grid(row=1, column=0, padx=(10, 6), pady=(0, 4), sticky="w")

        self.append_target_label = ctk.CTkLabel(
            options_frame,
            text="이어서 추가할 대상: 없음 ('이어서 추가하기' 선택 시 활성화)",
            font=self._font(size=11),
            text_color=THEME["text_muted"],
            anchor="w",
        )
        self.append_target_label.grid(row=1, column=1, columnspan=2, padx=(0, 10), pady=(0, 4), sticky="ew")

        ctk.CTkLabel(
            options_frame,
            text="실행 방식:",
            font=self._font(size=11, weight="bold"),
            text_color=THEME["text_primary"],
        ).grid(row=2, column=0, padx=(10, 6), pady=(0, 6), sticky="w")

        self.exec_mode_menu = ctk.CTkOptionMenu(
            options_frame,
            variable=self.exec_mode_var,
            values=list(EXECUTION_MODES),
            height=26,
            font=self._font(size=11),
            command=self._on_execution_mode_changed,
            **self._option_menu_kwargs(),
        )
        self.exec_mode_menu.grid(row=2, column=1, columnspan=2, padx=(0, 10), pady=(0, 6), sticky="ew")

        # [A] 웹 AI 브릿지 패널 (기본 표시)
        self.web_bridge_panel = ctk.CTkFrame(
            card,
            corner_radius=8,
            fg_color=THEME["surface_subtle"],
            border_width=1,
            border_color=THEME["border"],
        )
        self.web_bridge_panel.grid_columnconfigure(0, weight=1)

        step1_row = ctk.CTkFrame(self.web_bridge_panel, fg_color="transparent")
        step1_row.grid(row=0, column=0, padx=10, pady=(8, 6), sticky="ew")
        step1_row.grid_columnconfigure(1, weight=1)

        self.web_ai_site_menu = ctk.CTkOptionMenu(
            step1_row,
            variable=self.web_ai_site_var,
            values=list(WEB_AI_SITES.keys()),
            width=120,
            height=32,
            font=self._font(size=12),
            **self._option_menu_kwargs(),
        )
        self.web_ai_site_menu.grid(row=0, column=0, padx=(0, 8), sticky="w")

        self.step1_copy_open_btn = ctk.CTkButton(
            step1_row,
            text="1. 전체 프롬프트 복사 & AI 웹사이트 열기",
            height=32,
            corner_radius=8,
            font=self._font(size=12, weight="bold"),
            command=self._on_web_bridge_step1,
            **self._primary_btn_kwargs(),
        )
        self.step1_copy_open_btn.grid(row=0, column=1, sticky="ew")

        resp_header = ctk.CTkFrame(self.web_bridge_panel, fg_color="transparent")
        resp_header.grid(row=1, column=0, padx=10, pady=(0, 4), sticky="ew")
        resp_header.grid_columnconfigure(0, weight=1)

        ctk.CTkLabel(
            resp_header,
            text="AI 답변(JSON) 붙여넣기:",
            font=self._font(size=11, weight="bold"),
            text_color=THEME["text_primary"],
            anchor="w",
        ).grid(row=0, column=0, sticky="w")

        self.paste_clipboard_btn = ctk.CTkButton(
            resp_header,
            text="클립보드에서 바로 붙여넣기",
            width=155,
            height=24,
            corner_radius=6,
            font=self._font(size=11),
            command=self._on_paste_from_clipboard,
            **self._secondary_btn_kwargs(),
        )
        self.paste_clipboard_btn.grid(row=0, column=1, sticky="e")

        self.ai_response_textbox = ctk.CTkTextbox(
            self.web_bridge_panel,
            height=58,
            font=self._font(size=11),
            corner_radius=8,
            fg_color=THEME["surface"],
            border_width=1,
            border_color=THEME["border"],
            text_color=THEME["text_primary"],
            wrap="word",
        )
        self.ai_response_textbox.grid(row=2, column=0, padx=10, pady=(0, 6), sticky="ew")

        step2_row = ctk.CTkFrame(self.web_bridge_panel, fg_color="transparent")
        step2_row.grid(row=3, column=0, padx=10, pady=(0, 8), sticky="ew")
        step2_row.grid_columnconfigure(1, weight=1)

        self.web_open_output_btn = ctk.CTkButton(
            step2_row,
            text="결과 폴더 열기",
            width=115,
            height=36,
            corner_radius=8,
            font=self._font(size=12, weight="bold"),
            state="disabled",
            command=self._on_open_output_folder,
            **self._secondary_btn_kwargs(),
        )
        self.web_open_output_btn.grid(row=0, column=0, padx=(0, 8), sticky="w")

        self.step2_build_doc_btn = ctk.CTkButton(
            step2_row,
            text="2. AI 답변으로 실제 문서(.docx / .pptx) 생성하기",
            height=36,
            corner_radius=8,
            font=self._font(size=12, weight="bold"),
            command=self._on_web_bridge_step2,
            **self._primary_btn_kwargs(),
        )
        self.step2_build_doc_btn.grid(row=0, column=1, sticky="ew")

        # [B] 로컬 AI(Ollama) / API 직접 연결 패널
        self.direct_exec_panel = ctk.CTkFrame(
            card,
            corner_radius=8,
            fg_color=THEME["surface_subtle"],
            border_width=1,
            border_color=THEME["border"],
        )
        self.direct_exec_panel.grid_columnconfigure(1, weight=1)

        self.ollama_model_label = ctk.CTkLabel(
            self.direct_exec_panel,
            text="로컬 모델명:",
            font=self._font(size=12, weight="bold"),
            text_color=THEME["text_primary"],
        )
        self.ollama_model_entry = ctk.CTkEntry(
            self.direct_exec_panel,
            placeholder_text=DEFAULT_OLLAMA_MODEL,
            height=30,
            font=self._font(size=12),
            fg_color=THEME["surface"],
            border_color=THEME["border"],
            text_color=THEME["text_primary"],
        )
        self.ollama_model_entry.insert(0, DEFAULT_OLLAMA_MODEL)

        self.api_provider_label = ctk.CTkLabel(
            self.direct_exec_panel,
            text="AI 제공자:",
            font=self._font(size=12, weight="bold"),
            text_color=THEME["text_primary"],
        )
        self.api_provider_menu = ctk.CTkOptionMenu(
            self.direct_exec_panel,
            variable=self.api_provider_var,
            values=list(API_PROVIDERS),
            width=115,
            height=30,
            font=self._font(size=12),
            command=self._on_api_provider_changed,
            **self._option_menu_kwargs(),
        )
        self.api_model_label = ctk.CTkLabel(
            self.direct_exec_panel,
            text="모델명:",
            font=self._font(size=12, weight="bold"),
            text_color=THEME["text_primary"],
        )
        self.api_model_entry = ctk.CTkEntry(
            self.direct_exec_panel,
            height=30,
            font=self._font(size=12),
            fg_color=THEME["surface"],
            border_color=THEME["border"],
            text_color=THEME["text_primary"],
        )
        self.api_model_entry.insert(0, get_default_model_for_provider("Gemini"))

        self.direct_api_key_label = ctk.CTkLabel(
            self.direct_exec_panel,
            text="API 키:",
            font=self._font(size=12, weight="bold"),
            text_color=THEME["text_primary"],
        )
        self.direct_api_key_entry = ctk.CTkEntry(
            self.direct_exec_panel,
            placeholder_text="API 키 입력 (.env / config.json 자동 로드)",
            height=30,
            show="*",
            font=self._font(size=12),
            fg_color=THEME["surface"],
            border_color=THEME["border"],
            text_color=THEME["text_primary"],
        )
        self.direct_save_key_chk = ctk.CTkCheckBox(
            self.direct_exec_panel,
            text="API 키 저장",
            variable=self.save_api_key_var,
            font=self._font(size=11),
            text_color=THEME["text_secondary"],
            fg_color=THEME["accent"],
            hover_color=THEME["accent_hover"],
            command=self._persist_current_config,
        )

        self.direct_open_output_btn = ctk.CTkButton(
            self.direct_exec_panel,
            text="결과 폴더 열기",
            width=120,
            height=34,
            corner_radius=8,
            font=self._font(size=12, weight="bold"),
            state="disabled",
            command=self._on_open_output_folder,
            **self._secondary_btn_kwargs(),
        )

        self.execute_btn = ctk.CTkButton(
            self.direct_exec_panel,
            text="문서 생성 실행",
            height=34,
            corner_radius=8,
            font=self._font(size=12, weight="bold"),
            command=self._on_execute_document_generation,
            **self._primary_btn_kwargs(),
        )

        self._on_execution_mode_changed(self.exec_mode_var.get())

    def _build_log_section(self) -> None:
        card = ctk.CTkFrame(
            self,
            corner_radius=12,
            fg_color=THEME["surface"],
            border_width=1,
            border_color=THEME["border"],
        )
        card.grid(row=3, column=0, columnspan=2, padx=16, pady=(6, 12), sticky="ew")
        card.grid_columnconfigure(0, weight=1)

        progress_row = ctk.CTkFrame(card, fg_color="transparent")
        progress_row.grid(row=0, column=0, padx=12, pady=(8, 4), sticky="ew")
        progress_row.grid_columnconfigure(1, weight=1)

        ctk.CTkLabel(
            progress_row,
            text="작업 로그 및 진행 상태",
            font=self._font(size=12, weight="bold"),
            text_color=THEME["text_primary"],
            anchor="w",
        ).grid(row=0, column=0, padx=(0, 12), sticky="w")

        self.progress_label = ctk.CTkLabel(
            progress_row,
            text="대기 중",
            font=self._font(size=11, weight="bold"),
            text_color=THEME["text_secondary"],
            anchor="e",
        )
        self.progress_label.grid(row=0, column=1, padx=(0, 8), sticky="e")

        self.progress_bar = ctk.CTkProgressBar(
            progress_row,
            width=220,
            height=10,
            mode="indeterminate",
            progress_color=THEME["accent"],
            fg_color=THEME["surface_subtle"],
        )
        self.progress_bar.set(0)
        self.progress_bar.grid(row=0, column=2, sticky="e")

        self.log_textbox = ctk.CTkTextbox(
            card,
            height=72,
            font=self._font(size=11),
            corner_radius=8,
            fg_color=THEME["surface_subtle"],
            border_width=1,
            border_color=THEME["border"],
            text_color=("#334155", "#E2E8F0"),
            wrap="word",
        )
        self.log_textbox.grid(row=1, column=0, padx=12, pady=(0, 10), sticky="ew")
        self.log_textbox.configure(state="disabled")

    def _on_api_provider_changed(self, provider: str) -> None:
        default_model = get_default_model_for_provider(provider)
        self.api_model_entry.delete(0, "end")
        self.api_model_entry.insert(0, default_model)

        saved_key = load_saved_api_key(provider=provider)
        self.api_key_entry.delete(0, "end")
        self.direct_api_key_entry.delete(0, "end")
        if saved_key:
            self.api_key_entry.insert(0, saved_key)
            self.direct_api_key_entry.insert(0, saved_key)

    def _on_save_mode_changed(self, selected_save_mode: str) -> None:
        is_append = selected_save_mode == SAVE_MODES[2]
        self.select_append_target_btn.configure(state="normal" if is_append else "disabled")
        if self.append_target_path is None:
            hint = (
                "이어서 추가할 대상: 없음 (파일을 선택해주세요)"
                if is_append
                else "이어서 추가할 대상: 없음 ('이어서 추가하기' 선택 시 활성화)"
            )
            self.append_target_label.configure(text=hint, text_color=THEME["text_muted"])

    def _on_select_append_target_file(self) -> None:
        selected_path = filedialog.askopenfilename(
            title="이어서 추가할 기존 문서 선택 (.docx / .pptx)",
            filetypes=[
                ("지원 문서 파일", "*.docx *.pptx"),
                ("Word 문서", "*.docx"),
                ("PowerPoint 문서", "*.pptx"),
            ],
        )
        if not selected_path:
            return

        target = Path(selected_path)
        self.append_target_path = target
        self.append_target_label.configure(
            text=f"이어서 추가할 대상: {target.name}",
            text_color=THEME["accent"],
        )
        if target.suffix.lower() == ".docx":
            self.output_format_var.set("Word (.docx)")
        elif target.suffix.lower() == ".pptx":
            self.output_format_var.set("PPT (.pptx)")
        self._append_log(f"이어서 추가할 대상 파일이 선택되었습니다: {target}")

    def _on_execution_mode_changed(self, selected_exec_mode: str) -> None:
        if selected_exec_mode == EXECUTION_MODES[0]:
            self.direct_exec_panel.grid_forget()
            self.web_bridge_panel.grid(row=3, column=0, padx=14, pady=(0, 10), sticky="ew")
            return

        self.web_bridge_panel.grid_forget()
        self.direct_exec_panel.grid(row=3, column=0, padx=14, pady=(0, 10), sticky="ew")

        for widget in (
            self.ollama_model_label,
            self.ollama_model_entry,
            self.api_provider_label,
            self.api_provider_menu,
            self.api_model_label,
            self.api_model_entry,
            self.direct_api_key_label,
            self.direct_api_key_entry,
            self.direct_save_key_chk,
            self.direct_open_output_btn,
            self.execute_btn,
        ):
            widget.grid_forget()

        if selected_exec_mode == EXECUTION_MODES[1]:
            self.ollama_model_label.grid(row=0, column=0, padx=(10, 8), pady=(10, 8), sticky="w")
            self.ollama_model_entry.grid(row=0, column=1, padx=(0, 10), pady=(10, 8), sticky="ew")
            self.direct_open_output_btn.grid(row=1, column=0, padx=(10, 8), pady=(0, 10), sticky="w")
            self.execute_btn.configure(text="로컬 AI로 바로 문서 생성하기")
            self.execute_btn.grid(row=1, column=1, padx=(0, 10), pady=(0, 10), sticky="ew")
        else:
            self.api_provider_label.grid(row=0, column=0, padx=(10, 8), pady=(10, 6), sticky="w")
            self.api_provider_menu.grid(row=0, column=1, padx=(0, 10), pady=(10, 6), sticky="w")
            self.api_model_label.grid(row=1, column=0, padx=(10, 8), pady=(0, 6), sticky="w")
            self.api_model_entry.grid(row=1, column=1, padx=(0, 10), pady=(0, 6), sticky="ew")
            self.direct_api_key_label.grid(row=2, column=0, padx=(10, 8), pady=(0, 6), sticky="w")
            self.direct_api_key_entry.grid(row=2, column=1, padx=(0, 10), pady=(0, 6), sticky="ew")
            self.direct_save_key_chk.grid(row=3, column=1, padx=(0, 10), pady=(0, 8), sticky="w")
            self.direct_open_output_btn.grid(row=4, column=0, padx=(10, 8), pady=(0, 10), sticky="w")
            self.execute_btn.configure(text="API로 바로 문서 생성하기")
            self.execute_btn.grid(row=4, column=1, padx=(0, 10), pady=(0, 10), sticky="ew")

    def _copy_to_clipboard(self, text: str) -> None:
        try:
            import pyperclip

            pyperclip.copy(text)
        except Exception:
            self.clipboard_clear()
            self.clipboard_append(text)
            self.update()

    def _paste_from_clipboard(self) -> str:
        try:
            import pyperclip

            return pyperclip.paste()
        except Exception:
            return self.clipboard_get()

    def _on_save_api_key(self) -> None:
        provider = self.api_provider_var.get()
        raw_key = self.api_key_entry.get().strip() or self.direct_api_key_entry.get().strip()
        try:
            env_path = save_api_key_to_env(raw_key, provider=provider)
        except (ValueError, ImportError, OSError) as exc:
            messagebox.showwarning("API 키 저장 오류", str(exc))
            return

        self.api_key_entry.delete(0, "end")
        self.api_key_entry.insert(0, raw_key)
        self.direct_api_key_entry.delete(0, "end")
        self.direct_api_key_entry.insert(0, raw_key)
        self._append_log(f"{provider} API 키가 안전하게 저장되었습니다. ({env_path})")
        messagebox.showinfo("저장 완료", f"{provider} API 키가 .env 파일에 저장되었습니다.")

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

    def _set_progress(self, status_text: str, active: bool) -> None:
        self.progress_label.configure(
            text=status_text,
            text_color=THEME["accent"] if active else THEME["text_secondary"],
        )
        if active:
            self.progress_bar.start()
        else:
            self.progress_bar.stop()
            self.progress_bar.set(1.0 if "완료" in status_text else 0.0)
        self.update_idletasks()

    def _restore_saved_state(self) -> None:
        provider = self.api_provider_var.get()
        saved_model = self.app_config.api_model.strip() or get_default_model_for_provider(provider)
        self.api_model_entry.delete(0, "end")
        self.api_model_entry.insert(0, saved_model)

        saved_ollama = self.app_config.ollama_model.strip() or DEFAULT_OLLAMA_MODEL
        self.ollama_model_entry.delete(0, "end")
        self.ollama_model_entry.insert(0, saved_ollama)

        restored_key = ""
        if self.app_config.save_api_key:
            restored_key = get_saved_provider_key(self.app_config, provider)
        if not restored_key:
            restored_key = load_saved_api_key(provider=provider)
        if restored_key:
            self.api_key_entry.delete(0, "end")
            self.api_key_entry.insert(0, restored_key)
            self.direct_api_key_entry.delete(0, "end")
            self.direct_api_key_entry.insert(0, restored_key)

        self._refresh_recent_projects_dropdown()

    def _refresh_recent_projects_dropdown(self) -> None:
        valid_paths = get_valid_recent_projects(self.app_config)
        self.recent_project_map = {f"{p.name} ({p})": p for p in valid_paths}
        if not self.recent_project_map:
            self.recent_projects_menu.configure(values=["최근 기록 없음"], state="disabled")
            self.recent_project_var.set("최근 기록 없음")
            return

        labels = list(self.recent_project_map.keys())
        self.recent_projects_menu.configure(values=labels, state="normal")
        self.recent_project_var.set("최근 작업 프로젝트 선택")

    def _on_select_recent_project(self, choice: str) -> None:
        target_path = self.recent_project_map.get(choice)
        if target_path is None:
            return
        try:
            result = connect_existing_project(target_path)
        except (NotADirectoryError, OSError) as exc:
            messagebox.showerror("프로젝트 연결 오류", f"선택한 프로젝트를 열 수 없습니다:\n{exc}")
            self._append_log(f"오류: 최근 프로젝트 연결 실패 ({exc})")
            self._refresh_recent_projects_dropdown()
            return

        self._apply_connected_project(result)
        self._append_log(f"최근 작업 프로젝트를 불러왔습니다: {result.root_path}")

    def _on_reset_workspace(self) -> None:
        self.current_project = None
        self.selected_template_path = None
        self.original_template_path = None
        self.append_target_path = None
        self.detected_placeholders = []
        self.template_analysis = None

        self.project_entry.delete(0, "end")
        self.project_status_label.configure(
            text="연결된 프로젝트: 없음",
            text_color=THEME["text_muted"],
        )
        self.web_open_output_btn.configure(state="disabled")
        self.direct_open_output_btn.configure(state="disabled")

        self.topic_textbox.delete("1.0", "end")
        self.prompt_textbox.delete("1.0", "end")
        self.ai_response_textbox.delete("1.0", "end")

        self._update_template_status_ui()
        self._refresh_reference_list()
        self._refresh_persona_list(silent=True)
        self._refresh_recent_projects_dropdown()
        self._set_progress("대기 중", active=False)
        self._append_log("새 작업을 위해 작업 화면을 초기화했습니다.")

    def _persist_current_config(self) -> None:
        provider = self.api_provider_var.get()
        self.app_config.exec_mode = self.exec_mode_var.get()
        self.app_config.web_ai_site = self.web_ai_site_var.get()
        self.app_config.api_provider = provider
        self.app_config.api_model = (
            self.api_model_entry.get().strip() or get_default_model_for_provider(provider)
        )
        self.app_config.ollama_model = self.ollama_model_entry.get().strip() or DEFAULT_OLLAMA_MODEL
        self.app_config.save_api_key = bool(self.save_api_key_var.get())
        self.app_config.appearance_mode = "Dark" if self.theme_switch.get() == 1 else "Light"
        if self.current_project is not None:
            record_recent_project(self.app_config, self.current_project.root_path)

        if self.app_config.save_api_key:
            current_key = self.direct_api_key_entry.get().strip() or self.api_key_entry.get().strip()
            if current_key:
                set_saved_provider_key(self.app_config, provider, current_key)
        else:
            self.app_config.api_keys_b64.clear()

        try:
            save_config(self.app_config)
        except OSError:
            pass

    def _on_app_close(self) -> None:
        self._persist_current_config()
        self.destroy()

    def _show_first_run_guide(self) -> None:
        self.app_config.first_run_completed = True
        self._persist_current_config()
        self._show_beginner_guide()

    def _show_beginner_guide(self) -> None:
        guide_win = ctk.CTkToplevel(self)
        guide_win.title("10초 사용법 안내")
        guide_win.geometry("520x370")
        guide_win.resizable(False, False)
        guide_win.configure(fg_color=THEME["bg"])
        guide_win.transient(self)
        guide_win.grab_set()

        container = ctk.CTkFrame(
            guide_win,
            corner_radius=12,
            fg_color=THEME["surface"],
            border_width=1,
            border_color=THEME["border"],
        )
        container.pack(fill="both", expand=True, padx=16, pady=16)

        ctk.CTkLabel(
            container,
            text="DocuPilot 10초 사용 가이드",
            font=self._font(size=18, weight="bold"),
            text_color=THEME["text_primary"],
        ).pack(anchor="w", padx=18, pady=(16, 10))

        steps_text = (
            "1. 폴더 생성 또는 연결 (STEP 01)\n"
            "   좌측 상단에서 새 프로젝트 폴더를 만들거나 기존 폴더를 연결하세요.\n"
            "   바탕화면에 필요한 4개 폴더가 자동으로 준비됩니다.\n\n"
            "2. 참고자료 넣기 (STEP 02)\n"
            "   좌측 하단 [참고자료 파일 선택] 버튼으로 PDF, Word, PPT,\n"
            "   텍스트 파일을 추가하세요.\n\n"
            "3. AI 버튼 클릭 (STEP 03 ~ 04)\n"
            "   우측에서 문서 주제와 페르소나를 고른 뒤,\n"
            "   [1. 전체 프롬프트 복사 & AI 웹사이트 열기] -> 답변 붙여넣기 ->\n"
            "   [2. AI 답변으로 실제 문서 생성하기]를 누르면 완성됩니다!"
        )
        ctk.CTkLabel(
            container,
            text=steps_text,
            font=self._font(size=12),
            text_color=THEME["text_secondary"],
            justify="left",
            anchor="w",
        ).pack(fill="x", padx=18, pady=(0, 14))

        ctk.CTkButton(
            container,
            text="확인 (시작하기)",
            height=36,
            corner_radius=8,
            font=self._font(size=13, weight="bold"),
            command=guide_win.destroy,
            **self._primary_btn_kwargs(),
        ).pack(padx=18, pady=(0, 16), fill="x")

    def _toggle_appearance_mode(self) -> None:
        mode = "Dark" if self.theme_switch.get() == 1 else "Light"
        ctk.set_appearance_mode(mode)
        self._persist_current_config()

    def _append_log(self, message: str) -> None:
        timestamp = datetime.now().strftime("%H:%M:%S")
        self.log_textbox.configure(state="normal")
        self.log_textbox.insert("end", f"[{timestamp}] {message}\n")
        self.log_textbox.see("end")
        self.log_textbox.configure(state="disabled")

    def _on_window_focus_in(self, event: object) -> None:
        if getattr(event, "widget", None) is self and self.current_project is not None:
            self._refresh_persona_list(silent=True)

    def _apply_connected_project(self, result: ProjectSetupResult) -> None:
        self.current_project = result
        self.project_entry.delete(0, "end")
        self.project_entry.insert(0, result.project_name)
        self.project_status_label.configure(
            text=f"연결된 프로젝트: {result.root_path}",
            text_color=THEME["accent"],
        )
        self.selected_template_path = None
        self.original_template_path = None
        self.detected_placeholders = []
        self.template_analysis = None
        self.web_open_output_btn.configure(state="normal")
        self.direct_open_output_btn.configure(state="normal")
        self._update_template_status_ui()
        self._refresh_reference_list()
        self._refresh_persona_list()
        self._persist_current_config()
        self._refresh_recent_projects_dropdown()

    def _on_connect_existing_folder(self) -> None:
        selected_dir = filedialog.askdirectory(title="연결할 기존 작업 폴더 선택")
        if not selected_dir:
            return

        try:
            result = connect_existing_project(selected_dir)
        except (NotADirectoryError, OSError) as exc:
            messagebox.showerror("폴더 연결 오류", f"기존 폴더를 연결하는 중 오류가 발생했습니다:\n{exc}")
            self._append_log(f"오류: 기존 폴더 연결 실패 ({exc})")
            return

        self._apply_connected_project(result)
        self._append_log(f"기존 폴더에 연결되었습니다: {result.root_path}")
        if result.created_subfolders:
            self._append_log(
                f"누락된 하위 폴더가 자동 생성되었습니다: {', '.join(result.created_subfolders)}"
            )
        if result.created_personas:
            self._append_log(
                f"누락된 기본 페르소나 파일이 생성되었습니다: {', '.join(result.created_personas)}"
            )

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

        self._apply_connected_project(result)

    def _on_mode_changed(self) -> None:
        is_template_mode = self.mode_var.get() == "모드 2"
        self.select_template_btn.configure(state="normal" if is_template_mode else "disabled")
        self._update_template_status_ui()

    def _update_template_status_ui(self) -> None:
        is_template_mode = self.mode_var.get() == "모드 2"
        if self.selected_template_path is None:
            hint = "선택된 양식: 없음" if is_template_mode else "선택된 양식: 없음 (모드 2 선택 시 활성화)"
            self.template_name_label.configure(text=hint, text_color=THEME["text_secondary"])
            self.template_tags_label.configure(text="감지된 입력 항목: -")
            return

        self.template_name_label.configure(
            text=f"선택된 양식: {self.selected_template_path.name}",
            text_color=THEME["accent"],
        )
        if self.detected_placeholders:
            if self.template_analysis and self.template_analysis.scan_mode == "auto_table":
                prefix = "감지된 입력 항목 (표 빈칸 자동 인식)"
            else:
                prefix = "감지된 입력 항목 ({{태그}})"
            self.template_tags_label.configure(
                text=f"{prefix}: {', '.join(self.detected_placeholders)}"
            )
        else:
            self.template_tags_label.configure(
                text="감지된 입력 항목: 없음 ({{태그}} 또는 비어 있는 표 입력칸이 필요합니다)"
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
            analysis = analyze_template(copied_template)
        except (FileNotFoundError, ValueError, ImportError, OSError) as exc:
            messagebox.showerror("양식 파일 처리 오류", str(exc))
            self._append_log(f"오류: 양식 파일 처리 실패 ({exc})")
            return

        self.selected_template_path = copied_template
        self.original_template_path = Path(selected_path)
        self.template_analysis = analysis
        self.detected_placeholders = list(analysis.fields)

        if copied_template.suffix.lower() == ".docx":
            self.output_format_var.set("Word (.docx)")
        elif copied_template.suffix.lower() == ".pptx":
            self.output_format_var.set("PPT (.pptx)")

        self._update_template_status_ui()
        self._append_log(f"양식 파일이 '03_양식_템플릿'에 준비되었습니다: {copied_template.name}")
        if analysis.fields:
            if analysis.scan_mode == "auto_table":
                self._append_log(
                    f"감지된 입력 항목 (표 빈칸 자동 인식, {len(analysis.fields)}개): "
                    f"{', '.join(analysis.fields)}"
                )
            else:
                self._append_log(
                    f"감지된 {{태그}} 항목 ({len(analysis.fields)}개): {', '.join(analysis.fields)}"
                )
        else:
            self._append_log("경고: 선택한 양식에서 {{태그}} 및 채울 수 있는 표의 빈칸을 찾지 못했습니다.")
            messagebox.showwarning(
                "입력 항목 미감지",
                "선택한 양식 파일에서 {{항목명}} 태그와 채울 수 있는 표의 빈칸을 모두 찾지 못했습니다.\n"
                "양식 파일에 표 빈칸이나 {{태그}}가 포함되어 있는지 확인해주세요.",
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
            ctk.CTkLabel(
                self.file_list_frame,
                text="작업 폴더를 먼저 연결하면 참고자료 목록이 표시됩니다.",
                font=self._font(size=12),
                text_color=THEME["text_muted"],
            ).grid(row=0, column=0, padx=10, pady=28)
            return

        reference_dir = self.current_project.subfolders["01_참고자료"]
        files = list_reference_files(reference_dir)

        if not files:
            ctk.CTkLabel(
                self.file_list_frame,
                text="추가된 참고자료가 없습니다.\n상단 버튼으로 파일을 추가해보세요.",
                font=self._font(size=12),
                text_color=THEME["text_muted"],
            ).grid(row=0, column=0, padx=10, pady=28)
            return

        for idx, file_path in enumerate(files):
            row_frame = ctk.CTkFrame(
                self.file_list_frame,
                corner_radius=8,
                fg_color=THEME["surface"],
                border_width=1,
                border_color=THEME["border"],
            )
            row_frame.grid(row=idx, column=0, padx=3, pady=3, sticky="ew")
            row_frame.grid_columnconfigure(0, weight=1)

            size_text = _format_file_size(file_path.stat().st_size)
            ctk.CTkLabel(
                row_frame,
                text=f"{file_path.name} ({size_text})",
                font=self._font(size=12),
                text_color=THEME["text_primary"],
                anchor="w",
            ).grid(row=0, column=0, padx=10, pady=6, sticky="w")

            ctk.CTkButton(
                row_frame,
                text="삭제",
                width=52,
                height=26,
                corner_radius=6,
                font=self._font(size=11),
                fg_color=THEME["danger"],
                hover_color=THEME["danger_hover"],
                text_color="#FFFFFF",
                command=lambda p=file_path: self._on_delete_reference_file(p),
            ).grid(row=0, column=1, padx=8, pady=5, sticky="e")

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
            self.persona_dropdown.configure(values=["(.md 파일 없음)"], state="disabled")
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
        self._set_progress("1/3 참고자료 읽는 중...", active=True)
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

        self._set_progress("대기 중", active=False)
        return parse_res

    def _on_generate_prompt(self) -> bool:
        if self.current_project is None:
            warning_msg = "먼저 프로젝트 폴더를 생성하거나 연결해주세요."
            messagebox.showwarning("프로젝트 미연결", warning_msg)
            self._append_log(f"안내: {warning_msg}")
            return False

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
                return False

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
                return False

            self.prompt_textbox.delete("1.0", "end")
            self.prompt_textbox.insert("1.0", generated)
            self._append_log(
                f"[모드 2] 양식 채우기 프롬프트가 생성되었습니다. "
                f"(양식: {self.selected_template_path.name}, 항목: {len(self.detected_placeholders)}개)"
            )
            return True

        if persona_path is None:
            messagebox.showwarning("페르소나 선택", "적용할 페르소나(.md) 파일을 선택해주세요.")
            return False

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
            return False
        except OSError as exc:
            messagebox.showerror("페르소나 읽기 오류", f"페르소나 파일을 읽는 중 오류가 발생했습니다:\n{exc}")
            self._append_log(f"오류: 페르소나 읽기 실패 ({exc})")
            return False

        self.prompt_textbox.delete("1.0", "end")
        self.prompt_textbox.insert("1.0", generated)
        self._append_log(
            f"[모드 1] 프롬프트가 자동 생성되었습니다. (형식: {self.output_format_var.get()}, "
            f"페르소나: {selected_name})"
        )
        return True

    def _prepare_current_payload(self) -> object | None:
        if self.current_project is None:
            warning_msg = "먼저 좌측 상단에서 프로젝트 이름을 입력하고 [작업 폴더 생성] 버튼을 눌러주세요."
            messagebox.showwarning("1단계 필요: 프로젝트 폴더 생성", warning_msg)
            return None

        reference_dir = self.current_project.subfolders["01_참고자료"]
        reference_files = list_reference_files(reference_dir)
        if not reference_files:
            warning_msg = (
                "'01_참고자료' 폴더가 비어 있습니다.\n"
                "먼저 좌측 [참고자료 파일 선택] 버튼으로 참고할 문서를 추가해주세요."
            )
            messagebox.showwarning("2단계 필요: 참고자료 추가", warning_msg)
            return None

        mode = self.mode_var.get()
        if mode == "모드 2" and self.selected_template_path is None:
            warning_msg = "모드 2에서는 먼저 [양식 파일 선택] 버튼으로 .docx 또는 .pptx 양식을 선택해주세요."
            messagebox.showwarning("양식 미선택", warning_msg)
            return None

        if not self.prompt_textbox.get("1.0", "end").strip():
            if not self._on_generate_prompt():
                return None

        final_prompt = self.prompt_textbox.get("1.0", "end")
        output_dir = self.current_project.subfolders["02_작성할_문서"]
        parse_res = self._parse_and_log_references(reference_dir)

        try:
            return prepare_execution_payload(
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
            return None

    def _on_web_bridge_step1(self) -> None:
        payload = self._prepare_current_payload()
        if payload is None:
            return

        clipboard_prompt = build_ai_request_prompt(
            full_prompt=payload.full_prompt,  # type: ignore[attr-defined]
            mode=payload.mode,  # type: ignore[attr-defined]
            placeholders=payload.placeholders,  # type: ignore[attr-defined]
        )
        self._copy_to_clipboard(clipboard_prompt)

        site_name = self.web_ai_site_var.get()
        site_url = WEB_AI_SITES.get(site_name, "https://gemini.google.com/")

        guide_msg = (
            "프롬프트가 클립보드에 복사되었습니다.\n"
            "[확인]을 누르면 AI 웹사이트가 열립니다. 입력창에 Ctrl+V로 붙여넣고, "
            "AI의 답변을 복사한 뒤 프로그램으로 돌아와 아래 칸에 붙여넣어 주세요."
        )
        messagebox.showinfo("프롬프트 복사 완료", guide_msg)
        webbrowser.open(site_url)

        self._append_log(
            f"[웹 AI 연동 STEP 1] 전체 프롬프트({len(clipboard_prompt):,}자)를 클립보드에 복사하고 "
            f"'{site_name}'을(를) 열었습니다."
        )

    def _on_paste_from_clipboard(self) -> None:
        try:
            text = self._paste_from_clipboard()
        except Exception as exc:
            messagebox.showwarning("클립보드 오류", f"클립보드에서 텍스트를 읽어오지 못했습니다:\n{exc}")
            return

        if not text or not text.strip():
            messagebox.showinfo("클립보드 비어 있음", "클립보드에 복사된 텍스트가 없습니다.")
            return

        self.ai_response_textbox.delete("1.0", "end")
        self.ai_response_textbox.insert("1.0", text)
        self._append_log(f"클립보드에서 AI 응답({len(text):,}자)을 붙여넣었습니다.")

    def _validate_save_mode_selection(self, mode: str, save_mode: str) -> bool:
        if mode == "모드 2" and self.selected_template_path is None:
            messagebox.showwarning("양식 미선택", "모드 2에서는 먼저 양식 파일을 선택해주세요.")
            return False
        if save_mode == SAVE_MODES[1] and mode != "모드 2":
            messagebox.showwarning(
                "저장 방식 확인",
                "'원본 파일에 직접 덮어쓰기'는 양식 채우기 모드(모드 2)에서만 사용할 수 있습니다.",
            )
            return False
        if save_mode == SAVE_MODES[2] and self.append_target_path is None:
            messagebox.showwarning(
                "대상 파일 미선택",
                "'기존 파일에 이어서 추가하기'를 선택하셨습니다.\n[대상 파일 선택] 버튼으로 .docx 또는 .pptx 파일을 선택해주세요.",
            )
            return False
        return True

    def _on_web_bridge_step2(self) -> None:
        if self.current_project is None:
            warning_msg = "먼저 프로젝트 폴더를 생성하거나 연결해주세요."
            messagebox.showwarning("프로젝트 미연결", warning_msg)
            self._append_log(f"안내: {warning_msg}")
            return

        raw_response = self.ai_response_textbox.get("1.0", "end")
        mode = self.mode_var.get()
        save_mode = self.save_mode_var.get()
        if not self._validate_save_mode_selection(mode, save_mode):
            return

        try:
            ai_data = parse_ai_json_response(
                raw_response,
                mode=mode,
                placeholders=self.detected_placeholders if mode == "모드 2" else None,
            )
            scan_mode = self.template_analysis.scan_mode if self.template_analysis else "tag"
            cell_mappings = self.template_analysis.cell_mappings if self.template_analysis else {}
            target_template = (
                self.original_template_path
                if (save_mode == SAVE_MODES[1] and self.original_template_path is not None)
                else self.selected_template_path
            )
            saved_path = generate_document_file(
                data=ai_data,
                output_format=self.output_format_var.get(),
                output_dir=self.current_project.subfolders["02_작성할_문서"],
                mode=mode,
                template_path=target_template if mode == "모드 2" else None,
                scan_mode=scan_mode if mode == "모드 2" else "tag",
                cell_mappings=cell_mappings if mode == "모드 2" else None,
                save_mode=save_mode,
                append_target_path=self.append_target_path,
            )
        except PermissionError as exc:
            err_msg = str(exc)
            self._append_log(f"오류: 파일 잠금 - {err_msg}")
            messagebox.showwarning("파일이 열려 있습니다", err_msg)
            return
        except Exception as exc:
            err_msg = str(exc) or exc.__class__.__name__
            self._append_log(f"오류: 웹 AI 응답 변환 실패 - {err_msg}")
            messagebox.showerror("문서 변환 실패", f"AI 답변을 문서로 변환하는 중 오류가 발생했습니다:\n{err_msg}")
            return

        self.web_open_output_btn.configure(state="normal")
        self.direct_open_output_btn.configure(state="normal")
        self._append_log(f"[웹 AI 연동 STEP 2] 문서 생성 완료! 저장 경로: {saved_path}")
        messagebox.showinfo(
            "문서 생성 완료",
            f"AI 답변을 바탕으로 문서가 생성되었습니다.\n\n저장 경로:\n{saved_path}",
        )

    def _on_execute_document_generation(self) -> None:
        if self._is_generating:
            return

        payload = self._prepare_current_payload()
        if payload is None:
            return

        save_mode = self.save_mode_var.get()
        if not self._validate_save_mode_selection(payload.mode, save_mode):  # type: ignore[attr-defined]
            return

        exec_mode = self.exec_mode_var.get()
        api_provider = self.api_provider_var.get()
        api_key = self.direct_api_key_entry.get().strip() or self.api_key_entry.get().strip()
        api_model = self.api_model_entry.get().strip() or get_default_model_for_provider(api_provider)
        ollama_model = self.ollama_model_entry.get().strip() or DEFAULT_OLLAMA_MODEL

        self._is_generating = True
        self.execute_btn.configure(state="disabled", text="AI 생성 중...")
        self._set_progress("2/3 AI 문서 생성 중...", active=True)
        self._append_log(f"문서 생성을 시작합니다... ({exec_mode})")
        self._persist_current_config()

        worker = threading.Thread(
            target=self._run_generation_worker,
            args=(payload, exec_mode, api_provider, api_key, api_model, ollama_model, save_mode),
            daemon=True,
        )
        worker.start()

    def _run_generation_worker(
        self,
        payload: object,
        exec_mode: str,
        api_provider: str,
        api_key: str,
        api_model: str,
        ollama_model: str,
        save_mode: str,
    ) -> None:
        try:
            if exec_mode == EXECUTION_MODES[1]:
                ai_data = generate_document_json(
                    full_prompt=payload.full_prompt,  # type: ignore[attr-defined]
                    mode=payload.mode,  # type: ignore[attr-defined]
                    api_key=None,
                    placeholders=payload.placeholders,  # type: ignore[attr-defined]
                    model=ollama_model,
                    provider="Ollama (로컬)",
                )
            else:
                ai_data = generate_document_json(
                    full_prompt=payload.full_prompt,  # type: ignore[attr-defined]
                    mode=payload.mode,  # type: ignore[attr-defined]
                    api_key=api_key,
                    placeholders=payload.placeholders,  # type: ignore[attr-defined]
                    model=api_model,
                    provider=api_provider,
                )

            scan_mode = self.template_analysis.scan_mode if self.template_analysis else "tag"
            cell_mappings = self.template_analysis.cell_mappings if self.template_analysis else {}
            target_template = (
                self.original_template_path
                if (save_mode == SAVE_MODES[1] and self.original_template_path is not None)
                else payload.template_path  # type: ignore[attr-defined]
            )
            saved_path = generate_document_file(
                data=ai_data,
                output_format=payload.output_format,  # type: ignore[attr-defined]
                output_dir=payload.output_dir,  # type: ignore[attr-defined]
                mode=payload.mode,  # type: ignore[attr-defined]
                template_path=target_template,
                scan_mode=scan_mode if payload.mode == "모드 2" else "tag",  # type: ignore[attr-defined]
                cell_mappings=cell_mappings if payload.mode == "모드 2" else None,  # type: ignore[attr-defined]
                save_mode=save_mode,
                append_target_path=self.append_target_path,
            )
            self.after(0, lambda p=saved_path: self._on_generation_success(p))
        except Exception as exc:
            err_msg = str(exc) or exc.__class__.__name__
            is_lock = isinstance(exc, PermissionError)
            self.after(0, lambda msg=err_msg, lock=is_lock: self._on_generation_error(msg, lock))

    def _reset_execute_button_label(self) -> None:
        exec_mode = self.exec_mode_var.get()
        if exec_mode == EXECUTION_MODES[1]:
            self.execute_btn.configure(state="normal", text="로컬 AI로 바로 문서 생성하기")
        elif exec_mode == EXECUTION_MODES[2]:
            self.execute_btn.configure(state="normal", text="API로 바로 문서 생성하기")
        else:
            self.execute_btn.configure(state="normal", text="문서 생성 실행")

    def _on_generation_success(self, saved_path: Path) -> None:
        self._is_generating = False
        self._reset_execute_button_label()
        self._set_progress("3/3 파일 저장 완료!", active=False)
        self.web_open_output_btn.configure(state="normal")
        self.direct_open_output_btn.configure(state="normal")
        self._append_log(f"문서 생성 완료! 저장 경로: {saved_path}")
        messagebox.showinfo(
            "문서 생성 완료",
            f"문서가 성공적으로 생성되었습니다.\n\n저장 경로:\n{saved_path}",
        )

    def _on_generation_error(self, error_message: str, is_permission_error: bool = False) -> None:
        self._is_generating = False
        self._reset_execute_button_label()
        self._set_progress("오류 발생 (대기 중)", active=False)
        self._append_log(f"오류: 문서 생성 실패 - {error_message}")
        if is_permission_error:
            messagebox.showwarning("파일이 열려 있습니다", error_message)
        else:
            messagebox.showerror("문서 생성 실패", f"문서 생성 중 오류가 발생했습니다:\n{error_message}")


def main() -> None:
    app = AIDocAutomationApp()
    app.mainloop()


if __name__ == "__main__":
    main()
