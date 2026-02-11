"""
================================================================
  EMLporter v2.0 — EML → Outlook PST 마이그레이션 도구
================================================================
  모던 GUI | 중복 감지 | 날짜 필터 | 미리보기 | 일시정지/재개
  실패 건 재시도 | HTML 리포트 | PST 크기 예측

  필수 조건:
    1. Windows OS
    2. Microsoft Outlook 데스크톱 설치
    3. Python 3.8+ (패키지 자동 설치)
================================================================
"""

import os
import sys
import time
import threading
import datetime
import csv
import email
import email.utils
import email.header
import hashlib
import gc
from pathlib import Path

# --- 패키지 자동 설치 ---
def ensure_packages():
    required = {"customtkinter": "customtkinter", "win32com": "pywin32"}
    for import_name, pip_name in required.items():
        try:
            __import__(import_name)
        except ImportError:
            import subprocess
            subprocess.check_call([sys.executable, "-m", "pip", "install", pip_name])

ensure_packages()

import customtkinter as ctk
import tkinter as tk
from tkinter import filedialog, messagebox

IS_WINDOWS = sys.platform == "win32"


# ==============================================================
#  유틸리티 함수
# ==============================================================

def format_seconds(seconds):
    if seconds < 60:
        return f"{seconds:.0f}초"
    elif seconds < 3600:
        m, s = divmod(int(seconds), 60)
        return f"{m}분 {s}초"
    else:
        h, remainder = divmod(int(seconds), 3600)
        m, s = divmod(remainder, 60)
        return f"{h}시간 {m}분 {s}초"


def format_bytes(size_bytes):
    if size_bytes < 1024:
        return f"{size_bytes} B"
    elif size_bytes < 1024 ** 2:
        return f"{size_bytes / 1024:.1f} KB"
    elif size_bytes < 1024 ** 3:
        return f"{size_bytes / (1024**2):.1f} MB"
    else:
        return f"{size_bytes / (1024**3):.2f} GB"


def parse_eml_header(eml_path):
    try:
        with open(eml_path, "r", encoding="utf-8", errors="replace") as f:
            msg = email.message_from_file(f)

        subject_raw = msg.get("Subject", "(제목 없음)")
        subject_parts = email.header.decode_header(subject_raw)
        subject = ""
        for part, enc in subject_parts:
            if isinstance(part, bytes):
                subject += part.decode(enc or "utf-8", errors="replace")
            else:
                subject += str(part)

        from_raw = msg.get("From", "")
        from_parts = email.header.decode_header(from_raw)
        from_addr = ""
        for part, enc in from_parts:
            if isinstance(part, bytes):
                from_addr += part.decode(enc or "utf-8", errors="replace")
            else:
                from_addr += str(part)
        if "<" in from_addr:
            from_name = from_addr.split("<")[0].strip().strip('"')
        else:
            from_name = from_addr.split("@")[0] if "@" in from_addr else from_addr
        if not from_name:
            from_name = from_addr

        date_raw = msg.get("Date", "")
        date_tuple = email.utils.parsedate_tz(date_raw)
        if date_tuple:
            timestamp = email.utils.mktime_tz(date_tuple)
            date_str = datetime.datetime.fromtimestamp(timestamp).strftime("%Y-%m-%d %H:%M")
            date_obj = datetime.datetime.fromtimestamp(timestamp)
        else:
            date_str = ""
            date_obj = None

        file_size = os.path.getsize(eml_path)

        return {
            "subject": subject[:100],
            "from": from_name[:40],
            "date_str": date_str,
            "date_obj": date_obj,
            "size": file_size,
            "message_id": msg.get("Message-ID", ""),
        }
    except Exception:
        return {
            "subject": "(파싱 오류)",
            "from": "",
            "date_str": "",
            "date_obj": None,
            "size": os.path.getsize(eml_path) if os.path.exists(eml_path) else 0,
            "message_id": "",
        }


def compute_mail_hash(header_info):
    key = f"{header_info['subject']}|{header_info['date_str']}|{header_info['message_id']}"
    return hashlib.md5(key.encode("utf-8")).hexdigest()


# ==============================================================
#  메인 애플리케이션
# ==============================================================

class EMLporterApp(ctk.CTk):
    def __init__(self):
        super().__init__()

        self.title("EMLporter")
        self.geometry("780x760")
        self.minsize(680, 640)
        ctk.set_appearance_mode("light")
        ctk.set_default_color_theme("blue")

        # 상태
        self.eml_files = []
        self.total_files = 0
        self.success_count = 0
        self.fail_count = 0
        self.skip_count = 0
        self.failed_files = []
        self.is_running = False
        self.is_paused = False
        self.is_cancelled = False
        self.start_time = 0
        self.elapsed_total = 0
        self.pause_event = threading.Event()
        self.pause_event.set()

        self._build_header()
        self._build_tabs()
        self._build_setup_tab()
        self._build_progress_tab()
        self._build_result_tab()
        self._show_tab("setup")

    # ==========================================================
    #  헤더
    # ==========================================================
    def _build_header(self):
        header = ctk.CTkFrame(self, fg_color="#1a73e8", corner_radius=0, height=70)
        header.pack(fill="x")
        header.pack_propagate(False)

        inner = ctk.CTkFrame(header, fg_color="transparent")
        inner.pack(padx=24, pady=14, fill="x")

        ctk.CTkLabel(inner, text="📧", font=ctk.CTkFont(size=26), text_color="white").pack(side="left", padx=(0, 10))

        title_frame = ctk.CTkFrame(inner, fg_color="transparent")
        title_frame.pack(side="left")
        ctk.CTkLabel(title_frame, text="EMLporter", font=ctk.CTkFont(size=20, weight="bold"), text_color="white").pack(anchor="w")
        ctk.CTkLabel(title_frame, text="EML → Outlook PST 마이그레이션", font=ctk.CTkFont(size=12), text_color="#b3d4fc").pack(anchor="w")

        ctk.CTkLabel(inner, text="v2.0", font=ctk.CTkFont(size=11), text_color="#b3d4fc").pack(side="right")

    # ==========================================================
    #  탭 바
    # ==========================================================
    def _build_tabs(self):
        self.tab_frame = ctk.CTkFrame(self, fg_color="#e8edf2", corner_radius=10, height=44)
        self.tab_frame.pack(fill="x", padx=20, pady=(14, 0))
        self.tab_frame.pack_propagate(False)

        self.tab_buttons = {}
        for tab_id, label in [("setup", "⚙️ 설정"), ("progress", "📊 진행"), ("result", "📋 결과")]:
            btn = ctk.CTkButton(
                self.tab_frame, text=label, font=ctk.CTkFont(size=13, weight="bold"),
                fg_color="transparent", text_color="#5f6368", hover_color="#d0d5da",
                corner_radius=8, height=36, command=lambda t=tab_id: self._show_tab(t)
            )
            btn.pack(side="left", fill="both", expand=True, padx=3, pady=4)
            self.tab_buttons[tab_id] = btn

        self.tab_container = ctk.CTkFrame(self, fg_color="transparent")
        self.tab_container.pack(fill="both", expand=True, padx=20, pady=(10, 20))
        self.tab_frames = {}

    def _show_tab(self, tab_id):
        for tid, btn in self.tab_buttons.items():
            if tid == tab_id:
                btn.configure(fg_color="white", text_color="#1a73e8")
            else:
                btn.configure(fg_color="transparent", text_color="#5f6368")
        for tid, frame in self.tab_frames.items():
            if tid == tab_id:
                frame.pack(fill="both", expand=True)
            else:
                frame.pack_forget()

    # ==========================================================
    #  설정 탭
    # ==========================================================
    def _build_setup_tab(self):
        tab = ctk.CTkScrollableFrame(self.tab_container, fg_color="transparent")
        self.tab_frames["setup"] = tab

        # STEP 1: EML 폴더
        s1 = self._card(tab, "STEP 1", "📂 EML 폴더")
        row1 = ctk.CTkFrame(s1, fg_color="transparent")
        row1.pack(fill="x", pady=(0, 6))
        self.var_eml_folder = ctk.StringVar()
        ctk.CTkEntry(row1, textvariable=self.var_eml_folder, placeholder_text="EML 파일이 있는 폴더를 선택하세요", height=38).pack(side="left", fill="x", expand=True, padx=(0, 8))
        ctk.CTkButton(row1, text="찾기", width=70, height=38, command=self._browse_eml_folder).pack(side="left")

        self.lbl_eml_info = ctk.CTkLabel(s1, text="", font=ctk.CTkFont(size=12))
        self.lbl_eml_info.pack(anchor="w")

        self.var_subfolders = ctk.BooleanVar(value=True)
        ctk.CTkCheckBox(s1, text="하위 폴더 포함 (PST에 동일한 폴더 구조 생성)", variable=self.var_subfolders, font=ctk.CTkFont(size=12), command=self._on_folder_option_change).pack(anchor="w", pady=(6, 0))

        # STEP 2: PST 저장
        s2 = self._card(tab, "STEP 2", "💾 PST 저장 위치")
        row2 = ctk.CTkFrame(s2, fg_color="transparent")
        row2.pack(fill="x", pady=(0, 6))
        self.var_pst_path = ctk.StringVar()
        ctk.CTkEntry(row2, textvariable=self.var_pst_path, placeholder_text="PST 파일 저장 위치를 지정하세요", height=38).pack(side="left", fill="x", expand=True, padx=(0, 8))
        ctk.CTkButton(row2, text="지정", width=70, height=38, command=self._browse_pst_path).pack(side="left")
        ctk.CTkLabel(s2, text="💡 새 PST 파일이 생성되며 Outlook에 자동으로 연결됩니다.", font=ctk.CTkFont(size=12), text_color="#888").pack(anchor="w")

        # STEP 3: 추가 옵션
        s3 = self._card(tab, "STEP 3", "🔧 추가 옵션")

        # 중복 감지
        dup_row = ctk.CTkFrame(s3, fg_color="transparent")
        dup_row.pack(fill="x", pady=(0, 4))
        self.var_skip_dup = ctk.BooleanVar(value=True)
        ctk.CTkCheckBox(dup_row, text="중복 메일 자동 건너뛰기", variable=self.var_skip_dup, font=ctk.CTkFont(size=12)).pack(side="left")
        ctk.CTkLabel(dup_row, text="추천", font=ctk.CTkFont(size=10, weight="bold"), text_color="#2e7d32", fg_color="#e8f5e9", corner_radius=4, width=40, height=20).pack(side="left", padx=(8, 0))
        ctk.CTkLabel(s3, text="  동일 제목 + 발송일 + Message-ID 기준으로 판별", font=ctk.CTkFont(size=11), text_color="#888").pack(anchor="w", pady=(0, 8))

        # 날짜 필터
        df_row = ctk.CTkFrame(s3, fg_color="transparent")
        df_row.pack(fill="x", pady=(0, 4))
        self.var_date_filter = ctk.BooleanVar(value=False)
        ctk.CTkCheckBox(df_row, text="날짜 범위 필터", variable=self.var_date_filter, font=ctk.CTkFont(size=12), command=self._toggle_date_filter).pack(side="left")
        ctk.CTkLabel(df_row, text="선택", font=ctk.CTkFont(size=10, weight="bold"), text_color="#e65100", fg_color="#fff3e0", corner_radius=4, width=40, height=20).pack(side="left", padx=(8, 0))

        self.date_filter_frame = ctk.CTkFrame(s3, fg_color="transparent")
        df_inner = ctk.CTkFrame(self.date_filter_frame, fg_color="transparent")
        df_inner.pack(fill="x", padx=(28, 0), pady=(2, 6))
        ctk.CTkLabel(df_inner, text="시작:", font=ctk.CTkFont(size=12)).pack(side="left")
        self.var_date_from = ctk.StringVar(value="2024-01-01")
        ctk.CTkEntry(df_inner, textvariable=self.var_date_from, width=110, height=30, placeholder_text="YYYY-MM-DD").pack(side="left", padx=(4, 12))
        ctk.CTkLabel(df_inner, text="종료:", font=ctk.CTkFont(size=12)).pack(side="left")
        self.var_date_to = ctk.StringVar(value=datetime.date.today().strftime("%Y-%m-%d"))
        ctk.CTkEntry(df_inner, textvariable=self.var_date_to, width=110, height=30, placeholder_text="YYYY-MM-DD").pack(side="left", padx=(4, 0))

        # 배치 크기
        batch_row = ctk.CTkFrame(s3, fg_color="transparent")
        batch_row.pack(fill="x", pady=(8, 0))
        ctk.CTkLabel(batch_row, text="배치 크기:", font=ctk.CTkFont(size=12)).pack(side="left")
        self.var_batch = ctk.IntVar(value=200)
        ctk.CTkSlider(batch_row, from_=50, to=500, number_of_steps=9, variable=self.var_batch, width=200, command=self._on_batch_change).pack(side="left", padx=(8, 8))
        self.lbl_batch = ctk.CTkLabel(batch_row, text="200건", font=ctk.CTkFont(size=12, weight="bold"), text_color="#1a73e8", fg_color="#e8f0fe", corner_radius=6, width=60, height=26)
        self.lbl_batch.pack(side="left")

        # 미리보기
        self.btn_preview = ctk.CTkButton(tab, text="🔍 임포트 대상 미리보기 (최근 10건)", fg_color="transparent", border_width=1, border_color="#dadce0", text_color="#444", hover_color="#e8edf2", height=38, font=ctk.CTkFont(size=12), command=self._show_preview)
        self.btn_preview.pack(fill="x", pady=(6, 6))
        self.preview_frame = None

        # 시작 버튼
        self.btn_start = ctk.CTkButton(tab, text="▶  마이그레이션 시작", font=ctk.CTkFont(size=16, weight="bold"), height=50, corner_radius=12, command=self._start_migration)
        self.btn_start.pack(fill="x", pady=(8, 4))

    # ==========================================================
    #  진행 탭
    # ==========================================================
    def _build_progress_tab(self):
        tab = ctk.CTkScrollableFrame(self.tab_container, fg_color="transparent")
        self.tab_frames["progress"] = tab

        stats_row = ctk.CTkFrame(tab, fg_color="transparent")
        stats_row.pack(fill="x", pady=(0, 10))
        stats_row.columnconfigure((0, 1, 2), weight=1)

        self.stat_success = self._stat_card(stats_row, "✅", "성공", "0", "#2e7d32", "#e8f5e9", 0)
        self.stat_fail = self._stat_card(stats_row, "❌", "실패", "0", "#c62828", "#ffebee", 1)
        self.stat_skip = self._stat_card(stats_row, "⏭", "건너뜀", "0", "#e65100", "#fff3e0", 2)

        prog_card = self._card(tab, "", "")
        self.lbl_progress_pct = ctk.CTkLabel(prog_card, text="0.0%", font=ctk.CTkFont(size=24, weight="bold"), text_color="#1a73e8")
        self.lbl_progress_pct.pack(anchor="e")

        self.progress_bar = ctk.CTkProgressBar(prog_card, height=14, corner_radius=7)
        self.progress_bar.set(0)
        self.progress_bar.pack(fill="x", pady=(4, 8))

        info_row = ctk.CTkFrame(prog_card, fg_color="transparent")
        info_row.pack(fill="x")
        self.lbl_prog_count = ctk.CTkLabel(info_row, text="0 / 0건", font=ctk.CTkFont(size=12), text_color="#888")
        self.lbl_prog_count.pack(side="left")
        self.lbl_prog_speed = ctk.CTkLabel(info_row, text="", font=ctk.CTkFont(size=12), text_color="#888")
        self.lbl_prog_speed.pack(side="left", padx=(20, 0))
        self.lbl_prog_eta = ctk.CTkLabel(info_row, text="", font=ctk.CTkFont(size=12), text_color="#888")
        self.lbl_prog_eta.pack(side="right")

        log_card = self._card(tab, "", "📝 처리 로그")
        self.log_text = ctk.CTkTextbox(log_card, height=180, font=ctk.CTkFont(family="Consolas", size=11), fg_color="#1e1e1e", text_color="#cccccc", corner_radius=8, state="disabled")
        self.log_text.pack(fill="both", expand=True)

        btn_row = ctk.CTkFrame(tab, fg_color="transparent")
        btn_row.pack(fill="x", pady=(10, 0))

        self.btn_pause = ctk.CTkButton(btn_row, text="⏸ 일시정지", fg_color="transparent", border_width=1, border_color="#e65100", text_color="#e65100", hover_color="#fff3e0", height=40, font=ctk.CTkFont(size=13, weight="bold"), command=self._toggle_pause)
        self.btn_pause.pack(side="left", fill="x", expand=True, padx=(0, 6))

        self.btn_stop = ctk.CTkButton(btn_row, text="■ 중지", fg_color="#fff5f5", border_width=1, border_color="#ffcdd2", text_color="#c62828", hover_color="#ffebee", height=40, font=ctk.CTkFont(size=13, weight="bold"), command=self._cancel_migration)
        self.btn_stop.pack(side="left", fill="x", expand=True, padx=(6, 0))

    # ==========================================================
    #  결과 탭
    # ==========================================================
    def _build_result_tab(self):
        tab = ctk.CTkScrollableFrame(self.tab_container, fg_color="transparent")
        self.tab_frames["result"] = tab

        self.result_banner = ctk.CTkFrame(tab, fg_color="#e8f5e9", corner_radius=14)
        self.result_banner.pack(fill="x", pady=(0, 10))
        inner_b = ctk.CTkFrame(self.result_banner, fg_color="transparent")
        inner_b.pack(pady=20)
        ctk.CTkLabel(inner_b, text="🎉", font=ctk.CTkFont(size=36)).pack()
        self.lbl_result_title = ctk.CTkLabel(inner_b, text="마이그레이션 완료!", font=ctk.CTkFont(size=18, weight="bold"), text_color="#2e7d32")
        self.lbl_result_title.pack(pady=(4, 2))
        self.lbl_result_summary = ctk.CTkLabel(inner_b, text="", font=ctk.CTkFont(size=12), text_color="#555")
        self.lbl_result_summary.pack()
        self.lbl_result_detail = ctk.CTkLabel(inner_b, text="", font=ctk.CTkFont(size=11), text_color="#888")
        self.lbl_result_detail.pack(pady=(2, 0))

        stats2 = ctk.CTkFrame(tab, fg_color="transparent")
        stats2.pack(fill="x", pady=(0, 10))
        stats2.columnconfigure((0, 1), weight=1)
        self.res_rate = self._stat_card(stats2, "📈", "성공률", "-", "#2e7d32", "#e8f5e9", 0)
        self.res_speed = self._stat_card(stats2, "⚡", "처리 속도", "-", "#1a73e8", "#e3f2fd", 1)

        stats3 = ctk.CTkFrame(tab, fg_color="transparent")
        stats3.pack(fill="x", pady=(0, 10))
        stats3.columnconfigure((0, 1), weight=1)
        self.res_pst_size = self._stat_card(stats3, "💾", "PST 크기", "-", "#7b1fa2", "#f3e5f5", 0)
        self.res_folders = self._stat_card(stats3, "📁", "폴더 생성", "-", "#e65100", "#fff3e0", 1)

        self.fail_card = self._card(tab, "", "❌ 실패 목록")
        self.fail_list_frame = ctk.CTkScrollableFrame(self.fail_card, height=120, fg_color="#fafafa", corner_radius=8)
        self.fail_list_frame.pack(fill="both", expand=True)

        btn_row2 = ctk.CTkFrame(tab, fg_color="transparent")
        btn_row2.pack(fill="x", pady=(10, 4))
        self.btn_csv = ctk.CTkButton(btn_row2, text="📋 실패 목록 CSV 저장", fg_color="transparent", border_width=1, border_color="#dadce0", text_color="#1a73e8", hover_color="#e3f2fd", height=40, font=ctk.CTkFont(size=12, weight="bold"), command=self._export_csv)
        self.btn_csv.pack(side="left", fill="x", expand=True, padx=(0, 4))
        self.btn_html = ctk.CTkButton(btn_row2, text="📄 HTML 리포트 저장", fg_color="transparent", border_width=1, border_color="#dadce0", text_color="#1a73e8", hover_color="#e3f2fd", height=40, font=ctk.CTkFont(size=12, weight="bold"), command=self._export_html_report)
        self.btn_html.pack(side="left", fill="x", expand=True, padx=(4, 0))

        self.btn_retry = ctk.CTkButton(tab, text="🔄 실패 건만 재시도", fg_color="transparent", border_width=1, border_color="#c62828", text_color="#c62828", hover_color="#ffebee", height=40, font=ctk.CTkFont(size=13, weight="bold"), command=self._retry_failed)
        self.btn_retry.pack(fill="x", pady=(4, 0))

    # ==========================================================
    #  UI 헬퍼
    # ==========================================================
    def _card(self, parent, step_text, title_text):
        card = ctk.CTkFrame(parent, corner_radius=14, fg_color="white", border_width=1, border_color="#eef0f2")
        card.pack(fill="x", pady=(0, 10))
        if step_text or title_text:
            header = ctk.CTkFrame(card, fg_color="transparent")
            header.pack(fill="x", padx=18, pady=(14, 0))
            if step_text:
                ctk.CTkLabel(header, text=step_text, font=ctk.CTkFont(size=10, weight="bold"), text_color="#1a73e8", fg_color="#e8f0fe", corner_radius=4, width=50, height=20).pack(side="left", padx=(0, 8))
            if title_text:
                ctk.CTkLabel(header, text=title_text, font=ctk.CTkFont(size=14, weight="bold")).pack(side="left")
        content = ctk.CTkFrame(card, fg_color="transparent")
        content.pack(fill="both", expand=True, padx=18, pady=(10, 16))
        return content

    def _stat_card(self, parent, icon, label, value, color, bg, col):
        frame = ctk.CTkFrame(parent, fg_color=bg, corner_radius=12)
        frame.grid(row=0, column=col, sticky="ew", padx=4, pady=2)
        ctk.CTkLabel(frame, text=icon, font=ctk.CTkFont(size=18)).pack(pady=(12, 2))
        val_lbl = ctk.CTkLabel(frame, text=value, font=ctk.CTkFont(size=18, weight="bold"), text_color=color)
        val_lbl.pack()
        ctk.CTkLabel(frame, text=label, font=ctk.CTkFont(size=11), text_color="#777").pack(pady=(0, 10))
        return val_lbl

    # ==========================================================
    #  이벤트
    # ==========================================================
    def _browse_eml_folder(self):
        folder = filedialog.askdirectory(title="EML 파일이 있는 폴더를 선택하세요")
        if folder:
            self.var_eml_folder.set(folder)
            self._scan_eml_files(folder)

    def _scan_eml_files(self, folder):
        self.eml_files = []
        total_size = 0
        subfolder_set = set()

        if self.var_subfolders.get():
            for root, dirs, files in os.walk(folder):
                rel = os.path.relpath(root, folder)
                rel = "" if rel == "." else rel
                if rel:
                    subfolder_set.add(rel.split(os.sep)[0])
                for f in sorted(files):
                    if f.lower().endswith(".eml"):
                        fpath = os.path.join(root, f)
                        self.eml_files.append((fpath, rel))
                        total_size += os.path.getsize(fpath)
        else:
            for f in sorted(os.listdir(folder)):
                if f.lower().endswith(".eml"):
                    fpath = os.path.join(folder, f)
                    self.eml_files.append((fpath, ""))
                    total_size += os.path.getsize(fpath)

        count = len(self.eml_files)
        sub_info = f" (하위 폴더 {len(subfolder_set)}개 포함)" if subfolder_set else ""
        est_pst = format_bytes(int(total_size * 1.15))

        self.lbl_eml_info.configure(
            text=f"✅ 발견: {count:,}개 파일{sub_info} · 총 {format_bytes(total_size)} · 예상 PST: ~{est_pst}",
            text_color="#2e7d32"
        )

    def _on_folder_option_change(self):
        folder = self.var_eml_folder.get().strip()
        if folder and os.path.isdir(folder):
            self._scan_eml_files(folder)

    def _browse_pst_path(self):
        path = filedialog.asksaveasfilename(
            title="PST 파일 저장 위치", defaultextension=".pst",
            filetypes=[("Outlook 데이터 파일", "*.pst")],
            initialfile=f"메일백업_{datetime.date.today().strftime('%Y%m%d')}.pst",
        )
        if path:
            self.var_pst_path.set(path)

    def _toggle_date_filter(self):
        if self.var_date_filter.get():
            self.date_filter_frame.pack(fill="x", pady=(0, 4))
        else:
            self.date_filter_frame.pack_forget()

    def _on_batch_change(self, value):
        self.lbl_batch.configure(text=f"{int(value)}건")

    def _show_preview(self):
        if not self.eml_files:
            messagebox.showinfo("안내", "먼저 EML 폴더를 선택하세요.")
            return
        if self.preview_frame is not None:
            self.preview_frame.destroy()
            self.preview_frame = None
            self.btn_preview.configure(text="🔍 임포트 대상 미리보기 (최근 10건)")
            return

        self.btn_preview.configure(text="🔍 미리보기 닫기")
        parent = self.tab_frames["setup"]
        self.preview_frame = ctk.CTkFrame(parent, corner_radius=14, fg_color="white", border_width=1, border_color="#eef0f2")
        self.btn_start.pack_forget()
        self.preview_frame.pack(fill="x", pady=(0, 8))
        self.btn_start.pack(fill="x", pady=(8, 4))

        ctk.CTkLabel(self.preview_frame, text="  🔍 미리보기 (최근 10건)", font=ctk.CTkFont(size=13, weight="bold")).pack(anchor="w", padx=14, pady=(12, 6))

        sample = self.eml_files[-10:] if len(self.eml_files) >= 10 else self.eml_files
        for fpath, rel in reversed(sample):
            info = parse_eml_header(fpath)
            row = ctk.CTkFrame(self.preview_frame, fg_color="transparent")
            row.pack(fill="x", padx=18, pady=2)
            ctk.CTkLabel(row, text=info["date_str"][:10] if info["date_str"] else "날짜없음", font=ctk.CTkFont(size=11), text_color="#888", width=80).pack(side="left")
            ctk.CTkLabel(row, text=info["from"][:12], font=ctk.CTkFont(size=11), text_color="#555", fg_color="#f0f4f8", corner_radius=4, width=85, height=22).pack(side="left", padx=(4, 8))
            ctk.CTkLabel(row, text=info["subject"][:50], font=ctk.CTkFont(size=11), text_color="#333").pack(side="left", fill="x", expand=True)

        ctk.CTkFrame(self.preview_frame, fg_color="transparent", height=10).pack()

    # ==========================================================
    #  로그
    # ==========================================================
    def _log(self, message):
        timestamp = datetime.datetime.now().strftime("%H:%M:%S")
        line = f"[{timestamp}] {message}\n"
        self.log_text.configure(state="normal")
        self.log_text.insert("end", line)
        self.log_text.see("end")
        self.log_text.configure(state="disabled")

    # ==========================================================
    #  마이그레이션
    # ==========================================================
    def _start_migration(self):
        eml_folder = self.var_eml_folder.get().strip()
        pst_path = self.var_pst_path.get().strip()

        if not eml_folder or not os.path.isdir(eml_folder):
            messagebox.showerror("오류", "유효한 EML 폴더를 선택하세요.")
            return
        if not pst_path:
            messagebox.showerror("오류", "PST 파일 저장 위치를 지정하세요.")
            return
        if not IS_WINDOWS:
            messagebox.showerror("오류", "Windows에서만 실행 가능합니다.\n(Outlook COM 자동화 필요)")
            return

        if os.path.exists(pst_path):
            if not messagebox.askyesno("확인", f"이미 존재하는 PST 파일입니다:\n{pst_path}\n\n기존 파일에 추가할까요?"):
                return

        date_from, date_to = None, None
        if self.var_date_filter.get():
            try:
                date_from = datetime.datetime.strptime(self.var_date_from.get().strip(), "%Y-%m-%d")
                date_to = datetime.datetime.strptime(self.var_date_to.get().strip(), "%Y-%m-%d").replace(hour=23, minute=59, second=59)
            except ValueError:
                messagebox.showerror("오류", "날짜 형식이 올바르지 않습니다. (YYYY-MM-DD)")
                return

        # 초기화
        self.is_running = True
        self.is_paused = False
        self.is_cancelled = False
        self.pause_event.set()
        self.success_count = 0
        self.fail_count = 0
        self.skip_count = 0
        self.failed_files = []

        self.progress_bar.set(0)
        self.lbl_progress_pct.configure(text="0.0%")
        self.stat_success.configure(text="0")
        self.stat_fail.configure(text="0")
        self.stat_skip.configure(text="0")
        self.log_text.configure(state="normal")
        self.log_text.delete("1.0", "end")
        self.log_text.configure(state="disabled")

        self.btn_start.configure(state="disabled")
        self.btn_pause.configure(text="⏸ 일시정지")
        self._show_tab("progress")

        thread = threading.Thread(target=self._run_migration, args=(eml_folder, pst_path, date_from, date_to), daemon=True)
        thread.start()

    def _toggle_pause(self):
        if self.is_paused:
            self.is_paused = False
            self.pause_event.set()
            self.btn_pause.configure(text="⏸ 일시정지")
            self.after(0, self._log, "▶ 재개합니다...")
        else:
            self.is_paused = True
            self.pause_event.clear()
            self.btn_pause.configure(text="▶ 재개")
            self.after(0, self._log, "⏸ 일시정지됨 — '재개' 버튼을 누르세요")

    def _cancel_migration(self):
        if self.is_running:
            self.is_cancelled = True
            self.pause_event.set()
            self.after(0, self._log, "⛔ 중지 요청됨...")

    def _run_migration(self, eml_folder, pst_path, date_from, date_to):
        import pythoncom
        import win32com.client
        pythoncom.CoInitialize()

        try:
            self.after(0, self._log, "=" * 50)
            self.after(0, self._log, "  EMLporter 마이그레이션 시작")
            self.after(0, self._log, "=" * 50)

            if not self.eml_files:
                self._scan_eml_files(eml_folder)

            total = len(self.eml_files)
            self.total_files = total

            if total == 0:
                self.after(0, self._log, "❌ EML 파일을 찾을 수 없습니다.")
                return

            self.after(0, self._log, f"📊 총 {total:,}개 파일 대상")

            seen_hashes = set()
            skip_dup = self.var_skip_dup.get()

            self.after(0, self._log, "🔄 Outlook 연결 중...")
            outlook = win32com.client.Dispatch("Outlook.Application")
            namespace = outlook.GetNamespace("MAPI")

            pst_abs = os.path.abspath(pst_path)
            pst_dir = os.path.dirname(pst_abs)
            if pst_dir and not os.path.exists(pst_dir):
                os.makedirs(pst_dir)

            namespace.AddStore(pst_abs)
            time.sleep(1)

            pst_root = None
            pst_basename = os.path.splitext(os.path.basename(pst_abs))[0]
            for i in range(namespace.Folders.Count, 0, -1):
                folder = namespace.Folders.Item(i)
                if pst_basename.lower() in folder.Name.lower():
                    pst_root = folder
                    break
            if pst_root is None:
                pst_root = namespace.Folders.Item(namespace.Folders.Count)

            self.after(0, self._log, f"✅ PST 연결: '{pst_root.Name}'")

            inbox = self._get_or_create_folder(pst_root, "받은편지함")
            created_folders = set()

            self.after(0, self._log, "")
            self.after(0, self._log, "▶ 임포트 시작...")
            self.start_time = time.time()
            batch_size = self.var_batch.get()

            for idx, (eml_path, rel_folder) in enumerate(self.eml_files):
                self.pause_event.wait()

                if self.is_cancelled:
                    self.after(0, self._log, "⛔ 사용자에 의해 중지됨")
                    break

                current = idx + 1
                fname = os.path.basename(eml_path)

                try:
                    header = parse_eml_header(eml_path)

                    # 날짜 필터
                    if date_from and header["date_obj"]:
                        if header["date_obj"] < date_from or header["date_obj"] > date_to:
                            self.skip_count += 1
                            self._update_ui(current)
                            continue

                    # 중복
                    if skip_dup:
                        mail_hash = compute_mail_hash(header)
                        if mail_hash in seen_hashes:
                            self.skip_count += 1
                            if self.skip_count <= 20:
                                self.after(0, self._log, f"  ⏭ 중복: {fname}")
                            self._update_ui(current)
                            continue
                        seen_hashes.add(mail_hash)

                    # 폴더
                    if rel_folder and self.var_subfolders.get():
                        target = self._ensure_subfolder_path(inbox, rel_folder)
                        if rel_folder not in created_folders:
                            created_folders.add(rel_folder)
                    else:
                        target = inbox

                    # 임포트
                    mail_item = outlook.CreateItemFromTemplate(eml_path)
                    mail_item.Move(target)
                    self.success_count += 1

                    if current % 100 == 0 or current == total:
                        elapsed = time.time() - self.start_time
                        rate = current / elapsed if elapsed > 0 else 0
                        eta = (total - current) / rate if rate > 0 else 0
                        self.after(0, self._log, f"  [{current:,}/{total:,}] {rate:.1f}건/초 · 남은: {format_seconds(eta)}")

                except Exception as e:
                    self.fail_count += 1
                    err_msg = str(e).replace("\n", " ")[:200]
                    self.failed_files.append((eml_path, err_msg))
                    self.after(0, self._log, f"  ❌ {fname}: {err_msg}")

                self._update_ui(current)

                if current % batch_size == 0:
                    gc.collect()
                    self.after(0, self._log, f"  🔄 메모리 정리 (배치 {current // batch_size})")
                    time.sleep(0.3)

            self.elapsed_total = time.time() - self.start_time
            self.after(0, self._log, "")
            self.after(0, self._log, "=" * 50)
            self.after(0, self._log, f"  완료! 성공:{self.success_count:,} 실패:{self.fail_count:,} 건너뜀:{self.skip_count:,}")
            self.after(0, self._log, f"  소요: {format_seconds(self.elapsed_total)}")
            self.after(0, self._log, "=" * 50)

            pst_size = os.path.getsize(pst_abs) if os.path.exists(pst_abs) else 0
            self.after(0, self._populate_results, pst_size, len(created_folders))

        except Exception as e:
            self.after(0, self._log, f"💥 치명적 오류: {str(e)}")
            self.after(0, lambda: messagebox.showerror("오류", f"마이그레이션 오류:\n\n{str(e)}\n\nOutlook이 실행 중인지 확인하세요."))
        finally:
            pythoncom.CoUninitialize()
            self.after(0, self._finish_migration)

    # ==========================================================
    #  UI 업데이트
    # ==========================================================
    def _update_ui(self, current):
        pct = (current / self.total_files) * 100 if self.total_files > 0 else 0
        elapsed = time.time() - self.start_time
        rate = current / elapsed if elapsed > 0 else 0
        eta = (self.total_files - current) / rate if rate > 0 else 0
        self.after(0, self._set_progress_ui, pct, current, rate, eta)

    def _set_progress_ui(self, pct, current, rate, eta):
        self.progress_bar.set(pct / 100)
        self.lbl_progress_pct.configure(text=f"{pct:.1f}%")
        self.lbl_prog_count.configure(text=f"{current:,} / {self.total_files:,}건")
        self.lbl_prog_speed.configure(text=f"⚡ {rate:.1f}건/초")
        self.lbl_prog_eta.configure(text=f"⏱ 남은: ~{format_seconds(eta)}")
        self.stat_success.configure(text=f"{self.success_count:,}")
        self.stat_fail.configure(text=f"{self.fail_count:,}")
        self.stat_skip.configure(text=f"{self.skip_count:,}")

    def _populate_results(self, pst_size, folder_count):
        rate_pct = (self.success_count / (self.success_count + self.fail_count) * 100) if (self.success_count + self.fail_count) > 0 else 0
        total_processed = self.success_count + self.fail_count + self.skip_count
        speed = total_processed / self.elapsed_total if self.elapsed_total > 0 else 0

        self.lbl_result_summary.configure(text=f"총 {self.total_files:,}건 중  {self.success_count:,}건 성공 · {self.fail_count:,}건 실패 · {self.skip_count:,}건 건너뜀")
        self.lbl_result_detail.configure(text=f"소요 시간: {format_seconds(self.elapsed_total)} · PST 크기: {format_bytes(pst_size)}")

        self.res_rate.configure(text=f"{rate_pct:.1f}%")
        self.res_speed.configure(text=f"{speed:.1f}건/초")
        self.res_pst_size.configure(text=format_bytes(pst_size))
        self.res_folders.configure(text=f"{folder_count}개")

        for w in self.fail_list_frame.winfo_children():
            w.destroy()

        if not self.failed_files:
            ctk.CTkLabel(self.fail_list_frame, text="실패한 파일이 없습니다 🎉", font=ctk.CTkFont(size=12), text_color="#2e7d32").pack(pady=20)
            self.btn_retry.configure(state="disabled")
        else:
            self.btn_retry.configure(text=f"🔄 실패 건만 재시도 ({self.fail_count:,}건)", state="normal")
            for fpath, reason in self.failed_files[:50]:
                row = ctk.CTkFrame(self.fail_list_frame, fg_color="transparent")
                row.pack(fill="x", padx=4, pady=3)
                ctk.CTkLabel(row, text=os.path.basename(fpath), font=ctk.CTkFont(size=11, weight="bold"), text_color="#333").pack(anchor="w")
                ctk.CTkLabel(row, text=reason[:80], font=ctk.CTkFont(size=10), text_color="#c62828").pack(anchor="w")

        self._show_tab("result")

    def _finish_migration(self):
        self.is_running = False
        self.btn_start.configure(state="normal")

    # ==========================================================
    #  재시도
    # ==========================================================
    def _retry_failed(self):
        if not self.failed_files:
            return
        if not messagebox.askyesno("확인", f"실패한 {len(self.failed_files):,}건을 재시도할까요?"):
            return

        self.eml_files = [(fpath, "") for fpath, _ in self.failed_files]
        self.failed_files = []
        self.success_count = 0
        self.fail_count = 0
        self.skip_count = 0
        self.total_files = len(self.eml_files)

        pst_path = self.var_pst_path.get().strip()
        self.is_running = True
        self.is_paused = False
        self.is_cancelled = False
        self.pause_event.set()

        self.progress_bar.set(0)
        self.stat_success.configure(text="0")
        self.stat_fail.configure(text="0")
        self.stat_skip.configure(text="0")
        self.log_text.configure(state="normal")
        self.log_text.delete("1.0", "end")
        self.log_text.configure(state="disabled")

        self.btn_start.configure(state="disabled")
        self.btn_pause.configure(text="⏸ 일시정지")
        self._show_tab("progress")

        thread = threading.Thread(target=self._run_migration, args=(os.path.dirname(self.eml_files[0][0]), pst_path, None, None), daemon=True)
        thread.start()

    # ==========================================================
    #  CSV
    # ==========================================================
    def _export_csv(self):
        if not self.failed_files:
            messagebox.showinfo("안내", "실패한 파일이 없습니다.")
            return
        path = filedialog.asksaveasfilename(title="CSV 저장", defaultextension=".csv", filetypes=[("CSV", "*.csv")], initialfile=f"EMLporter_실패목록_{datetime.date.today().strftime('%Y%m%d')}.csv")
        if not path:
            return
        with open(path, "w", newline="", encoding="utf-8-sig") as f:
            writer = csv.writer(f)
            writer.writerow(["번호", "파일 경로", "파일명", "오류 내용"])
            for i, (fpath, err) in enumerate(self.failed_files, 1):
                writer.writerow([i, fpath, os.path.basename(fpath), err])
        messagebox.showinfo("완료", f"CSV 저장 완료: {path}")

    # ==========================================================
    #  HTML 리포트
    # ==========================================================
    def _export_html_report(self):
        path = filedialog.asksaveasfilename(title="HTML 리포트 저장", defaultextension=".html", filetypes=[("HTML", "*.html")], initialfile=f"EMLporter_리포트_{datetime.date.today().strftime('%Y%m%d')}.html")
        if not path:
            return

        rate_pct = (self.success_count / (self.success_count + self.fail_count) * 100) if (self.success_count + self.fail_count) > 0 else 0
        total_processed = self.success_count + self.fail_count + self.skip_count
        speed = total_processed / self.elapsed_total if self.elapsed_total > 0 else 0

        fail_rows = ""
        for i, (fpath, err) in enumerate(self.failed_files, 1):
            fail_rows += f"<tr><td>{i}</td><td>{os.path.basename(fpath)}</td><td style='color:#c62828'>{err[:100]}</td></tr>\n"

        html = f"""<!DOCTYPE html>
<html lang="ko"><head><meta charset="UTF-8"><title>EMLporter 리포트</title>
<style>
body{{font-family:'Segoe UI','Malgun Gothic',sans-serif;max-width:800px;margin:40px auto;padding:0 20px;color:#333}}
.hd{{background:linear-gradient(135deg,#1a73e8,#4285f4);color:#fff;padding:30px;border-radius:16px;margin-bottom:24px}}
.hd h1{{margin:0;font-size:24px}} .hd p{{margin:4px 0 0;opacity:.85;font-size:14px}}
.st{{display:grid;grid-template-columns:repeat(4,1fr);gap:12px;margin-bottom:24px}}
.sc{{background:#f8f9fa;border-radius:12px;padding:20px;text-align:center}}
.sc .v{{font-size:28px;font-weight:700}} .sc .l{{font-size:12px;color:#888;margin-top:4px}}
.s1 .v{{color:#2e7d32}} .s2 .v{{color:#c62828}} .s3 .v{{color:#e65100}} .s4 .v{{color:#1a73e8}}
.sm{{background:#e8f5e9;border-radius:12px;padding:20px;text-align:center;margin-bottom:24px}}
.sm h2{{color:#2e7d32;margin:0 0 8px}}
table{{width:100%;border-collapse:collapse;margin-top:16px}}
th,td{{padding:10px 12px;text-align:left;border-bottom:1px solid #eee;font-size:13px}}
th{{background:#f8f9fa;font-weight:600}}
.ft{{text-align:center;color:#aaa;font-size:11px;margin-top:40px}}
</style></head><body>
<div class="hd"><h1>📧 EMLporter 마이그레이션 리포트</h1><p>{datetime.datetime.now().strftime('%Y년 %m월 %d일 %H:%M')} 생성</p></div>
<div class="sm"><h2>✅ 마이그레이션 완료</h2><p>총 {self.total_files:,}건 처리 · 소요: {format_seconds(self.elapsed_total)}</p></div>
<div class="st">
<div class="sc s1"><div class="v">{self.success_count:,}</div><div class="l">성공</div></div>
<div class="sc s2"><div class="v">{self.fail_count:,}</div><div class="l">실패</div></div>
<div class="sc s3"><div class="v">{self.skip_count:,}</div><div class="l">건너뜀</div></div>
<div class="sc s4"><div class="v">{rate_pct:.1f}%</div><div class="l">성공률</div></div>
</div>
<h3>📋 설정 정보</h3><table>
<tr><th>EML 폴더</th><td>{self.var_eml_folder.get()}</td></tr>
<tr><th>PST 경로</th><td>{self.var_pst_path.get()}</td></tr>
<tr><th>하위 폴더</th><td>{'포함' if self.var_subfolders.get() else '미포함'}</td></tr>
<tr><th>중복 감지</th><td>{'사용' if self.var_skip_dup.get() else '미사용'}</td></tr>
<tr><th>날짜 필터</th><td>{'사용 (' + self.var_date_from.get() + ' ~ ' + self.var_date_to.get() + ')' if self.var_date_filter.get() else '미사용'}</td></tr>
<tr><th>처리 속도</th><td>{speed:.1f}건/초</td></tr>
</table>
{"<h3>❌ 실패 목록 (" + str(self.fail_count) + "건)</h3><table><tr><th>#</th><th>파일명</th><th>오류</th></tr>" + fail_rows + "</table>" if self.failed_files else ""}
<div class="ft">Generated by EMLporter v2.0</div></body></html>"""

        with open(path, "w", encoding="utf-8") as f:
            f.write(html)
        messagebox.showinfo("완료", f"HTML 리포트 저장 완료:\n{path}")

    # ==========================================================
    #  Outlook 폴더
    # ==========================================================
    @staticmethod
    def _get_or_create_folder(parent_folder, name):
        for i in range(1, parent_folder.Folders.Count + 1):
            if parent_folder.Folders.Item(i).Name == name:
                return parent_folder.Folders.Item(i)
        return parent_folder.Folders.Add(name)

    @staticmethod
    def _ensure_subfolder_path(base_folder, relative_path):
        current = base_folder
        for part in relative_path.replace("/", "\\").split("\\"):
            if part:
                current = EMLporterApp._get_or_create_folder(current, part)
        return current


# ==============================================================
if __name__ == "__main__":
    app = EMLporterApp()
    app.mainloop()
