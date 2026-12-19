# tsukasamiyashita/checkdailyreports/CheckDailyReports-94e7e606e86357cba1e8adce22bf563302ea0859/app.py
import os
import io
import re
import csv
import sys
import time
import json
import threading
import subprocess
from datetime import datetime, date
from concurrent.futures import ThreadPoolExecutor, wait, FIRST_COMPLETED
import tkinter as tk
from tkinter import filedialog, messagebox, ttk
import openpyxl
from openpyxl.utils import column_index_from_string


class FileReadTimeoutError(TimeoutError):
    """ファイルの読み込みがタイムアウトした際に送出される例外"""
    pass


class FileReadCancelledError(Exception):
    """ユーザーの中止操作によりファイル読み込みが中断された際に送出される例外"""
    pass

def resource_path(relative_path):
    """ Get absolute path to resource, works for dev and for PyInstaller """
    try:
        # PyInstaller creates a temp folder and stores path in _MEIPASS
        base_path = sys._MEIPASS
    except Exception:
        # スクリプトファイルが置かれているディレクトリを基準とする
        base_path = os.path.dirname(os.path.abspath(__file__))

    return os.path.join(base_path, relative_path)

def get_app_data_dir():
    """ 実行ファイルまたはスクリプトのあるディレクトリ配下の「CheckDailyReportsSettings」フォルダパスを取得し、なければ作成する """
    if getattr(sys, 'frozen', False):
        # PyInstaller環境 (.exe実行時)
        base_dir = os.path.dirname(sys.executable)
    else:
        # 通常のスクリプト実行時
        base_dir = os.path.dirname(os.path.abspath(__file__))
    
    target_dir = os.path.join(base_dir, "CheckDailyReportsSettings")
    if not os.path.exists(target_dir):
        try:
            os.makedirs(target_dir)
        except Exception as e:
            print(f"Failed to create directory {target_dir}: {e}")
    return target_dir

class DailyReportCheckerApp:
    # ネットワークドライブや他者が開いているファイルでハングするのを防ぐための読み込み設定
    FILE_READ_TIMEOUT_SEC = 20.0
    FILE_READ_RETRY_COUNT = 1
    FILE_READ_RETRY_WAIT_SEC = 0.5
    # 複数ファイル並列チェック時の最大ワーカー数
    MAX_WORKER_THREADS = 4

    def __init__(self, root):
        self.root = root
        self.root.title("CheckDailyReports-v1.3.0")
        self.root.geometry("900x750")
        self.root.minsize(800, 600)
        
        # Windowsのタスクバーにカスタムアイコンを正しく表示するための処理
        try:
            import ctypes
            myappid = 'tsukasamiyashita.checkdailyreports.checker.v1.3.0'
            ctypes.windll.shell32.SetCurrentProcessExplicitAppUserModelID(myappid)
        except Exception:
            pass
            
        # アイコンの設定 (default引数を使用してすべてのToplevelウィンドウへ適用)
        icon_path = resource_path("icon.ico")
        if os.path.exists(icon_path):
            try:
                self.root.iconbitmap(default=icon_path)
            except Exception:
                pass
        
        # 起動時にウィンドウを最大化
        try:
            self.root.state('zoomed')
        except tk.TclError:
            # Linux等の環境でzoomedがサポートされていない場合のフォールバック
            self.root.attributes('-zoomed', True)

        # スタイル設定（常にライトモード固定）
        self.style = ttk.Style()
        self.style.theme_use("clam")
        
        # 配色定義（ライトモード統一パレット）
        self.bg_color = "#f3f4f6"
        self.card_bg = "#ffffff"
        self.border_color = "#e2e8f0"
        self.primary_color = "#2563eb"
        self.primary_hover = "#1d4ed8"
        self.accent_color = "#dc2626"
        self.success_color = "#059669"
        self.text_primary = "#0f172a"
        self.text_secondary = "#475569"
        
        self.root.configure(bg=self.bg_color)
        
        # 各種 ttk ウィジェットをライトモードで統一
        self.style.configure("TFrame", background=self.bg_color)
        self.style.configure("Card.TFrame", background=self.card_bg)
        self.style.configure("Card.TLabel", background=self.card_bg, foreground=self.text_primary, font=("Yu Gothic UI", 9))
        self.style.configure("Card.TCheckbutton", background=self.card_bg, foreground=self.text_primary, font=("Yu Gothic UI", 9))
        self.style.map("Card.TCheckbutton", background=[("active", self.card_bg)])
        self.style.configure("TButton", font=("Yu Gothic UI", 9), padding=(8, 3), background="#f8fafc", foreground="#1e293b", bordercolor="#cbd5e1")
        self.style.map("TButton", background=[("active", "#e2e8f0"), ("disabled", "#f1f5f9")], foreground=[("disabled", "#94a3b8")])
        self.style.configure("Compact.TButton", font=("Yu Gothic UI", 8), padding=(6, 1), background="#f8fafc", foreground="#1e293b", bordercolor="#cbd5e1")
        self.style.map("Compact.TButton", background=[("active", "#e2e8f0"), ("disabled", "#f1f5f9")], foreground=[("disabled", "#94a3b8")])
        self.style.configure("TEntry", fieldbackground="#ffffff", foreground="#0f172a", bordercolor="#cbd5e1", lightcolor="#cbd5e1", darkcolor="#cbd5e1")
        self.style.configure("TCombobox", fieldbackground="#ffffff", background="#f8fafc", foreground="#0f172a", bordercolor="#cbd5e1")
        self.style.configure("Custom.Horizontal.TProgressbar", troughcolor="#e2e8f0", background=self.primary_color, bordercolor="#e2e8f0", lightcolor=self.primary_color, darkcolor=self.primary_color, thickness=10)
        
        # Treeviewの表示スタイルカスタム（チェック結果一覧を見やすく大きめの文字・行高に設定）
        self.style.configure("Treeview", 
                             rowheight=32, 
                             font=("Yu Gothic UI", 11),
                             background="#ffffff",
                             fieldbackground="#ffffff",
                             foreground="#1e293b",
                             bordercolor="#e2e8f0")
        self.style.configure("Treeview.Heading", 
                             font=("Yu Gothic UI", 10, "bold"),
                             background="#f1f5f9",
                             foreground="#1e3a8a",
                             relief="flat",
                             padding=(8, 7))
        self.style.map("Treeview.Heading", background=[("active", "#e2e8f0")])
        self.style.map("Treeview", background=[("selected", "#dbeafe")], foreground=[("selected", "#1e3a8a")])
        
        # 状態保持変数
        self.template_file = tk.StringVar() # 基準テンプレートファイルのパス
        self.filename_filter_var = tk.StringVar(value="") # ファイル名に含まれる文字フィルター(カンマ区切り可)
        self.auto_today_ym_var = tk.BooleanVar(value=True) # 起動時にファイル名フィルターを現在の年月(YYYY-MM)にする(デフォルトON)
        self.result_large_font = tk.BooleanVar(value=False) # 結果一覧の文字サイズ拡大モード
        self.settings_collapsed = False # 上部設定エリア(1・2)の折りたたみ状態
        
        # 行・列の設定変数（UI非表示でもデフォルト値として機能）
        self.start_row_var = tk.StringVar(value="8")
        self.end_row_var = tk.StringVar(value="158")
        self.mng_col_var = tk.StringVar(value="B")
        self.kat_col_var = tk.StringVar(value="I")
        self.sag_col_var = tk.StringVar(value="K")
        self.tot_col_var = tk.StringVar(value="AR")

        # チェック項目別有効/無効設定変数
        self.cfg_check_smart_scan = tk.BooleanVar(value=True)       # 氏名・日付等スマートスキャン
        self.cfg_check_mng_no = tk.BooleanVar(value=True)          # 管理No未入力チェック
        self.cfg_check_code_integrity = tk.BooleanVar(value=True)  # コード未入力チェック（型枠・作業コード）
        self.cfg_check_numeric_format = tk.BooleanVar(value=True)  # 数値フォーマットチェック
        self.cfg_check_time_multiples = tk.BooleanVar(value=True)  # 時間単位（設定された倍数）チェック
        self.cfg_check_template_compare = tk.BooleanVar(value=True)# 基準テンプレート不整合チェック
        
        # 勤務時間単位チェックの倍数(分)設定
        self.cfg_time_multiple_val = tk.StringVar(value="60")
        
        self.is_processing = False
        self.cancel_requested = False
        self.template_cache = {} # テンプレートセルのキャッシュ
        self.template_cache_key = None # テンプレート再利用判定用のキャッシュキー
        
        # フィルター・ソート用データ保持
        self.all_error_data = [] # 検出された全エラーデータをメモリ保持
        self.detected_error_types = set(["すべて"]) # 検出されたユニークなエラー区分の保持用
        self.sort_col = None
        self.sort_reverse = False
        self._filter_debounce_id = None
        self._check_start_time = None

        # UIの構築
        self._build_ui()

        # メニューバーの構築
        self._build_menu()

        # 保存されているデフォルト設定の読み込み
        self._load_config()

        # ウィンドウを閉じるイベントを設定
        self.root.protocol("WM_DELETE_WINDOW", self._on_closing)

    def _center_popup(self, popup, width, height):
        """サブウィンドウを親ウィンドウの中央付近に配置する"""
        try:
            popup.update_idletasks()
            rx = self.root.winfo_rootx()
            ry = self.root.winfo_rooty()
            rw = self.root.winfo_width()
            rh = self.root.winfo_height()
            x = max(0, rx + (rw - width) // 2)
            y = max(0, ry + (rh - height) // 2)
            popup.geometry(f"{width}x{height}+{x}+{y}")
        except Exception:
            popup.geometry(f"{width}x{height}")

    def _create_section_card(self, parent, title, right_hint=None, expand=False, use_pack=True, body_padx=12, body_pady=8):
        """ライトモード統一の白カードセクション（見出しバー＋本体フレーム）を生成する"""
        card = tk.Frame(
            parent,
            bg=self.card_bg,
            highlightthickness=1,
            highlightbackground=self.border_color
        )
        if use_pack:
            card.pack(fill=tk.BOTH if expand else tk.X, expand=expand, pady=(0, 8))

        header = tk.Frame(card, bg="#f8fafc", padx=12, pady=5)
        header.pack(fill=tk.X, side=tk.TOP)

        tk.Label(
            header,
            text=title,
            font=("Yu Gothic UI", 9, "bold"),
            bg="#f8fafc",
            fg="#1e3a8a",
            anchor="w"
        ).pack(side=tk.LEFT)

        if right_hint:
            tk.Label(
                header,
                text=right_hint,
                font=("Yu Gothic UI", 8),
                bg="#f8fafc",
                fg="#64748b",
                anchor="e"
            ).pack(side=tk.RIGHT)

        tk.Frame(card, bg=self.border_color, height=1).pack(fill=tk.X, side=tk.TOP)

        body = tk.Frame(card, bg=self.card_bg, padx=body_padx, pady=body_pady)
        body.pack(fill=tk.BOTH if expand else tk.X, expand=expand)
        return card, header, body

    def _apply_result_font_size(self):
        """結果一覧(Treeview)の文字サイズ・行高を反映する"""
        if self.result_large_font.get():
            self.style.configure("Treeview", rowheight=38, font=("Yu Gothic UI", 13))
            self.style.configure("Treeview.Heading", font=("Yu Gothic UI", 11, "bold"), padding=(8, 8))
            if hasattr(self, "font_size_btn"):
                self.font_size_btn.config(text="文字: 大")
        else:
            self.style.configure("Treeview", rowheight=32, font=("Yu Gothic UI", 11))
            self.style.configure("Treeview.Heading", font=("Yu Gothic UI", 10, "bold"), padding=(8, 7))
            if hasattr(self, "font_size_btn"):
                self.font_size_btn.config(text="文字: 標準")

    def _toggle_result_font_size(self):
        """結果一覧の文字サイズ(標準 / 大)を切り替える"""
        self.result_large_font.set(not self.result_large_font.get())
        self._apply_result_font_size()

    def _toggle_settings_panel(self):
        """上部設定エリア(1・2)の表示／折りたたみを切り替えて結果一覧を最大化する"""
        if self.settings_collapsed:
            self.settings_panel.pack(fill=tk.X, pady=(0, 8), before=self.action_row)
            self.settings_collapsed = False
            self.toggle_settings_btn.config(text="設定を隠す ▲")
        else:
            self.settings_panel.pack_forget()
            self.settings_collapsed = True
            self.toggle_settings_btn.config(text="設定を表示 ▼")

    def _update_check_summary(self):
        """右カラムのチェック項目サマリー表示を最新状態へ更新する"""
        if not hasattr(self, "check_summary_label"):
            return
        flags = [
            self.cfg_check_smart_scan.get(),
            self.cfg_check_mng_no.get(),
            self.cfg_check_code_integrity.get(),
            self.cfg_check_numeric_format.get(),
            self.cfg_check_time_multiples.get(),
            self.cfg_check_template_compare.get(),
        ]
        enabled_cnt = sum(1 for f in flags if f)
        mult = self.cfg_time_multiple_val.get().strip() or "60"
        self.check_summary_label.config(
            text=f"有効なチェック項目: {enabled_cnt} / {len(flags)} 項目（勤務時間単位: {mult}分）"
        )

    def _build_ui(self):
        # ==========================================
        # スリム化したトップブランドヘッダー（縦幅を抑えて結果一覧を広く確保）
        # ==========================================
        top_bar = tk.Frame(self.root, bg=self.primary_color, padx=16, pady=8)
        top_bar.pack(fill=tk.X, side=tk.TOP)

        tk.Label(
            top_bar, 
            text="日報入力ミス自動チェックツール", 
            font=("Yu Gothic UI", 13, "bold"),
            bg=self.primary_color,
            fg="#ffffff"
        ).pack(side=tk.LEFT)

        tk.Label(
            top_bar,
            text="v1.3.0",
            font=("Yu Gothic UI", 8, "bold"),
            bg="#1d4ed8",
            fg="#dbeafe",
            padx=7,
            pady=2
        ).pack(side=tk.LEFT, padx=(8, 12))

        tk.Label(
            top_bar,
            text="Excelファイルを変更せず安全に一括検証",
            font=("Yu Gothic UI", 8),
            bg=self.primary_color,
            fg="#dbeafe"
        ).pack(side=tk.LEFT)

        help_quick_btn = tk.Button(
            top_bar,
            text="ご利用ガイド / ヘルプ",
            font=("Yu Gothic UI", 9, "bold"),
            bg="#1d4ed8",
            fg="#ffffff",
            activebackground="#1e40af",
            activeforeground="#ffffff",
            relief=tk.FLAT,
            padx=12,
            pady=4,
            cursor="hand2",
            command=self._show_readme_help
        )
        help_quick_btn.pack(side=tk.RIGHT)

        # メインコンテナ
        main_frame = tk.Frame(self.root, bg=self.bg_color, padx=12, pady=8)
        main_frame.pack(fill=tk.BOTH, expand=True)

        # ==========================================
        # 上部設定エリア（1と2を横並び2カラム配置＋折りたたみ対応で縦スペースを大幅節約）
        # ==========================================
        self.settings_panel = tk.Frame(main_frame, bg=self.bg_color)
        self.settings_panel.pack(fill=tk.X, pady=(0, 8))
        self.settings_panel.columnconfigure(0, weight=3)
        self.settings_panel.columnconfigure(1, weight=2)

        # --- 左カラム: 1. 対象フォルダ選択 & ファイル名フィルター ---
        folder_card, _, folder_body = self._create_section_card(
            self.settings_panel,
            "1. 対象フォルダ選択 (複数登録可能)",
            right_hint="サブフォルダも自動探索",
            use_pack=False,
            body_padx=10,
            body_pady=7
        )
        folder_card.grid(row=0, column=0, sticky="nsew", padx=(0, 8))

        folder_top_row = tk.Frame(folder_body, bg=self.card_bg)
        folder_top_row.pack(fill=tk.X, expand=True)

        list_container = tk.Frame(folder_top_row, bg=self.card_bg, highlightthickness=1, highlightbackground="#cbd5e1")
        list_container.pack(side=tk.LEFT, fill=tk.BOTH, expand=True, padx=(0, 6))

        self.folder_scrollbar = ttk.Scrollbar(list_container, orient=tk.VERTICAL)
        self.folder_scrollbar.pack(side=tk.RIGHT, fill=tk.Y)

        self.folder_listbox = tk.Listbox(
            list_container, 
            height=2, 
            font=("Yu Gothic UI", 9),
            bg="#ffffff",
            fg="#0f172a",
            selectbackground="#dbeafe",
            selectforeground="#1e3a8a",
            bd=0,
            highlightthickness=0,
            yscrollcommand=self.folder_scrollbar.set,
            selectmode=tk.SINGLE
        )
        self.folder_listbox.pack(side=tk.LEFT, fill=tk.BOTH, expand=True, padx=4, pady=2)
        self.folder_scrollbar.config(command=self.folder_listbox.yview)

        btn_container = tk.Frame(folder_top_row, bg=self.card_bg)
        btn_container.pack(side=tk.RIGHT, fill=tk.Y)

        ttk.Button(btn_container, text="追加 (＋)", width=9, style="Compact.TButton", command=self._add_folder).pack(fill=tk.X, pady=(0, 2))
        ttk.Button(btn_container, text="削除 (ー)", width=9, style="Compact.TButton", command=self._remove_folder).pack(fill=tk.X, pady=(0, 2))
        ttk.Button(btn_container, text="保存", width=9, style="Compact.TButton", command=self._save_config_with_message).pack(fill=tk.X)

        # ファイル名フィルター入力行
        file_filter_row1 = tk.Frame(folder_body, bg=self.card_bg)
        file_filter_row1.pack(fill=tk.X, pady=(6, 0))

        tk.Label(
            file_filter_row1,
            text="ファイル名フィルター:",
            font=("Yu Gothic UI", 9),
            bg=self.card_bg,
            fg=self.text_secondary
        ).pack(side=tk.LEFT, padx=(0, 6))

        self.filename_filter_entry = ttk.Entry(
            file_filter_row1,
            textvariable=self.filename_filter_var,
            font=("Yu Gothic UI", 9)
        )
        self.filename_filter_entry.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=(0, 4))

        ttk.Button(
            file_filter_row1,
            text="クリア",
            width=7,
            command=lambda: self.filename_filter_var.set("")
        ).pack(side=tk.LEFT)

        # 年月ショートカット & 起動時自動設定行
        file_filter_row2 = tk.Frame(folder_body, bg=self.card_bg)
        file_filter_row2.pack(fill=tk.X, pady=(4, 0))

        self.today_ym_btn = ttk.Button(
            file_filter_row2,
            text="現在の年月",
            width=10,
            command=self._set_filename_filter_today_ym
        )
        self.today_ym_btn.pack(side=tk.LEFT, padx=(0, 4))

        self.prev_ym_btn = ttk.Button(
            file_filter_row2,
            text="先月の年月",
            width=10,
            command=self._set_filename_filter_prev_ym
        )
        self.prev_ym_btn.pack(side=tk.LEFT, padx=(0, 10))

        self.auto_today_ym_chk = ttk.Checkbutton(
            file_filter_row2,
            text="起動時に現在の年月を自動設定",
            variable=self.auto_today_ym_var,
            style="Card.TCheckbutton"
        )
        self.auto_today_ym_chk.pack(side=tk.LEFT)

        # --- 右カラム: 2. 基準テンプレートファイル選択 ---
        template_card, _, template_body = self._create_section_card(
            self.settings_panel,
            "2. 基準テンプレートファイル選択",
            right_hint="書き換え比較用・自動キャッシュ",
            use_pack=False,
            body_padx=10,
            body_pady=7
        )
        template_card.grid(row=0, column=1, sticky="nsew")

        temp_row = tk.Frame(template_body, bg=self.card_bg)
        temp_row.pack(fill=tk.X, pady=(2, 6))

        self.template_entry = ttk.Entry(temp_row, textvariable=self.template_file, font=("Yu Gothic UI", 9))
        self.template_entry.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=(0, 5))

        ttk.Button(temp_row, text="参照...", width=8, command=self._browse_template).pack(side=tk.LEFT, padx=(0, 4))
        ttk.Button(temp_row, text="保存", width=6, command=self._save_config_with_message).pack(side=tk.LEFT)

        # チェック項目の現在状態サマリー（左右カードの高さを自然に揃える）
        summary_box = tk.Frame(template_body, bg="#f8fafc", highlightthickness=1, highlightbackground="#e2e8f0", padx=10, pady=6)
        summary_box.pack(fill=tk.BOTH, expand=True, pady=(4, 0))

        self.check_summary_label = tk.Label(
            summary_box,
            text="",
            font=("Yu Gothic UI", 9),
            bg="#f8fafc",
            fg="#334155",
            anchor="w"
        )
        self.check_summary_label.pack(fill=tk.X, anchor="w")

        tk.Label(
            summary_box,
            text="※ カンマ区切りで複数キーワード指定可（空欄で全件対象）",
            font=("Yu Gothic UI", 8),
            bg="#f8fafc",
            fg="#64748b",
            anchor="w"
        ).pack(fill=tk.X, anchor="w", pady=(2, 0))

        # ==========================================
        # アクションボタン & 進捗エリア + 設定折りたたみボタン
        # ==========================================
        self.action_row = tk.Frame(main_frame, bg=self.bg_color)
        self.action_row.pack(fill=tk.X, pady=(0, 8))

        self.start_btn = tk.Button(
            self.action_row, 
            text="チェック開始", 
            bg=self.primary_color, 
            fg="#ffffff", 
            font=("Yu Gothic UI", 10, "bold"),
            activebackground=self.primary_hover,
            activeforeground="#ffffff",
            relief=tk.FLAT,
            padx=18,
            pady=6,
            cursor="hand2",
            command=self._start_check_thread
        )
        self.start_btn.pack(side=tk.LEFT, padx=(0, 6))

        self.stop_btn = tk.Button(
            self.action_row, 
            text="中止", 
            bg="#9ca3af", 
            fg="#ffffff", 
            font=("Yu Gothic UI", 10, "bold"),
            activebackground="#b91c1c",
            activeforeground="#ffffff",
            relief=tk.FLAT,
            state=tk.DISABLED,
            padx=14,
            pady=6,
            cursor="hand2",
            command=self._stop_check
        )
        self.stop_btn.pack(side=tk.LEFT, padx=(0, 6))

        self.settings_btn = tk.Button(
            self.action_row, 
            text="チェック項目設定...", 
            bg=self.success_color, 
            fg="#ffffff", 
            font=("Yu Gothic UI", 10, "bold"),
            activebackground="#047857",
            activeforeground="#ffffff",
            relief=tk.FLAT,
            padx=14,
            pady=6,
            cursor="hand2",
            command=self._show_settings_popup
        )
        self.settings_btn.pack(side=tk.LEFT, padx=(0, 12))

        # 右端: 上部設定エリアの折りたたみトグル（一覧を最大限に広く表示可能）
        self.toggle_settings_btn = ttk.Button(
            self.action_row,
            text="設定を隠す ▲",
            width=14,
            command=self._toggle_settings_panel
        )
        self.toggle_settings_btn.pack(side=tk.RIGHT, padx=(10, 0))

        # 中央: 進捗バーとステータス
        self.progress_frame = tk.Frame(self.action_row, bg=self.bg_color)
        self.progress_frame.pack(side=tk.LEFT, fill=tk.X, expand=True)

        status_top_row = tk.Frame(self.progress_frame, bg=self.bg_color)
        status_top_row.pack(fill=tk.X)

        self.status_label = tk.Label(
            status_top_row, 
            text="フォルダを選択して「チェック開始」をクリックしてください。", 
            font=("Yu Gothic UI", 9),
            bg=self.bg_color,
            fg=self.text_secondary,
            anchor="w"
        )
        self.status_label.pack(side=tk.LEFT, fill=tk.X, expand=True)

        self.elapsed_label = tk.Label(
            status_top_row,
            text="",
            font=("Yu Gothic UI", 9, "bold"),
            bg=self.bg_color,
            fg="#1e40af",
            anchor="e"
        )
        self.elapsed_label.pack(side=tk.RIGHT, padx=(8, 0))

        self.progress_bar = ttk.Progressbar(
            self.progress_frame,
            orient="horizontal",
            mode="determinate",
            style="Custom.Horizontal.TProgressbar"
        )
        self.progress_bar.pack(fill=tk.X, pady=(3, 0))

        # ==========================================
        # 3. チェック結果一覧（画面の主役として最大面積・大きな文字で表示）
        # ==========================================
        _, list_header, list_body = self._create_section_card(
            main_frame,
            "3. チェック結果一覧 (エラー検出箇所)",
            right_hint="「開く ↗」クリックで該当セルを選択してExcel起動 / ダブルクリックで詳細 / 右クリックで操作",
            expand=True,
            body_padx=12,
            body_pady=8
        )

        # 見出しバー左横に件数バッジを配置して一目で把握できるようにする
        self.result_count_label = tk.Label(
            list_header,
            text="表示: 0 / 全 0 件",
            font=("Yu Gothic UI", 9, "bold"),
            bg="#dbeafe",
            fg="#1e40af",
            padx=9,
            pady=1
        )
        self.result_count_label.pack(side=tk.LEFT, padx=(10, 0))

        # フィルターバー & 表示サイズ・出力ボタン
        filter_bar = tk.Frame(list_body, bg=self.card_bg)
        filter_bar.pack(fill=tk.X, side=tk.TOP, pady=(0, 8))

        tk.Label(filter_bar, text="エラー区分:", font=("Yu Gothic UI", 9), bg=self.card_bg, fg=self.text_secondary).pack(side=tk.LEFT, padx=(0, 5))
        self.filter_type_var = tk.StringVar(value="すべて")
        self.filter_type_combobox = ttk.Combobox(filter_bar, textvariable=self.filter_type_var, state="readonly", width=22, font=("Yu Gothic UI", 9))
        self.filter_type_combobox.pack(side=tk.LEFT, padx=(0, 12))
        self.filter_type_combobox.bind("<<ComboboxSelected>>", self._on_filter_changed)
        self.filter_type_combobox.config(values=["すべて"])

        tk.Label(filter_bar, text="検索:", font=("Yu Gothic UI", 9), bg=self.card_bg, fg=self.text_secondary).pack(side=tk.LEFT, padx=(0, 5))
        self.filter_keyword_var = tk.StringVar()
        self.filter_keyword_entry = ttk.Entry(filter_bar, textvariable=self.filter_keyword_var, width=24, font=("Yu Gothic UI", 9))
        self.filter_keyword_entry.pack(side=tk.LEFT, padx=(0, 6))
        self.filter_keyword_entry.bind("<KeyRelease>", self._on_keyword_keyrelease)

        ttk.Button(filter_bar, text="解除", width=6, command=self._clear_filter).pack(side=tk.LEFT)

        ttk.Button(filter_bar, text="結果を印刷...", command=self._print_results).pack(side=tk.RIGHT)
        ttk.Button(filter_bar, text="CSV出力...", command=self._export_csv).pack(side=tk.RIGHT, padx=(0, 6))

        self.font_size_btn = ttk.Button(
            filter_bar,
            text="文字: 標準",
            width=10,
            command=self._toggle_result_font_size
        )
        self.font_size_btn.pack(side=tk.RIGHT, padx=(0, 6))

        # Treeview コンテナ
        tree_container = tk.Frame(list_body, bg=self.card_bg, highlightthickness=1, highlightbackground=self.border_color)
        tree_container.pack(fill=tk.BOTH, expand=True)

        scroll_y = ttk.Scrollbar(tree_container, orient=tk.VERTICAL)
        scroll_x = ttk.Scrollbar(tree_container, orient=tk.HORIZONTAL)

        cols = ("open_action", "file_path", "sheet_name", "cell_pos", "error_type", "detail")
        self.tree = ttk.Treeview(
            tree_container, 
            columns=cols, 
            show="headings", 
            yscrollcommand=scroll_y.set, 
            xscrollcommand=scroll_x.set
        )
        
        # 行の色分けタグ（ライトモード調和・視認性重視）
        self.tree.tag_configure("even", background="#ffffff", foreground="#0f172a")
        self.tree.tag_configure("odd", background="#f8fafc", foreground="#0f172a")
        self.tree.tag_configure("skip", background="#fffbeb", foreground="#92400e")
        self.tree.tag_configure("fail", background="#fef2f2", foreground="#991b1b")
        
        scroll_y.config(command=self.tree.yview)
        scroll_y.pack(side=tk.RIGHT, fill=tk.Y)
        scroll_x.config(command=self.tree.xview)
        scroll_x.pack(side=tk.BOTTOM, fill=tk.X)
        self.tree.pack(fill=tk.BOTH, expand=True)

        # カラムヘッダー（クリックで昇順・降順ソート対応）
        self._update_tree_headings()

        # カラム幅調整（先頭に「開く ↗」操作列を配置し、他の列も見やすくゆとりを持たせる）
        self.tree.column("open_action", width=80, minwidth=72, anchor="center", stretch=False)
        self.tree.column("file_path", width=230, minwidth=140, anchor="w", stretch=False)
        self.tree.column("sheet_name", width=110, minwidth=80, anchor="center", stretch=False)
        self.tree.column("cell_pos", width=85, minwidth=68, anchor="center", stretch=False)
        self.tree.column("error_type", width=185, minwidth=125, anchor="center", stretch=False)
        self.tree.column("detail", width=500, minwidth=240, anchor="w", stretch=True)

        # 操作イベント（「開く ↗」ワンクリック起動 / ホバーカーソル / ダブルクリック詳細 / 右クリックメニュー）
        self.tree.bind("<ButtonRelease-1>", self._on_tree_click_release)
        self.tree.bind("<Motion>", self._on_tree_motion)
        self.tree.bind("<Double-1>", self._on_tree_double_click)
        self.tree.bind("<Button-3>", self._show_tree_context_menu)

        self._update_check_summary()

    def _build_menu(self):
        """ メニューバーを構成する """
        self.menu_bar = tk.Menu(self.root)
        self.root.config(menu=self.menu_bar)

        # 設定メニューの追加
        self.settings_menu = tk.Menu(self.menu_bar, tearoff=0)
        self.menu_bar.add_cascade(label="設定", menu=self.settings_menu)
        self.settings_menu.add_command(label="チェック項目の設定", command=self._show_settings_popup)

        # ヘルプメニューの追加
        self.help_menu = tk.Menu(self.menu_bar, tearoff=0)
        self.menu_bar.add_cascade(label="ヘルプ", menu=self.help_menu)
        self.help_menu.add_command(label="ヘルプを表示 (README)", command=self._show_readme_help)

    def _show_settings_popup(self):
        """ チェック項目の有効化・無効化を設定するサブウィンドウを起動する """
        popup = tk.Toplevel(self.root)
        popup.title("チェック項目設定")
        popup.resizable(False, False)
        popup.transient(self.root)
        popup.grab_set()
        popup.configure(bg=self.bg_color)
        popup.bind("<Escape>", lambda e: popup.destroy())
        self._center_popup(popup, 590, 500)

        # 上部ブルーバナー
        header = tk.Frame(popup, bg=self.primary_color, padx=20, pady=14)
        header.pack(fill=tk.X)
        tk.Label(
            header,
            text="チェック項目の選択",
            font=("Yu Gothic UI", 13, "bold"),
            bg=self.primary_color,
            fg="#ffffff",
            anchor="w"
        ).pack(fill=tk.X)
        tk.Label(
            header,
            text="不要なチェックをオフにすると、さらに高速に検証できます。",
            font=("Yu Gothic UI", 9),
            bg=self.primary_color,
            fg="#dbeafe",
            anchor="w"
        ).pack(fill=tk.X, pady=(3, 0))

        # 本体白カード
        body_wrap = tk.Frame(popup, bg=self.bg_color, padx=16, pady=14)
        body_wrap.pack(fill=tk.BOTH, expand=True)

        card = tk.Frame(body_wrap, bg=self.card_bg, highlightthickness=1, highlightbackground=self.border_color, padx=18, pady=14)
        card.pack(fill=tk.BOTH, expand=True)

        all_vars = [
            self.cfg_check_smart_scan,
            self.cfg_check_mng_no,
            self.cfg_check_code_integrity,
            self.cfg_check_numeric_format,
            self.cfg_check_time_multiples,
            self.cfg_check_template_compare,
        ]

        # 全選択・全解除バー
        ctrl_row = tk.Frame(card, bg=self.card_bg)
        ctrl_row.pack(fill=tk.X, pady=(0, 10))
        tk.Label(ctrl_row, text="検証項目リスト", font=("Yu Gothic UI", 10, "bold"), bg=self.card_bg, fg="#1e3a8a").pack(side=tk.LEFT)
        ttk.Button(ctrl_row, text="すべて解除", width=11, command=lambda: [v.set(False) for v in all_vars]).pack(side=tk.RIGHT)
        ttk.Button(ctrl_row, text="すべて選択", width=11, command=lambda: [v.set(True) for v in all_vars]).pack(side=tk.RIGHT, padx=(0, 6))

        tk.Frame(card, bg=self.border_color, height=1).pack(fill=tk.X, pady=(0, 10))

        ttk.Checkbutton(
            card,
            text="氏名・日付等スマートスキャンチェック（氏名/日付の記入漏れ、日付形式など）",
            variable=self.cfg_check_smart_scan,
            style="Card.TCheckbutton"
        ).pack(anchor="w", pady=5)

        ttk.Checkbutton(
            card,
            text="管理No未入力チェック（作業実績があるが管理Noが無い場合）",
            variable=self.cfg_check_mng_no,
            style="Card.TCheckbutton"
        ).pack(anchor="w", pady=5)

        ttk.Checkbutton(
            card,
            text="コード未入力チェック（管理No設定時、型枠・作業コードが未入力の場合）",
            variable=self.cfg_check_code_integrity,
            style="Card.TCheckbutton"
        ).pack(anchor="w", pady=5)

        ttk.Checkbutton(
            card,
            text="数値フォーマットチェック（必須入力エリア内の数値以外を検出）",
            variable=self.cfg_check_numeric_format,
            style="Card.TCheckbutton"
        ).pack(anchor="w", pady=5)

        # 時間単位（倍数指定対応）
        time_frame = tk.Frame(card, bg=self.card_bg)
        time_frame.pack(anchor="w", pady=5, fill=tk.X)
        ttk.Checkbutton(
            time_frame,
            text="勤務時間単位チェック（端数時間の入力エラーを検出）  倍数(分):",
            variable=self.cfg_check_time_multiples,
            style="Card.TCheckbutton"
        ).pack(side=tk.LEFT)
        ttk.Entry(time_frame, textvariable=self.cfg_time_multiple_val, width=6, font=("Yu Gothic UI", 9)).pack(side=tk.LEFT, padx=6)

        ttk.Checkbutton(
            card,
            text="基準テンプレート不整合チェック（固定文字列や数式セルの書き換えを検出）",
            variable=self.cfg_check_template_compare,
            style="Card.TCheckbutton"
        ).pack(anchor="w", pady=5)

        # フッターボタン
        footer = tk.Frame(popup, bg=self.bg_color, padx=16, pady=12)
        footer.pack(side=tk.BOTTOM, fill=tk.X)

        def save_and_close():
            val = self.cfg_time_multiple_val.get().strip()
            try:
                val_int = int(val)
                if val_int <= 0:
                    raise ValueError
            except ValueError:
                messagebox.showerror("エラー", "勤務時間単位チェックの倍数は、1以上の整数で入力してください。")
                return

            self._save_config()
            self._update_check_summary()
            messagebox.showinfo("保存完了", "チェック項目の設定を「CheckDailyReportsSettings」フォルダ内に保存しました。")
            popup.destroy()

        tk.Button(
            footer,
            text="設定を保存して閉じる",
            font=("Yu Gothic UI", 10, "bold"),
            bg=self.primary_color,
            fg="#ffffff",
            activebackground=self.primary_hover,
            activeforeground="#ffffff",
            relief=tk.FLAT,
            padx=20,
            pady=6,
            cursor="hand2",
            command=save_and_close
        ).pack(side=tk.RIGHT)

        ttk.Button(footer, text="キャンセル", width=12, command=popup.destroy).pack(side=tk.RIGHT, padx=(0, 8))

    def _show_readme_help(self):
        """ README.md の内容をモダンで見やすい2ペイン構成（目次＋本文＋検索）で表示する """
        popup = tk.Toplevel(self.root)
        popup.title("ヘルプ - CheckDailyReports ご利用ガイド")
        popup.geometry("960x720")
        popup.minsize(760, 520)
        popup.transient(self.root)
        popup.grab_set()
        popup.configure(bg="#f3f4f6")
        popup.bind("<Escape>", lambda e: popup.destroy())

        font_family = "Yu Gothic UI"

        # ウィンドウを親ウィンドウ中央付近に配置
        try:
            popup.update_idletasks()
            rx = self.root.winfo_rootx()
            ry = self.root.winfo_rooty()
            rw = self.root.winfo_width()
            rh = self.root.winfo_height()
            pw, ph = 960, 720
            x = max(0, rx + (rw - pw) // 2)
            y = max(0, ry + (rh - ph) // 2)
            popup.geometry(f"{pw}x{ph}+{x}+{y}")
        except Exception:
            pass

        # ==========================================
        # 上部ブランドヘッダー（常にライトモード調和のブルーバナー）
        # ==========================================
        header_frame = tk.Frame(popup, bg="#2563eb", padx=24, pady=16)
        header_frame.pack(fill=tk.X, side=tk.TOP)

        title_row = tk.Frame(header_frame, bg="#2563eb")
        title_row.pack(fill=tk.X, anchor="w")

        tk.Label(
            title_row,
            text="ご利用ガイド・ヘルプ",
            font=(font_family, 15, "bold"),
            bg="#2563eb",
            fg="#ffffff"
        ).pack(side=tk.LEFT)

        tk.Label(
            title_row,
            text="v1.3.0",
            font=(font_family, 9, "bold"),
            bg="#1d4ed8",
            fg="#dbeafe",
            padx=8,
            pady=2
        ).pack(side=tk.LEFT, padx=(10, 0), pady=(3, 0))

        tk.Label(
            header_frame,
            text="基本操作、各チェック項目の説明、ファイルが開けない場合などの対処方法をまとめています。",
            font=(font_family, 9),
            bg="#2563eb",
            fg="#dbeafe",
            anchor="w"
        ).pack(fill=tk.X, pady=(4, 0))

        # ==========================================
        # ツールバー（キーワード検索・先頭へ戻る）
        # ==========================================
        toolbar = tk.Frame(popup, bg="#ffffff", padx=20, pady=8, highlightthickness=1, highlightbackground="#e5e7eb")
        toolbar.pack(fill=tk.X, side=tk.TOP)

        tk.Label(toolbar, text="ヘルプ内を検索:", font=(font_family, 9), bg="#ffffff", fg="#374151").pack(side=tk.LEFT, padx=(0, 6))

        search_var = tk.StringVar()
        search_entry = ttk.Entry(toolbar, textvariable=search_var, width=28, font=(font_family, 9))
        search_entry.pack(side=tk.LEFT, padx=(0, 6))

        search_count_lbl = tk.Label(toolbar, text="", font=(font_family, 9), bg="#ffffff", fg="#6b7280")

        # ==========================================
        # メイン2ペインコンテナ（左: 目次 / 右: 本文）
        # ==========================================
        content_wrapper = tk.Frame(popup, bg="#f3f4f6", padx=16, pady=12)
        content_wrapper.pack(fill=tk.BOTH, expand=True)

        # 左サイドバー（目次）
        sidebar = tk.Frame(
            content_wrapper,
            bg="#ffffff",
            width=230,
            highlightthickness=1,
            highlightbackground="#e5e7eb"
        )
        sidebar.pack(side=tk.LEFT, fill=tk.Y, padx=(0, 12))
        sidebar.pack_propagate(False)

        sidebar_header = tk.Frame(sidebar, bg="#f8fafc", padx=14, pady=10, highlightthickness=1, highlightbackground="#e5e7eb")
        sidebar_header.pack(fill=tk.X)
        tk.Label(
            sidebar_header,
            text="目次",
            font=(font_family, 10, "bold"),
            bg="#f8fafc",
            fg="#1e3a8a",
            anchor="w"
        ).pack(fill=tk.X)

        toc_container = tk.Frame(sidebar, bg="#ffffff", padx=8, pady=8)
        toc_container.pack(fill=tk.BOTH, expand=True)

        # 右ドキュメントカード
        doc_card = tk.Frame(
            content_wrapper,
            bg="#ffffff",
            highlightthickness=1,
            highlightbackground="#e5e7eb"
        )
        doc_card.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)

        scroll_y = ttk.Scrollbar(doc_card, orient=tk.VERTICAL)
        text_area = tk.Text(
            doc_card,
            wrap=tk.WORD,
            yscrollcommand=scroll_y.set,
            bg="#ffffff",
            fg="#1f2937",
            bd=0,
            highlightthickness=0,
            padx=28,
            pady=22,
            cursor="arrow"
        )
        scroll_y.config(command=text_area.yview)
        scroll_y.pack(side=tk.RIGHT, fill=tk.Y)
        text_area.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)

        # テキストタグ設定（ライトモード専用・視認性重視）
        text_area.tag_configure("doc_title", font=(font_family, 17, "bold"), foreground="#0f172a", spacing1=4, spacing3=8)
        text_area.tag_configure("h1", font=(font_family, 13, "bold"), foreground="#1e40af", background="#eff6ff", lmargin1=8, lmargin2=8, rmargin=8, spacing1=10, spacing3=8)
        text_area.tag_configure("h2", font=(font_family, 11, "bold"), foreground="#111827", spacing1=14, spacing3=5)
        text_area.tag_configure("body", font=(font_family, 10), foreground="#374151", spacing1=2, spacing3=5)
        text_area.tag_configure("bold", font=(font_family, 10, "bold"), foreground="#111827")
        text_area.tag_configure("inline_code", font=("Consolas", 9), background="#f1f5f9", foreground="#b91c1c")
        text_area.tag_configure("bullet_mark", font=(font_family, 8), foreground="#2563eb", lmargin1=10, lmargin2=28)
        text_area.tag_configure("bullet_text", font=(font_family, 10), foreground="#374151", lmargin1=10, lmargin2=28, spacing1=2, spacing3=4)
        text_area.tag_configure("step_num", font=(font_family, 10, "bold"), foreground="#2563eb", lmargin1=10, lmargin2=32)
        text_area.tag_configure("step_text", font=(font_family, 10), foreground="#374151", lmargin1=10, lmargin2=32, spacing1=2, spacing3=5)
        text_area.tag_configure("code_block", font=("Consolas", 9), background="#f1f5f9", foreground="#1e293b", lmargin1=16, lmargin2=16, rmargin=16, spacing1=3, spacing3=3)
        text_area.tag_configure("spacer", font=(font_family, 5), spacing1=0, spacing3=0)
        text_area.tag_configure("search_hit", background="#fef08a", foreground="#111827")
        text_area.tag_configure("search_current", background="#f59e0b", foreground="#ffffff")

        text_area.tag_raise("bold")
        text_area.tag_raise("inline_code")
        text_area.tag_raise("search_hit")
        text_area.tag_raise("search_current")

        # 埋め込みウィジェット上からでもスクロールできるよう伝播させる
        def _on_mousewheel(event):
            if event.delta:
                text_area.yview_scroll(int(-1 * (event.delta / 120)), "units")
            return "break"

        def _bind_wheel_recursive(widget):
            widget.bind("<MouseWheel>", _on_mousewheel)
            for child in widget.winfo_children():
                _bind_wheel_recursive(child)

        # README.md の検索と読み込み
        readme_path = resource_path("README.md")
        content = ""
        loaded_path = ""
        if os.path.exists(readme_path):
            try:
                with open(readme_path, "r", encoding="utf-8") as f:
                    content = f.read()
                loaded_path = readme_path
            except Exception as e:
                content = f"# 読み込みエラー\n\nREADME.md の読み込みに失敗しました。\n\nエラー詳細: {str(e)}"
        else:
            fallback_dirs = [
                os.path.dirname(os.path.abspath(__file__)),
                os.getcwd()
            ]
            found = False
            for d in fallback_dirs:
                p = os.path.join(d, "README.md")
                if os.path.exists(p):
                    try:
                        with open(p, "r", encoding="utf-8") as f:
                            content = f.read()
                        loaded_path = p
                        found = True
                        break
                    except Exception:
                        pass
            if not found:
                content = "# エラー\n\nREADME.md ファイルが見つかりませんでした。\nアプリケーションに README.md が正しく同封されているか確認してください。"

        def _insert_formatted_inline(raw_text, base_tag):
            parts = re.split(r'(\*\*.*?\*\*|`.*?`)', raw_text)
            for part in parts:
                if not part:
                    continue
                if part.startswith('**') and part.endswith('**') and len(part) >= 4:
                    text_area.insert(tk.END, part[2:-2], ("bold", base_tag))
                elif part.startswith('`') and part.endswith('`') and len(part) >= 2:
                    text_area.insert(tk.END, f" {part[1:-1]} ", ("inline_code", base_tag))
                else:
                    text_area.insert(tk.END, part, base_tag)

        def _strip_inline_md(text):
            text = re.sub(r'\*\*(.*?)\*\*', r'\1', text)
            text = re.sub(r'`(.*?)`', r'\1', text)
            return text.strip()

        def _insert_divider(color="#e5e7eb", height=1, pad_y=10):
            wrap = tk.Frame(text_area, bg="#ffffff", pady=pad_y)
            line = tk.Frame(wrap, bg=color, height=height, width=600)
            line.pack(fill=tk.X, expand=True)
            text_area.window_create(tk.END, window=wrap, stretch=True)
            text_area.insert(tk.END, "\n", "spacer")
            _bind_wheel_recursive(wrap)

        def _insert_callout(quote_lines):
            joined = "\n".join(quote_lines).strip()
            is_warning = any(k in joined for k in ["注意", "警告", "SmartScreen", "保護されました"])
            if is_warning:
                bg_col, border_col, title_col = "#fffbeb", "#f59e0b", "#92400e"
            else:
                bg_col, border_col, title_col = "#eff6ff", "#2563eb", "#1e3a8a"

            outer = tk.Frame(text_area, bg="#ffffff", pady=6)
            card = tk.Frame(outer, bg=bg_col, highlightthickness=1, highlightbackground="#fde68a" if is_warning else "#bfdbfe")
            card.pack(fill=tk.X, expand=True)

            accent = tk.Frame(card, bg=border_col, width=4)
            accent.pack(side=tk.LEFT, fill=tk.Y)

            body = tk.Frame(card, bg=bg_col, padx=14, pady=9)
            body.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)

            clean_lines = [_strip_inline_md(l) for l in quote_lines]
            lbl = tk.Label(
                body,
                text="\n".join(clean_lines),
                font=(font_family, 9),
                bg=bg_col,
                fg=title_col,
                justify=tk.LEFT,
                anchor="w",
                wraplength=560
            )
            lbl.pack(fill=tk.X, anchor="w")

            text_area.window_create(tk.END, window=outer, stretch=True)
            text_area.insert(tk.END, "\n", "spacer")
            _bind_wheel_recursive(outer)

        def _insert_table(table_lines):
            parsed_rows = []
            for idx, line in enumerate(table_lines):
                cells = [c.strip() for c in line.strip().strip("|").split("|")]
                # セパレータ行 (| :--- | :--- |) はスキップ
                if idx == 1 and all(re.match(r'^:?-{2,}:?$', c) for c in cells if c):
                    continue
                parsed_rows.append(cells)

            if not parsed_rows:
                return

            num_cols = max(len(r) for r in parsed_rows)
            outer = tk.Frame(text_area, bg="#ffffff", pady=8)
            tbl = tk.Frame(outer, bg="#d1d5db", bd=1)
            tbl.pack(fill=tk.X, expand=True)

            for r_idx, row in enumerate(parsed_rows):
                is_header = (r_idx == 0)
                row_bg = "#eff6ff" if is_header else ("#ffffff" if r_idx % 2 == 1 else "#f8fafc")
                row_fg = "#1e3a8a" if is_header else "#374151"
                row_font = (font_family, 9, "bold") if is_header else (font_family, 9)

                for c_idx in range(num_cols):
                    cell_text = _strip_inline_md(row[c_idx]) if c_idx < len(row) else ""
                    cell_frame = tk.Frame(tbl, bg=row_bg, padx=10, pady=7)
                    cell_frame.grid(row=r_idx, column=c_idx, sticky="nsew", padx=(0, 1 if c_idx < num_cols - 1 else 0), pady=(0, 1 if r_idx < len(parsed_rows) - 1 else 0))

                    wrap_len = 160 if (num_cols == 2 and c_idx == 0) else (390 if num_cols == 2 else 200)
                    tk.Label(
                        cell_frame,
                        text=cell_text,
                        font=row_font,
                        bg=row_bg,
                        fg=row_fg,
                        justify=tk.LEFT,
                        anchor="w",
                        wraplength=wrap_len
                    ).pack(fill=tk.X, anchor="w")

            for c_idx in range(num_cols):
                tbl.columnconfigure(c_idx, weight=1 if (num_cols == 2 and c_idx == 0) else 3)

            text_area.window_create(tk.END, window=outer, stretch=True)
            text_area.insert(tk.END, "\n", "spacer")
            _bind_wheel_recursive(outer)

        # Markdown 本文を描画しつつ目次リストを収集
        toc_entries = []  # (title, mark_name)
        lines = content.replace("\r\n", "\n").split("\n")
        i = 0
        in_code_block = False

        while i < len(lines):
            raw_line = lines[i]
            stripped = raw_line.strip()

            # コードブロック
            if stripped.startswith("```"):
                in_code_block = not in_code_block
                i += 1
                continue

            if in_code_block:
                text_area.insert(tk.END, raw_line + "\n", "code_block")
                i += 1
                continue

            # 引用・コールアウトブロック（連続する > 行をまとめる）
            if stripped.startswith("> "):
                quote_lines = []
                while i < len(lines) and lines[i].strip().startswith(">"):
                    q_line = lines[i].strip()[1:].strip()
                    quote_lines.append(q_line)
                    i += 1
                _insert_callout(quote_lines)
                continue

            # Markdown テーブル（連続する | 行をまとめる）
            if stripped.startswith("|") and stripped.endswith("|"):
                table_lines = []
                while i < len(lines) and lines[i].strip().startswith("|") and lines[i].strip().endswith("|"):
                    table_lines.append(lines[i])
                    i += 1
                _insert_table(table_lines)
                continue

            # 見出し
            if stripped.startswith("# "):
                text_area.insert(tk.END, stripped[2:].strip() + "\n", "doc_title")
                _insert_divider(color="#2563eb", height=2, pad_y=4)
            elif stripped.startswith("## "):
                heading_text = stripped[3:].strip()
                mark_name = f"sec_{len(toc_entries)}"
                text_area.mark_set(mark_name, tk.END)
                text_area.mark_gravity(mark_name, tk.LEFT)
                toc_entries.append((heading_text, mark_name))
                text_area.insert(tk.END, f"▌  {heading_text}\n", "h1")
            elif stripped.startswith("### "):
                text_area.insert(tk.END, stripped[4:].strip() + "\n", "h2")
            elif stripped == "---":
                _insert_divider(color="#e5e7eb", height=1, pad_y=12)
            elif stripped.startswith("- ") or stripped.startswith("* "):
                bullet_text = stripped[2:].strip()
                text_area.insert(tk.END, "  ●  ", "bullet_mark")
                _insert_formatted_inline(bullet_text, "bullet_text")
                text_area.insert(tk.END, "\n", "spacer")
            elif re.match(r"^\d+\.\s+", stripped):
                m = re.match(r"^(\d+)\.\s+(.*)$", stripped)
                step_no, step_body = m.group(1), m.group(2)
                text_area.insert(tk.END, f"  {step_no}.  ", "step_num")
                _insert_formatted_inline(step_body, "step_text")
                text_area.insert(tk.END, "\n", "spacer")
            elif stripped == "":
                text_area.insert(tk.END, "\n", "spacer")
            else:
                _insert_formatted_inline(stripped, "body")
                text_area.insert(tk.END, "\n", "spacer")

            i += 1

        text_area.config(state=tk.DISABLED)

        # ==========================================
        # 目次ボタンの生成とセクションジャンプ機能
        # ==========================================
        toc_buttons = []

        def _set_active_toc(active_idx):
            for idx, btn in enumerate(toc_buttons):
                if idx == active_idx:
                    btn.config(bg="#eff6ff", fg="#1d4ed8", font=(font_family, 9, "bold"))
                else:
                    btn.config(bg="#ffffff", fg="#374151", font=(font_family, 9))

        def _jump_to_section(mark_name, idx):
            text_area.see(mark_name)
            # 先頭付近に来るように微調整
            try:
                line_idx = text_area.index(mark_name)
                text_area.yview(line_idx)
            except Exception:
                pass
            _set_active_toc(idx)

        if toc_entries:
            for idx, (title_text, mark_name) in enumerate(toc_entries):
                btn = tk.Button(
                    toc_container,
                    text=title_text,
                    font=(font_family, 9),
                    bg="#ffffff",
                    fg="#374151",
                    activebackground="#eff6ff",
                    activeforeground="#1d4ed8",
                    relief=tk.FLAT,
                    anchor="w",
                    justify=tk.LEFT,
                    wraplength=192,
                    padx=10,
                    pady=7,
                    cursor="hand2",
                    command=lambda m=mark_name, n=idx: _jump_to_section(m, n)
                )
                btn.pack(fill=tk.X, pady=2)
                toc_buttons.append(btn)
            _set_active_toc(0)
        else:
            tk.Label(
                toc_container,
                text="見出しはありません",
                font=(font_family, 9),
                bg="#ffffff",
                fg="#9ca3af"
            ).pack(anchor="w", padx=8, pady=8)

        # ==========================================
        # ヘルプ内検索機能（ハイライト & 次へジャンプ）
        # ==========================================
        search_state = {"matches": [], "index": -1}

        def _clear_search():
            text_area.tag_remove("search_hit", "1.0", tk.END)
            text_area.tag_remove("search_current", "1.0", tk.END)
            search_state["matches"] = []
            search_state["index"] = -1
            search_count_lbl.config(text="")

        def _run_search(advance=False):
            keyword = search_var.get().strip()
            if not keyword:
                _clear_search()
                return

            if advance and search_state["matches"]:
                old_start, old_end = search_state["matches"][search_state["index"]]
                text_area.tag_remove("search_current", old_start, old_end)
                search_state["index"] = (search_state["index"] + 1) % len(search_state["matches"])
            else:
                text_area.tag_remove("search_hit", "1.0", tk.END)
                text_area.tag_remove("search_current", "1.0", tk.END)
                matches = []
                start_pos = "1.0"
                while True:
                    pos = text_area.search(keyword, start_pos, stopindex=tk.END, nocase=True)
                    if not pos:
                        break
                    end_pos = f"{pos}+{len(keyword)}c"
                    text_area.tag_add("search_hit", pos, end_pos)
                    matches.append((pos, end_pos))
                    start_pos = end_pos
                search_state["matches"] = matches
                search_state["index"] = 0 if matches else -1

            if search_state["matches"]:
                cur_start, cur_end = search_state["matches"][search_state["index"]]
                text_area.tag_add("search_current", cur_start, cur_end)
                text_area.see(cur_start)
                search_count_lbl.config(
                    text=f"{search_state['index'] + 1} / {len(search_state['matches'])} 件",
                    fg="#1d4ed8"
                )
            else:
                search_count_lbl.config(text="一致なし", fg="#dc2626")

        ttk.Button(toolbar, text="次を検索", width=10, command=lambda: _run_search(advance=True)).pack(side=tk.LEFT, padx=(0, 6))
        ttk.Button(toolbar, text="クリア", width=7, command=lambda: (search_var.set(""), _clear_search())).pack(side=tk.LEFT, padx=(0, 10))
        search_count_lbl.pack(side=tk.LEFT)
        search_entry.bind("<Return>", lambda e: _run_search(advance=True))
        search_entry.bind("<KeyRelease>", lambda e: _run_search(advance=False) if e.keysym not in ("Return", "Shift_L", "Shift_R", "Control_L", "Control_R") else None)

        ttk.Button(
            toolbar,
            text="▲ 先頭へ戻る",
            command=lambda: (text_area.yview_moveto(0), _set_active_toc(0) if toc_buttons else None)
        ).pack(side=tk.RIGHT)

        # ==========================================
        # フッター
        # ==========================================
        footer = tk.Frame(popup, bg="#f3f4f6", padx=16, pady=10)
        footer.pack(side=tk.BOTTOM, fill=tk.X)

        info_text = f"参照ファイル: {os.path.basename(loaded_path)}" if loaded_path else "CheckDailyReports ヘルプ"
        tk.Label(footer, text=info_text, font=(font_family, 8), bg="#f3f4f6", fg="#6b7280").pack(side=tk.LEFT, pady=(6, 0))

        close_btn = tk.Button(
            footer,
            text="閉じる",
            font=(font_family, 10, "bold"),
            bg="#2563eb",
            fg="#ffffff",
            activebackground="#1d4ed8",
            activeforeground="#ffffff",
            relief=tk.FLAT,
            padx=24,
            pady=6,
            cursor="hand2",
            command=popup.destroy
        )
        close_btn.pack(side=tk.RIGHT)

    def _col_to_index(self, col_str):
        try:
            return column_index_from_string(col_str.upper().strip()) - 1
        except Exception:
            return -1

    def _load_config(self):
        """ 設定ファイル(config.json)から保存されたパス設定、及びチェック項目の有効設定を読み込む """
        try:
            config_dir = get_app_data_dir()
            config_path = os.path.join(config_dir, "config.json")
            if os.path.exists(config_path):
                with open(config_path, "r", encoding="utf-8") as f:
                    data = json.load(f)
                    
                    # 複数フォルダリストの復元
                    target_dir_data = data.get("target_dir", "")
                    self.folder_listbox.delete(0, tk.END)
                    
                    if isinstance(target_dir_data, list):
                        target_dirs = target_dir_data
                    elif isinstance(target_dir_data, str):
                        target_dirs = [p.strip() for p in target_dir_data.split(";") if p.strip()]
                    else:
                        target_dirs = []
                        
                    for d in target_dirs:
                        # ネットワークドライブ等が一時的に未接続でも設定が消えないようパスを保持する
                        if d:
                            self.folder_listbox.insert(tk.END, d)
                            
                    self.template_file.set(data.get("template_file", ""))
                    auto_today = bool(data.get("auto_today_ym", True))
                    self.auto_today_ym_var.set(auto_today)
                    if auto_today:
                        self._set_filename_filter_today_ym()
                    else:
                        self.filename_filter_var.set(data.get("filename_filter", ""))

                    # チェック有効/無効設定の復元（互換性のためにデフォルトTrue）
                    self.cfg_check_smart_scan.set(data.get("check_smart_scan", True))
                    self.cfg_check_mng_no.set(data.get("check_mng_no", True))
                    self.cfg_check_code_integrity.set(data.get("check_code_integrity", True))
                    self.cfg_check_numeric_format.set(data.get("check_numeric_format", True))
                    self.cfg_check_time_multiples.set(data.get("check_time_multiples", True))
                    self.cfg_check_template_compare.set(data.get("check_template_compare", True))
                    
                    # 勤務時間単位の倍数をロード（無い場合はデフォルト "60"）
                    self.cfg_time_multiple_val.set(data.get("time_multiple_val", "60"))
                    # 結果一覧の文字サイズ設定を復元
                    self.result_large_font.set(bool(data.get("result_large_font", False)))
                    self._apply_result_font_size()
            elif self.auto_today_ym_var.get():
                # 初回起動時(設定ファイル未作成時)もデフォルトONに従って現在の年月を設定
                self._set_filename_filter_today_ym()
            self._update_check_summary()
        except Exception as e:
            print(f"Failed to load config: {e}")

    def _save_config(self):
        """ 設定ファイル(config.json)へ現在のパス設定、及びチェック項目の有効設定を保存する """
        try:
            config_dir = get_app_data_dir()
            config_path = os.path.join(config_dir, "config.json")
            
            # リストボックス内の全てのフォルダパスを取得
            target_dirs = list(self.folder_listbox.get(0, tk.END))
            
            data = {
                "target_dir": target_dirs,
                "template_file": self.template_file.get(),
                "filename_filter": self.filename_filter_var.get().strip(),
                "auto_today_ym": self.auto_today_ym_var.get(),
                "check_smart_scan": self.cfg_check_smart_scan.get(),
                "check_mng_no": self.cfg_check_mng_no.get(),
                "check_code_integrity": self.cfg_check_code_integrity.get(),
                "check_numeric_format": self.cfg_check_numeric_format.get(),
                "check_time_multiples": self.cfg_check_time_multiples.get(),
                "check_template_compare": self.cfg_check_template_compare.get(),
                "time_multiple_val": self.cfg_time_multiple_val.get(),
                "result_large_font": self.result_large_font.get()
            }
            with open(config_path, "w", encoding="utf-8") as f:
                json.dump(data, f, ensure_ascii=False, indent=4)
        except Exception as e:
            print(f"Failed to save config: {e}")

    def _save_config_with_message(self):
        """ 設定ファイルへ現在のパス設定を保存し、確認メッセージを表示する """
        self._save_config()
        messagebox.showinfo("保存完了", "参照先の設定を「CheckDailyReportsSettings」フォルダ内に保存しました。")

    def _on_closing(self):
        """ アプリ終了時の処理 """
        self.root.destroy()

    def _add_folder(self):
        """ 対象フォルダをリストボックスに追加する """
        selected = filedialog.askdirectory()
        if selected:
            path = os.path.abspath(selected)
            existing = self.folder_listbox.get(0, tk.END)
            if path not in existing:
                self.folder_listbox.insert(tk.END, path)

    def _remove_folder(self):
        """ リストボックスで選択されているフォルダを削除する """
        selected_indices = self.folder_listbox.curselection()
        if not selected_indices:
            messagebox.showwarning("警告", "削除するフォルダをリストから選択してください。")
            return
        for index in reversed(selected_indices):
            self.folder_listbox.delete(index)

    def _browse_template(self):
        selected = filedialog.askopenfilename(
            filetypes=[("Excel Files", "*.xlsx;*.xlsm"), ("All Files", "*.*")]
        )
        if selected:
            self.template_file.set(os.path.abspath(selected))

    def _stop_check(self):
        if self.is_processing:
            self.cancel_requested = True
            self.status_label.config(text="中止処理中...")
            self.stop_btn.config(state=tk.DISABLED)

    def _start_check_thread(self):
        targets = list(self.folder_listbox.get(0, tk.END))
        if not targets:
            messagebox.showwarning("警告", "対象フォルダが登録されていません。")
            return
            
        # 複数フォルダそれぞれの存在チェック
        invalid_targets = [t for t in targets if not os.path.exists(t)]
        if invalid_targets:
            messagebox.showerror("エラー", "以下のフォルダが存在しません:\n" + "\n".join(invalid_targets))
            return
            
        try:
            start_row_val = int(self.start_row_var.get().strip())
            if start_row_val < 1:
                raise ValueError
        except ValueError:
            messagebox.showerror("エラー", "チェック開始行は1以上の半角数字で入力してください。")
            return

        end_row_str = self.end_row_var.get().strip()
        end_row_val = None
        if end_row_str:
            try:
                end_row_val = int(end_row_str)
                if end_row_val < start_row_val:
                    messagebox.showerror("エラー", "チェック最終行は開始行以上の数字を入力してください。")
                    return
            except ValueError:
                messagebox.showerror("エラー", "チェック最終行は半角数字で入力してください。")
                return
                
        cols_info = {
            'mng': self._col_to_index(self.mng_col_var.get()),
            'kat': self._col_to_index(self.kat_col_var.get()),
            'sag': self._col_to_index(self.sag_col_var.get()),
            'tot': self._col_to_index(self.tot_col_var.get())
        }

        # テンプレートファイルの存在確認のみ先に行う (実際の読み込みはバックグラウンドスレッドで実施)
        temp_file_path = self.template_file.get().strip()
        if temp_file_path and self.cfg_check_template_compare.get():
            if not os.path.exists(temp_file_path):
                messagebox.showerror("エラー", "指定された基準テンプレートファイルが存在しません。")
                return
        else:
            self.template_cache = {} # クリア
            self.template_cache_key = None

        # スレッドセーフのため、メインスレッドでチェック設定のスナップショットを作成する
        check_cfg = self._snapshot_check_config()
        filename_filter_raw = self.filename_filter_var.get().strip()

        self.is_processing = True
        self.cancel_requested = False
        self._check_start_time = time.monotonic()
        self.start_btn.config(state=tk.DISABLED, bg="#9ca3af")
        self.stop_btn.config(state=tk.NORMAL, bg=self.accent_color)
        self.settings_btn.config(state=tk.DISABLED)
        self.progress_bar["value"] = 0
        self.status_label.config(text="チェックを準備中...")
        if hasattr(self, "elapsed_label"):
            self.elapsed_label.config(text="経過: 00:00")
        
        # リストとフィルター・ソート状態の初期化
        for item in self.tree.get_children():
            self.tree.delete(item)
        self.all_error_data = []
        self.detected_error_types = set(["すべて"])
        self.filter_type_combobox.config(values=["すべて"])
        self.filter_type_var.set("すべて")
        self.filter_keyword_var.set("")
        self.sort_col = None
        self.sort_reverse = False
        self._update_tree_headings()
        self._update_result_count()

        # スレッド起動 (展開されたリスト・設定スナップショット等を渡す)
        thread = threading.Thread(
            target=self._run_checker,
            args=(targets, start_row_val, end_row_val, cols_info, temp_file_path, filename_filter_raw, check_cfg),
            daemon=True
        )
        thread.start()

    def _snapshot_check_config(self):
        """メインスレッド上の設定変数からスレッドセーフな設定辞書を作成する"""
        try:
            multiple = int(self.cfg_time_multiple_val.get().strip())
            if multiple <= 0:
                multiple = 60
        except (ValueError, AttributeError):
            multiple = 60

        return {
            "smart_scan": bool(self.cfg_check_smart_scan.get()),
            "mng_no": bool(self.cfg_check_mng_no.get()),
            "code_integrity": bool(self.cfg_check_code_integrity.get()),
            "numeric_format": bool(self.cfg_check_numeric_format.get()),
            "time_multiples": bool(self.cfg_check_time_multiples.get()),
            "template_compare": bool(self.cfg_check_template_compare.get()),
            "time_multiple_val": multiple,
        }

    def _set_filename_filter_today_ym(self):
        """ファイル名フィルターに現在の年月(YYYY-MM形式)を設定する"""
        self.filename_filter_var.set(datetime.now().strftime("%Y-%m"))

    def _set_filename_filter_prev_ym(self):
        """ファイル名フィルターを1か月前の年月(YYYY-MM形式)にする(連打でさらに遡る)"""
        current_text = self.filename_filter_var.get().strip()
        match = re.match(r"^(\d{4})-(\d{2})$", current_text)
        if match:
            base_year = int(match.group(1))
            base_month = int(match.group(2))
            if not (1 <= base_month <= 12):
                now = datetime.now()
                base_year, base_month = now.year, now.month
        else:
            now = datetime.now()
            base_year, base_month = now.year, now.month

        if base_month == 1:
            prev_year, prev_month = base_year - 1, 12
        else:
            prev_year, prev_month = base_year, base_month - 1
        self.filename_filter_var.set(f"{prev_year:04d}-{prev_month:02d}")

    def _parse_filename_keywords(self, raw_filter):
        """カンマ区切り(半角/全角)のファイル名フィルター文字列をキーワードリストへ変換する"""
        if not raw_filter:
            return []
        normalized = raw_filter.replace("、", ",").replace("，", ",")
        return [kw.strip().lower() for kw in normalized.split(",") if kw.strip()]

    def _matches_filename_filter(self, filename, keywords):
        """ファイル名(拡張子を除く)に指定キーワードのいずれかが含まれるか判定する(未指定なら常にTrue)"""
        if not keywords:
            return True
        stem_lower = os.path.splitext(filename)[0].lower()
        return any(kw in stem_lower for kw in keywords)

    def _has_excel_lock_file(self, filepath):
        """同じフォルダにExcelのロックファイル(~$ファイル名)が存在するか確認する"""
        try:
            dirpath = os.path.dirname(filepath)
            basename = os.path.basename(filepath)
            lock_path = os.path.join(dirpath, f"~${basename}")
            return os.path.exists(lock_path)
        except Exception:
            return False

    def _read_file_bytes_with_timeout(self, filepath, timeout_sec=None, retry_count=None):
        """
        ファイルを安全にメモリ(bytes)へ一括読み込みする。
        他のユーザーがExcelで開いている・同期中・ネットワーク遅延等でブロックした場合に
        タイムアウトおよび中止要求を検知してハングを防ぐ。
        """
        if timeout_sec is None:
            timeout_sec = self.FILE_READ_TIMEOUT_SEC
        if retry_count is None:
            retry_count = self.FILE_READ_RETRY_COUNT

        last_exc = None
        for attempt in range(retry_count + 1):
            if self.cancel_requested:
                raise FileReadCancelledError("処理が中止されました。")

            result = {"data": None, "error": None}
            done_event = threading.Event()

            def _reader():
                try:
                    with open(filepath, "rb") as f:
                        result["data"] = f.read()
                except Exception as e:
                    result["error"] = e
                finally:
                    done_event.set()

            reader_thread = threading.Thread(target=_reader, daemon=True)
            reader_thread.start()

            deadline = time.monotonic() + timeout_sec
            while not done_event.is_set():
                if self.cancel_requested:
                    raise FileReadCancelledError("処理が中止されました。")
                remaining = deadline - time.monotonic()
                if remaining <= 0:
                    raise FileReadTimeoutError(
                        f"ファイルの読み込みが {int(timeout_sec)} 秒以内に完了しませんでした。"
                    )
                done_event.wait(timeout=min(0.1, remaining))

            if result["error"] is None:
                return result["data"]

            last_exc = result["error"]
            # 保存瞬間などの一時的なロック競合(PermissionError / OSError)のみ短時間待ってリトライ
            if isinstance(last_exc, (PermissionError, OSError)) and attempt < retry_count:
                wait_deadline = time.monotonic() + self.FILE_READ_RETRY_WAIT_SEC
                while time.monotonic() < wait_deadline:
                    if self.cancel_requested:
                        raise FileReadCancelledError("処理が中止されました。")
                    time.sleep(0.05)
                continue
            raise last_exc

        if last_exc is not None:
            raise last_exc
        raise OSError("ファイルの読み込みに失敗しました。")

    def _load_template_data(self, temp_file_path, start_row_val=8, end_row_val=158, cols_info=None):
        """
        基準テンプレートExcelファイルの比較対象セル（入力セル以外・数式は数式文字列のまま）を
        メモリにキャッシュする。同じファイル（パス・更新日時・サイズ・範囲一致）なら再読込を省略する。
        """
        ext = os.path.splitext(temp_file_path)[1].lower()
        if ext not in (".xlsx", ".xlsm"):
            self.template_cache = {}
            self.template_cache_key = None
            return False, "基準テンプレートファイルは .xlsx または .xlsm 形式を指定してください。"

        if cols_info is None:
            cols_info = {"mng": 1, "kat": 8, "sag": 10, "tot": 43}

        cache_key = None
        try:
            st = os.stat(temp_file_path)
            cache_key = (
                os.path.abspath(temp_file_path),
                st.st_mtime_ns,
                st.st_size,
                start_row_val,
                end_row_val,
                tuple(sorted(cols_info.items())),
            )
            if self.template_cache_key == cache_key and self.template_cache:
                return True, ""
        except Exception:
            pass

        new_cache = {}
        wb = None
        try:
            file_bytes = self._read_file_bytes_with_timeout(temp_file_path)
            # xlsx / xlsm は data_only=False にして数式文字列（=LOOKUP(...)など）を直接テンプレートとしてロードする
            wb = openpyxl.load_workbook(io.BytesIO(file_bytes), read_only=True, data_only=False)
            for sheet_name in wb.sheetnames:
                if self.cancel_requested:
                    raise FileReadCancelledError("処理が中止されました。")
                if not self._should_check_sheet(sheet_name):
                    continue
                sheet = wb[sheet_name]
                checks = []
                max_row = 0
                max_col = 0
                for r_idx, row in enumerate(sheet.iter_rows(values_only=True)):
                    if self.cancel_requested:
                        raise FileReadCancelledError("処理が中止されました。")
                    for c_idx, cell in enumerate(row):
                        if self._is_input_cell(r_idx, c_idx, start_row_val, end_row_val, cols_info):
                            continue
                        val_clean = self._get_clean_value(cell)
                        cell_pos = f"{openpyxl.utils.get_column_letter(c_idx + 1)}{r_idx + 1}"
                        checks.append((r_idx, c_idx, cell_pos, val_clean))
                        if r_idx + 1 > max_row:
                            max_row = r_idx + 1
                        if c_idx + 1 > max_col:
                            max_col = c_idx + 1
                new_cache[sheet_name] = {
                    "max_row": max_row,
                    "max_col": max_col,
                    "checks": checks,
                }
            self.template_cache = new_cache
            self.template_cache_key = cache_key
            return True, ""
        except FileReadCancelledError:
            return False, "__CANCELLED__"
        except FileReadTimeoutError:
            self.template_cache = {}
            self.template_cache_key = None
            return False, "基準テンプレートファイルの読み込みがタイムアウトしました。他のユーザーがファイルを開いているか、同期処理中の可能性があります。"
        except PermissionError as e:
            self.template_cache = {}
            self.template_cache_key = None
            return False, f"基準テンプレートファイルにアクセスできませんでした。他のユーザーが開いている可能性があります。\n(詳細: {str(e)})"
        except Exception as e:
            print(f"Template load error: {e}")
            self.template_cache = {}
            self.template_cache_key = None
            return False, f"基準テンプレートファイルの読み込みに失敗しました。xlsx/xlsm形式であることを確認してください。\n(詳細: {str(e)})"
        finally:
            if wb is not None:
                try:
                    wb.close()
                except Exception:
                    pass

    def _format_elapsed(self, start_monotonic):
        elapsed = max(0, int(time.monotonic() - start_monotonic))
        mins, secs = divmod(elapsed, 60)
        return f"{mins:02d}:{secs:02d}"

    def _run_checker(self, targets, start_row_val, end_row_val, cols_info, temp_file_path="", filename_filter_raw="", check_cfg=None):
        start_time = time.monotonic()
        if check_cfg is None:
            check_cfg = self._snapshot_check_config()

        # 基準テンプレートの読み込み (バックグラウンドスレッドで安全に実施・キャッシュがあれば再利用)
        if temp_file_path and check_cfg.get("template_compare", True):
            self.root.after(0, self._update_progress, 0, "基準テンプレートファイルを解析中...", self._format_elapsed(start_time))
            ok, err_msg = self._load_template_data(temp_file_path, start_row_val, end_row_val, cols_info)
            if not ok:
                if err_msg == "__CANCELLED__" or self.cancel_requested:
                    self.root.after(0, self._finish_checker, 0, "チェックを中止しました。", self._format_elapsed(start_time))
                else:
                    self.root.after(0, self._finish_checker_with_error, err_msg)
                return

        self.root.after(0, self._update_progress, 0, "対象フォルダ内のExcelファイルを検索中...", self._format_elapsed(start_time))
        valid_extensions = (".xlsx", ".xlsm")
        filter_keywords = self._parse_filename_keywords(filename_filter_raw)
        files_to_check = []
        
        # 登録されたすべてのフォルダを探索
        for t in targets:
            if self.cancel_requested:
                break
            if os.path.exists(t):
                for root_path, _, files in os.walk(t):
                    if self.cancel_requested:
                        break
                    for file in files:
                        if file.lower().endswith(valid_extensions) and not file.startswith("~$"):
                            if self._matches_filename_filter(file, filter_keywords):
                                files_to_check.append(os.path.join(root_path, file))

        if self.cancel_requested:
            self.root.after(0, self._finish_checker, 0, "チェックを中止しました。", self._format_elapsed(start_time))
            return

        # ファイル重複を排除
        files_to_check = list(dict.fromkeys(files_to_check))

        total_files = len(files_to_check)
        if total_files == 0:
            if filter_keywords:
                empty_msg = f"ファイル名フィルター「{filename_filter_raw}」に一致するExcelファイル(xlsx/xlsm)が見つかりませんでした。"
            else:
                empty_msg = "対象のExcelファイル(xlsx/xlsm)が見つかりませんでした。"
            self.root.after(0, self._finish_checker, 0, empty_msg, self._format_elapsed(start_time))
            return

        # 相対表示名のマップを事前作成（前方一致の誤判定を防ぐため commonpath で厳密判定）
        rel_name_map = {}
        norm_targets = [(t, os.path.normcase(os.path.abspath(t))) for t in targets]
        for fp in files_to_check:
            rel_name = os.path.basename(fp)
            fp_norm = os.path.normcase(os.path.abspath(fp))
            for raw_t, norm_t in norm_targets:
                try:
                    if os.path.commonpath([fp_norm, norm_t]) == norm_t:
                        rel_name = os.path.relpath(fp, raw_t)
                        break
                except ValueError:
                    continue
            rel_name_map[fp] = rel_name

        errors_found = 0
        skipped_files = 0
        completed_count = 0
        workers = min(self.MAX_WORKER_THREADS, total_files)

        self.root.after(
            0,
            self._update_progress,
            0,
            f"検証開始 (全 {total_files} ファイル / {workers}並列)...",
            self._format_elapsed(start_time)
        )

        executor = ThreadPoolExecutor(max_workers=workers)
        try:
            future_to_path = {
                executor.submit(self._check_excel_file, fp, start_row_val, end_row_val, cols_info, check_cfg): fp
                for fp in files_to_check
            }
            pending = set(future_to_path.keys())

            while pending:
                if self.cancel_requested:
                    for f in pending:
                        f.cancel()
                    break

                done, pending = wait(pending, timeout=0.2, return_when=FIRST_COMPLETED)
                if not done:
                    # 待機中も経過時間表示のみ更新
                    self.root.after(0, self._update_elapsed_only, self._format_elapsed(start_time))
                    continue

                for fut in done:
                    fp = future_to_path[fut]
                    completed_count += 1
                    try:
                        errors = fut.result()
                    except Exception as e:
                        errors = [{
                            "sheet": "ファイル全体",
                            "cell": "N/A",
                            "type": "読込失敗",
                            "detail": f"ファイルの検証中に予期しないエラーが発生しました。 (エラー: {str(e)})"
                        }]

                    if self.cancel_requested:
                        break

                    progress_percent = int((completed_count / total_files) * 100)
                    self.root.after(
                        0,
                        self._update_progress,
                        progress_percent,
                        f"検証完了 ({completed_count}/{total_files}): {rel_name_map.get(fp, os.path.basename(fp))}",
                        self._format_elapsed(start_time)
                    )

                    if errors:
                        if any(err.get("type") == "読込スキップ" for err in errors):
                            skipped_files += 1
                        errors_found += len(errors)
                        self.root.after(0, self._add_errors_to_list, fp, errors)
        finally:
            executor.shutdown(wait=False, cancel_futures=True)

        elapsed_str = self._format_elapsed(start_time)
        if self.cancel_requested:
            msg = f"チェックを中止しました。（経過時間: {elapsed_str}）"
        elif skipped_files > 0:
            msg = (
                f"チェック完了。全 {total_files} ファイル中 {errors_found} 件のエラーを検出しました"
                f"（うち {skipped_files} ファイルは他ユーザー使用中またはタイムアウトのためスキップ / 所要時間: {elapsed_str}）。"
            )
        else:
            msg = f"チェック完了。全 {total_files} ファイル中 {errors_found} 件のエラーを検出しました（所要時間: {elapsed_str}）。"
        self.root.after(0, self._finish_checker, errors_found, msg, elapsed_str)

    def _update_progress(self, percent, text, elapsed_str=None):
        self.progress_bar["value"] = percent
        self.status_label.config(text=text)
        if elapsed_str is not None and hasattr(self, "elapsed_label"):
            self.elapsed_label.config(text=f"経過: {elapsed_str}")

    def _update_elapsed_only(self, elapsed_str):
        if hasattr(self, "elapsed_label"):
            self.elapsed_label.config(text=f"経過: {elapsed_str}")

    def _add_errors_to_list(self, filepath, errors):
        for err in errors:
            basename = os.path.basename(filepath)
            sheet = err.get("sheet", "不明")
            cell = err.get("cell", "N/A")
            err_type = err.get("type", "警告")
            detail = err.get("detail", "")

            error_item = {
                "filepath": filepath,
                "basename": basename,
                "sheet": sheet,
                "cell": cell,
                "type": err_type,
                "detail": detail
            }
            # メモリ内に保存
            self.all_error_data.append(error_item)

            # エラー区分のコンボボックス選択肢を動的に追加
            if err_type not in self.detected_error_types:
                self.detected_error_types.add(err_type)
                current_values = sorted(list(self.detected_error_types - {"すべて"}))
                self.filter_type_combobox.config(values=["すべて"] + current_values)

            # フィルター条件と一致する場合のみTreeviewへ挿入
            if self._match_filter(error_item):
                self._insert_to_tree(error_item)

        if self.sort_col:
            self._apply_sort_to_tree()
        self._update_result_count()

    def _match_filter(self, item):
        """現在のフィルター条件（エラー区分および検索キーワード）と合致しているか判定"""
        selected_type = self.filter_type_var.get()
        keyword = self.filter_keyword_var.get().strip().lower()

        # エラー区分による絞り込み
        if selected_type != "すべて" and item["type"] != selected_type:
            return False

        # キーワード検索による絞り込み (全列部分一致)
        if keyword:
            match_found = (
                keyword in item["basename"].lower() or
                keyword in item["sheet"].lower() or
                keyword in item["cell"].lower() or
                keyword in item["type"].lower() or
                keyword in item["detail"].lower()
            )
            if not match_found:
                return False

        return True

    def _insert_to_tree(self, item):
        """Treeviewへ行データを挿入し、操作列「開く ↗」および色分けタグを割り当てる"""
        current_count = len(self.tree.get_children())
        if item["type"] == "読込スキップ":
            row_tag = "skip"
        elif item["type"] == "読込失敗":
            row_tag = "fail"
        else:
            row_tag = "even" if current_count % 2 == 0 else "odd"
        self.tree.insert("", tk.END, values=(
            "開く ↗",
            item["basename"],
            item["sheet"],
            item["cell"],
            item["type"],
            item["detail"]
        ), tags=(item["filepath"], row_tag))

    def _extract_data_values(self, raw_values):
        """Treeview行のvaluesから操作列を除いた5要素(ファイル名, シート名, セル位置, エラー区分, 詳細)を取り出す"""
        if not raw_values:
            return ()
        if len(raw_values) >= 6:
            return tuple(raw_values[1:6])
        return tuple(raw_values)

    def _update_result_count(self):
        """表示中件数と全エラー件数のバッジを更新する"""
        if hasattr(self, "result_count_label"):
            shown = len(self.tree.get_children())
            total = len(self.all_error_data)
            self.result_count_label.config(text=f"表示: {shown} / 全 {total} 件")

    def _cell_sort_key(self, cell_str):
        """セル位置(例: B8, AA12)を列番号・行番号の自然順でソートするためのキー"""
        m = re.match(r"^([A-Za-z]+)(\d+)$", str(cell_str).strip())
        if m:
            try:
                return (0, column_index_from_string(m.group(1).upper()), int(m.group(2)), "")
            except Exception:
                pass
        return (1, 0, 0, str(cell_str).lower())

    def _sort_tree_by(self, col_id):
        """カラムヘッダークリックで結果一覧を昇順・降順ソートする"""
        if self.sort_col == col_id:
            self.sort_reverse = not self.sort_reverse
        else:
            self.sort_col = col_id
            self.sort_reverse = False
        self._update_tree_headings()
        self._apply_sort_to_tree()

    def _update_tree_headings(self):
        self.tree.heading("open_action", text="操作")
        base_titles = {
            "file_path": "ファイル名",
            "sheet_name": "シート名",
            "cell_pos": "セル位置",
            "error_type": "エラー区分",
            "detail": "エラー詳細内容",
        }
        for col_id, title in base_titles.items():
            arrow = ""
            if self.sort_col == col_id:
                arrow = " ▼" if self.sort_reverse else " ▲"
            self.tree.heading(col_id, text=title + arrow, command=lambda c=col_id: self._sort_tree_by(c))

    def _apply_sort_to_tree(self):
        if not self.sort_col:
            return
        col_index_map = {
            "file_path": 0,
            "sheet_name": 1,
            "cell_pos": 2,
            "error_type": 3,
            "detail": 4,
        }
        idx = col_index_map.get(self.sort_col, 0)
        children = list(self.tree.get_children())

        def _key(iid):
            vals = self._extract_data_values(self.tree.item(iid, "values"))
            v = vals[idx] if idx < len(vals) else ""
            if self.sort_col == "cell_pos":
                return self._cell_sort_key(v)
            return str(v).lower()

        children.sort(key=_key, reverse=self.sort_reverse)
        for pos, iid in enumerate(children):
            self.tree.move(iid, "", pos)
            tags = list(self.tree.item(iid, "tags"))
            filepath_tag = tags[0] if tags else ""
            vals = self._extract_data_values(self.tree.item(iid, "values"))
            err_type = vals[3] if len(vals) > 3 else ""
            if err_type == "読込スキップ":
                row_tag = "skip"
            elif err_type == "読込失敗":
                row_tag = "fail"
            else:
                row_tag = "even" if pos % 2 == 0 else "odd"
            self.tree.item(iid, tags=(filepath_tag, row_tag))

    def _on_keyword_keyrelease(self, event=None):
        """キーワード検索入力時のデバウンス処理（大量件数時の入力もたつきを防止）"""
        if self._filter_debounce_id is not None:
            try:
                self.root.after_cancel(self._filter_debounce_id)
            except Exception:
                pass
        self._filter_debounce_id = self.root.after(150, self._on_filter_changed)

    def _on_filter_changed(self, event=None):
        """フィルターが変更された際にTreeviewをクリアして再描画する"""
        self._filter_debounce_id = None
        for item in self.tree.get_children():
            self.tree.delete(item)

        for item in self.all_error_data:
            if self._match_filter(item):
                self._insert_to_tree(item)

        if self.sort_col:
            self._apply_sort_to_tree()
        self._update_result_count()

    def _clear_filter(self):
        """すべてのフィルターをリセットして全件表示に戻す"""
        self.filter_type_var.set("すべて")
        self.filter_keyword_var.set("")
        self._on_filter_changed()

    def _finish_checker(self, errors_found, message, elapsed_str=None):
        self.is_processing = False
        self.progress_bar["value"] = 100 if not self.cancel_requested else 0
        self.status_label.config(text=message)
        if elapsed_str is not None and hasattr(self, "elapsed_label"):
            self.elapsed_label.config(text=f"所要: {elapsed_str}")
        self.start_btn.config(state=tk.NORMAL, bg=self.primary_color)
        self.stop_btn.config(state=tk.DISABLED, bg="#9ca3af")
        self.settings_btn.config(state=tk.NORMAL)
        self._update_result_count()
        
        if self.cancel_requested:
            messagebox.showinfo("中止", "処理を中断しました。")
        elif errors_found > 0:
            messagebox.showwarning("チェック完了", f"入力ミスまたは読込エラーが {errors_found} 件検出されました。リストを確認してください。")
        else:
            messagebox.showinfo("チェック完了", "入力ミスは検出されませんでした。")

    def _get_selected_tree_record(self):
        """現在選択されているTreeview行の (filepath, data_values[5要素]) を返す"""
        selected = self.tree.selection()
        if not selected:
            return None, None
        iid = selected[0]
        values = self._extract_data_values(self.tree.item(iid, "values"))
        tags = self.tree.item(iid, "tags")
        filepath = tags[0] if tags else ""
        return filepath, values

    def _on_tree_motion(self, event):
        """「開く ↗」列の上にあるときだけカーソルを指マークに変更する"""
        region = self.tree.identify_region(event.x, event.y)
        col = self.tree.identify_column(event.x)
        row_id = self.tree.identify_row(event.y)
        if region == "cell" and col == "#1" and row_id:
            self.tree.config(cursor="hand2")
        else:
            self.tree.config(cursor="")

    def _on_tree_click_release(self, event):
        """「開く ↗」列のクリックで対象Excelファイルを開き、該当シート・セルを選択状態にする"""
        region = self.tree.identify_region(event.x, event.y)
        col = self.tree.identify_column(event.x)
        row_id = self.tree.identify_row(event.y)
        if region != "cell" or col != "#1" or not row_id:
            return
        self.tree.selection_set(row_id)
        values = self._extract_data_values(self.tree.item(row_id, "values"))
        tags = self.tree.item(row_id, "tags")
        filepath = tags[0] if tags else ""
        if values and len(values) >= 3:
            self._open_excel_file(filepath, values[1], values[2])

    def _on_tree_double_click(self, event):
        """「開く ↗」列以外のダブルクリックでエラー詳細ポップアップを表示する"""
        col = self.tree.identify_column(event.x)
        if col == "#1":
            return
        self._show_detail_popup(event)

    def _is_valid_cell_ref(self, cell_pos):
        """ExcelのA1形式セル番地（例: B8, AR12）かどうか判定する"""
        if not cell_pos:
            return False
        return bool(re.match(r"^[A-Za-z]{1,3}\d{1,7}$", str(cell_pos).strip()))

    def _open_excel_file(self, filepath, sheet_name=None, cell_pos=None):
        """
        対象Excelファイルを開き、指定されたシート・セルが選択・表示された状態にする。
        UIを固まらせないよう別スレッドでExcel COM操作を実行し、失敗時はos.startfileへフォールバックする。
        """
        if not filepath or not os.path.exists(filepath):
            messagebox.showerror("エラー", f"対象ファイルが見つかりませんでした:\n{filepath}")
            return

        norm_path = os.path.normpath(os.path.abspath(filepath))
        target_sheet = str(sheet_name).strip() if sheet_name else ""
        target_cell = str(cell_pos).strip() if cell_pos else ""
        has_valid_sheet = bool(target_sheet) and target_sheet not in ("ファイル全体", "不明")
        has_valid_cell = self._is_valid_cell_ref(target_cell)

        label_info = os.path.basename(norm_path)
        if has_valid_sheet and has_valid_cell:
            label_info += f" ({target_sheet}!{target_cell})"
        elif has_valid_sheet:
            label_info += f" ({target_sheet})"
        self.status_label.config(text=f"Excelを開いています: {label_info} ...")

        def _worker():
            pythoncom_mod = None
            co_initialized = False
            excel = None
            wb = None
            created_new_excel = False
            try:
                import pythoncom
                import win32com.client
                pythoncom_mod = pythoncom
                pythoncom_mod.CoInitialize()
                co_initialized = True

                norm_key = os.path.normcase(norm_path)

                # 既に起動中のExcelがあり、対象ファイルを開いている場合はそれを再利用する
                try:
                    active_excel = win32com.client.GetActiveObject("Excel.Application")
                    for open_wb in active_excel.Workbooks:
                        try:
                            if os.path.normcase(os.path.abspath(open_wb.FullName)) == norm_key:
                                excel = active_excel
                                wb = open_wb
                                break
                        except Exception:
                            continue
                    # 対象ファイル未オープンでも既存Excelが正常に応答するなら利用候補にする
                    if excel is None:
                        _ = active_excel.Workbooks.Count
                        excel = active_excel
                except Exception:
                    excel = None
                    wb = None

                def _create_new_excel():
                    try:
                        return win32com.client.DispatchEx("Excel.Application")
                    except Exception:
                        return win32com.client.Dispatch("Excel.Application")

                if excel is None:
                    excel = _create_new_excel()
                    created_new_excel = True

                def _open_and_navigate(app_obj, existing_wb):
                    # ブックを開く際・シート切替・セル選択時に、.xlsm内の自動実行マクロ
                    # (Workbook_Open / Worksheet_Activate等) が発火してエラーダイアログで止まるのを防止する
                    prev_events = None
                    prev_sec = None
                    prev_alerts = None
                    try:
                        prev_events = app_obj.EnableEvents
                        app_obj.EnableEvents = False
                    except Exception:
                        pass
                    try:
                        prev_sec = app_obj.AutomationSecurity
                        app_obj.AutomationSecurity = 3  # msoAutomationSecurityForceDisable
                    except Exception:
                        pass
                    try:
                        prev_alerts = app_obj.DisplayAlerts
                        app_obj.DisplayAlerts = False
                    except Exception:
                        pass

                    opened_wb = existing_wb
                    msg_text = f"Excelを開きました: {os.path.basename(norm_path)}"
                    try:
                        if opened_wb is None:
                            try:
                                opened_wb = app_obj.Workbooks.Open(
                                    norm_path,
                                    UpdateLinks=0,
                                    IgnoreReadOnlyRecommended=True,
                                    Notify=False,
                                )
                            except TypeError:
                                opened_wb = app_obj.Workbooks.Open(norm_path, UpdateLinks=0)

                        # ウィンドウを可視化・最大化してからシート切替・セル選択を行うとCOMエラーが起きにくい
                        app_obj.Visible = True
                        try:
                            app_obj.WindowState = -4137  # xlMaximized
                        except Exception:
                            pass
                        try:
                            opened_wb.Activate()
                        except Exception:
                            pass
                        try:
                            if opened_wb.Windows.Count >= 1:
                                opened_wb.Windows(1).WindowState = -4137  # xlMaximized
                        except Exception:
                            pass

                        # 対象シートをアクティブ化し、該当セルを選択して画面にスクロール表示
                        if has_valid_sheet:
                            ws = None
                            try:
                                ws = opened_wb.Worksheets(target_sheet)
                                # 非表示シート(xlSheetVisible=-1以外)は無理にアクティブ化しない
                                if getattr(ws, "Visible", -1) == -1:
                                    ws.Activate()
                                    msg_text += f" / シート: {target_sheet}"
                                else:
                                    ws = None
                            except Exception:
                                ws = None

                            if ws is not None and has_valid_cell:
                                try:
                                    target_range = ws.Range(target_cell)
                                    app_obj.Goto(target_range, True)
                                    try:
                                        target_range.Select()
                                    except Exception:
                                        pass
                                    msg_text += f" / セル: {target_cell} を選択"
                                except Exception:
                                    pass
                    finally:
                        # Excelの既存設定を必ず元に戻す
                        if prev_events is not None:
                            try:
                                app_obj.EnableEvents = prev_events
                            except Exception:
                                pass
                        if prev_sec is not None:
                            try:
                                app_obj.AutomationSecurity = prev_sec
                            except Exception:
                                pass
                        if prev_alerts is not None:
                            try:
                                app_obj.DisplayAlerts = prev_alerts
                            except Exception:
                                pass
                    return opened_wb, msg_text

                # 既存Excelが編集中などでCOM拒否された場合は、独立した新規Excelでリトライする
                try:
                    wb, navigated_msg = _open_and_navigate(excel, wb)
                except Exception:
                    if not created_new_excel:
                        excel = _create_new_excel()
                        created_new_excel = True
                        wb = None
                        wb, navigated_msg = _open_and_navigate(excel, None)
                    else:
                        raise

                # Win32 APIでも確実に最大化＋前面表示する
                try:
                    import ctypes
                    hwnd = getattr(excel, "Hwnd", 0)
                    if hwnd:
                        ctypes.windll.user32.ShowWindow(hwnd, 3)  # SW_MAXIMIZE
                        ctypes.windll.user32.SetForegroundWindow(hwnd)
                except Exception:
                    pass

                try:
                    self.root.after(0, lambda m=navigated_msg: self.status_label.config(text=m))
                except Exception:
                    pass

            except Exception:
                # 新規起動したExcelが非表示のまま裏に残るのを防止するため、ブック未オープンなら終了する
                if created_new_excel and excel is not None and wb is None:
                    try:
                        if getattr(excel.Workbooks, "Count", 0) == 0:
                            excel.Quit()
                    except Exception:
                        pass
                # pywin32 未導入やCOM操作失敗時は通常の関連付け起動にフォールバック
                try:
                    os.startfile(norm_path)
                    msg = f"Excelを開きました: {os.path.basename(norm_path)}（セル自動選択は利用できませんでした）"
                    try:
                        self.root.after(0, lambda m=msg: self.status_label.config(text=m))
                    except Exception:
                        pass
                except Exception as e2:
                    err_str = str(e2)
                    try:
                        self.root.after(0, lambda s=err_str: messagebox.showerror("エラー", f"ファイルを開けませんでした:\n{s}"))
                    except Exception:
                        pass
            finally:
                if co_initialized and pythoncom_mod is not None:
                    try:
                        pythoncom_mod.CoUninitialize()
                    except Exception:
                        pass

        threading.Thread(target=_worker, daemon=True).start()

    def _open_containing_folder(self, filepath):
        """エクスプローラーで保存先フォルダを開き、対象ファイルを選択状態にする"""
        if not filepath:
            return
        norm_path = os.path.normpath(filepath)
        try:
            if os.path.exists(norm_path):
                subprocess.Popen(["explorer", "/select,", norm_path])
            else:
                parent_dir = os.path.dirname(norm_path)
                if parent_dir and os.path.exists(parent_dir):
                    os.startfile(parent_dir)
                else:
                    messagebox.showerror("エラー", f"保存先フォルダが見つかりませんでした:\n{parent_dir}")
        except Exception as e:
            messagebox.showerror("エラー", f"フォルダを開けませんでした:\n{str(e)}")

    def _copy_error_record(self, filepath, values):
        """エラー情報をクリップボードへコピーする"""
        if not values or len(values) < 5:
            return
        text = (
            f"ファイル: {filepath or values[0]}\n"
            f"シート名: {values[1]}\n"
            f"セル位置: {values[2]}\n"
            f"エラー区分: {values[3]}\n"
            f"詳細内容: {values[4]}"
        )
        self.root.clipboard_clear()
        self.root.clipboard_append(text)
        self.status_label.config(text="エラー詳細をクリップボードにコピーしました。")

    def _show_tree_context_menu(self, event):
        """結果一覧の右クリックコンテキストメニューを表示する"""
        row_id = self.tree.identify_row(event.y)
        if not row_id:
            return
        self.tree.selection_set(row_id)
        filepath, values = self._get_selected_tree_record()
        if not values or len(values) < 5:
            return

        menu = tk.Menu(self.root, tearoff=0)
        menu.add_command(label="エラー詳細を表示", command=lambda: self._show_detail_popup(None))
        menu.add_separator()
        menu.add_command(
            label="Excelを開いて該当セルを選択",
            command=lambda: self._open_excel_file(filepath, values[1], values[2])
        )
        menu.add_command(label="保存先フォルダを開く", command=lambda: self._open_containing_folder(filepath))
        menu.add_separator()
        menu.add_command(label="エラー内容をコピー", command=lambda: self._copy_error_record(filepath, values))
        try:
            menu.tk_popup(event.x_root, event.y_root)
        finally:
            menu.grab_release()

    def _export_csv(self):
        """現在表示中のチェック結果一覧をCSV(UTF-8 BOM付き)で保存する"""
        items = self.tree.get_children()
        if not items:
            messagebox.showinfo("情報", "出力する結果がありません。")
            return

        default_name = f"CheckDailyReports_結果_{datetime.now().strftime('%Y%m%d_%H%M%S')}.csv"
        save_path = filedialog.asksaveasfilename(
            title="チェック結果をCSV形式で保存",
            defaultextension=".csv",
            initialfile=default_name,
            filetypes=[("CSVファイル (*.csv)", "*.csv"), ("すべてのファイル", "*.*")]
        )
        if not save_path:
            return

        try:
            with open(save_path, "w", encoding="utf-8-sig", newline="") as f:
                writer = csv.writer(f)
                writer.writerow(["ファイル名", "ファイルパス", "シート名", "セル位置", "エラー区分", "エラー詳細内容"])
                for item_id in items:
                    values = self._extract_data_values(self.tree.item(item_id, "values"))
                    tags = self.tree.item(item_id, "tags")
                    filepath = tags[0] if tags else ""
                    writer.writerow([
                        values[0] if len(values) > 0 else "",
                        filepath,
                        values[1] if len(values) > 1 else "",
                        values[2] if len(values) > 2 else "",
                        values[3] if len(values) > 3 else "",
                        values[4] if len(values) > 4 else "",
                    ])
            self.status_label.config(text=f"CSVを出力しました: {os.path.basename(save_path)}")
            messagebox.showinfo("出力完了", f"チェック結果を保存しました。\n{save_path}")
        except Exception as e:
            messagebox.showerror("エラー", f"CSVファイルの保存に失敗しました:\n{str(e)}")

    def _finish_checker_with_error(self, error_message):
        self.is_processing = False
        self.progress_bar["value"] = 0
        self.status_label.config(text="エラーによりチェックを中断しました。")
        self.start_btn.config(state=tk.NORMAL, bg=self.primary_color)
        self.stop_btn.config(state=tk.DISABLED, bg="#9ca3af")
        self.settings_btn.config(state=tk.NORMAL)
        messagebox.showerror("エラー", error_message)

    def _show_detail_popup(self, event):
        filepath, values = self._get_selected_tree_record()
        if not values or len(values) < 5:
            return
            
        popup = tk.Toplevel(self.root)
        popup.title("エラー詳細情報")
        popup.minsize(560, 380)
        popup.transient(self.root)
        popup.grab_set()
        popup.configure(bg=self.bg_color)
        popup.bind("<Escape>", lambda e: popup.destroy())
        self._center_popup(popup, 660, 440)

        # 上部ブルーバナー
        header = tk.Frame(popup, bg=self.primary_color, padx=20, pady=12)
        header.pack(fill=tk.X)
        tk.Label(
            header,
            text="エラー詳細情報",
            font=("Yu Gothic UI", 13, "bold"),
            bg=self.primary_color,
            fg="#ffffff",
            anchor="w"
        ).pack(side=tk.LEFT)
        tk.Label(
            header,
            text=values[3],
            font=("Yu Gothic UI", 9, "bold"),
            bg="#1d4ed8",
            fg="#dbeafe",
            padx=8,
            pady=2
        ).pack(side=tk.RIGHT)

        # 本体白カード
        body_wrap = tk.Frame(popup, bg=self.bg_color, padx=16, pady=12)
        body_wrap.pack(fill=tk.BOTH, expand=True)

        card = tk.Frame(body_wrap, bg=self.card_bg, highlightthickness=1, highlightbackground=self.border_color, padx=16, pady=14)
        card.pack(fill=tk.BOTH, expand=True)

        meta_rows = [
            ("ファイル名:", values[0]),
            ("ファイルパス:", filepath or values[0]),
            ("シート / セル:", f"{values[1]}  /  {values[2]}"),
            ("エラー区分:", values[3]),
        ]

        for r_idx, (lbl, val) in enumerate(meta_rows):
            tk.Label(card, text=lbl, font=("Yu Gothic UI", 9, "bold"), bg=self.card_bg, fg=self.text_secondary, anchor="w").grid(row=r_idx, column=0, sticky="nw", pady=4)
            tk.Label(card, text=val, font=("Yu Gothic UI", 9), bg=self.card_bg, fg=self.text_primary, justify=tk.LEFT, anchor="w", wraplength=480).grid(row=r_idx, column=1, sticky="nw", pady=4, padx=(12, 0))

        tk.Label(card, text="詳細説明:", font=("Yu Gothic UI", 9, "bold"), bg=self.card_bg, fg=self.text_secondary, anchor="w").grid(row=4, column=0, sticky="nw", pady=(8, 4))
        
        detail_txt = tk.Text(
            card,
            font=("Yu Gothic UI", 10),
            height=6,
            wrap=tk.WORD,
            bg="#f8fafc",
            fg=self.text_primary,
            relief=tk.SOLID,
            bd=1,
            padx=8,
            pady=6
        )
        detail_txt.insert(tk.END, values[4])
        detail_txt.config(state=tk.DISABLED)
        detail_txt.grid(row=4, column=1, sticky="nsew", pady=(8, 4), padx=(12, 0))

        card.rowconfigure(4, weight=1)
        card.columnconfigure(1, weight=1)

        # フッター操作ボタン
        footer = tk.Frame(popup, bg=self.bg_color, padx=16, pady=10)
        footer.pack(side=tk.BOTTOM, fill=tk.X)

        ttk.Button(
            footer,
            text="Excelを開いて該当セルを選択",
            command=lambda: self._open_excel_file(filepath, values[1], values[2])
        ).pack(side=tk.LEFT, padx=(0, 6))
        ttk.Button(footer, text="保存先フォルダを開く", command=lambda: self._open_containing_folder(filepath)).pack(side=tk.LEFT, padx=(0, 6))
        ttk.Button(footer, text="内容をコピー", command=lambda: self._copy_error_record(filepath, values)).pack(side=tk.LEFT)

        tk.Button(
            footer,
            text="閉じる",
            font=("Yu Gothic UI", 9, "bold"),
            bg=self.primary_color,
            fg="#ffffff",
            activebackground=self.primary_hover,
            activeforeground="#ffffff",
            relief=tk.FLAT,
            padx=20,
            pady=5,
            cursor="hand2",
            command=popup.destroy
        ).pack(side=tk.RIGHT)

    def _print_results(self):
        """ 結果一覧をExcelバックグラウンド処理に出力し、ネイティブな印刷プレビューダイアログを呼び出す """
        items = self.tree.get_children()
        if not items:
            messagebox.showinfo("情報", "印刷する結果がありません。")
            return
            
        try:
            import win32com.client
        except ImportError:
            messagebox.showerror("エラー", "印刷機能を使用するには 'pywin32' パッケージが必要です。")
            return

        self.status_label.config(text="印刷プレビューを準備中...")
        self.root.update()

        try:
            # 起動中の別Excelへ影響を与えないよう新規インスタンスを優先起動
            try:
                excel = win32com.client.DispatchEx("Excel.Application")
            except Exception:
                excel = win32com.client.Dispatch("Excel.Application")
            excel.Visible = False
            excel.DisplayAlerts = False
            excel.ScreenUpdating = False
            
            wb = excel.Workbooks.Add()
            ws = wb.Sheets(1)
            ws.Name = "エラーチェック結果"
            
            # ヘッダー＋データ行を2次元配列で一括書き込み（COM呼び出し回数を大幅削減）
            headers = ["ファイル名", "シート名", "セル位置", "エラー区分", "エラー詳細内容"]
            rows_data = [headers]
            for item_id in items:
                values = self._extract_data_values(self.tree.item(item_id, "values"))
                rows_data.append([str(values[col]) if col < len(values) else "" for col in range(5)])

            total_rows = len(rows_data)
            used_range = ws.Range(ws.Cells(1, 1), ws.Cells(total_rows, 5))
            # '='等で始まる詳細文字列が数式として誤解釈(#NAME?等)されるのを防ぐため文字列書式を設定
            try:
                used_range.NumberFormatLocal = "@"
            except Exception:
                try:
                    used_range.NumberFormat = "@"
                except Exception:
                    pass
            used_range.Value = tuple(tuple(r) for r in rows_data)
                    
            # 書式設定（罫線とレイアウト）
            
            # 罫線を引く (xlContinuous=1)
            for border_id in range(7, 13):
                used_range.Borders(border_id).LineStyle = 1
                used_range.Borders(border_id).Weight = 2
                
            # ヘッダー行の装飾
            header_range = ws.Range(ws.Cells(1, 1), ws.Cells(1, 5))
            header_range.Interior.Color = 14277081 # 薄いグレー
            header_range.Font.Bold = True
            
            # 列幅調整と折り返し設定
            ws.Columns.AutoFit()
            if ws.Columns(5).ColumnWidth > 50:
                ws.Columns(5).ColumnWidth = 50
                ws.Columns(5).WrapText = True
                ws.Rows.AutoFit()

            # ページ設定 (印刷用: A4横、1ページ幅に収める)
            page_setup = ws.PageSetup
            page_setup.Orientation = 2 # xlLandscape
            page_setup.Zoom = False
            page_setup.FitToPagesWide = 1
            page_setup.FitToPagesTall = False
            page_setup.CenterHorizontally = True
            page_setup.LeftHeader = "&B日報入力ミス自動チェック - 結果一覧&B"
            page_setup.RightHeader = f"出力日時: {datetime.now().strftime('%Y/%m/%d %H:%M')}"
            
            # プレビュー表示
            excel.ScreenUpdating = True
            excel.Visible = True
            try:
                import ctypes
                hwnd = excel.Hwnd
                ctypes.windll.user32.SetForegroundWindow(hwnd)
            except Exception:
                pass
                
            # 印刷ダイアログ（プレビュー画面）の呼び出し。ここでユーザー操作を待機
            ws.PrintPreview()
            
            # プレビューが閉じられたらブックを破棄してExcelを終了
            wb.Close(SaveChanges=False)
            if excel.Workbooks.Count == 0:
                excel.Quit()
                
            self.status_label.config(text="印刷プレビューを終了しました。")
                
        except Exception as e:
            messagebox.showerror("エラー", f"印刷プレビューの起動に失敗しました:\n{str(e)}\n\n※Excelが起動できる状態か確認してください。")
            try:
                if 'wb' in locals():
                    wb.Close(SaveChanges=False)
                if 'excel' in locals():
                    excel.Quit()
            except Exception:
                pass

    # ==========================================
    # ヘルパーメソッド
    # ==========================================
    def _should_check_sheet(self, sheet_name):
        exclude_keywords = ["設定", "コード", "マスタ", "master", "list", "リスト", "summary", "集計"]
        name_lower = sheet_name.lower()
        return not any(k in name_lower for k in exclude_keywords)

    def _get_clean_value(self, val):
        if val is None:
            return ""
        if isinstance(val, float):
            if val.is_integer():
                return str(int(val))
            return str(val)
        return str(val).strip()

    # ==========================================
    # エクセル解析エンジン (絶対保存・上書きしない)
    # ==========================================
    def _check_excel_file(self, filepath, start_row_val, end_row_val, cols_info, check_cfg=None):
        errors = []
        ext = os.path.splitext(filepath)[1].lower()
        if check_cfg is None:
            check_cfg = self._snapshot_check_config()

        try:
            if ext in (".xlsx", ".xlsm"):
                errors.extend(self._parse_xlsx_xlsm(filepath, start_row_val, end_row_val, cols_info, check_cfg))
        except FileReadCancelledError:
            return []
        except FileReadTimeoutError:
            has_lock = self._has_excel_lock_file(filepath)
            timeout_sec = int(self.FILE_READ_TIMEOUT_SEC)
            if has_lock:
                detail = (
                    f"他のユーザーがExcelで開いているため、ファイルの読み込みがタイムアウトしました（{timeout_sec}秒）。"
                    "ファイルを閉じてから再チェックしてください。"
                )
            else:
                detail = (
                    f"ファイルの読み込みがタイムアウトしました（{timeout_sec}秒）。"
                    "他のユーザーが開いているか、ネットワーク／クラウド同期処理中の可能性があります。"
                )
            errors.append({
                "sheet": "ファイル全体",
                "cell": "N/A",
                "type": "読込スキップ",
                "detail": detail
            })
        except PermissionError as e:
            errors.append({
                "sheet": "ファイル全体",
                "cell": "N/A",
                "type": "読込スキップ",
                "detail": (
                    "他のユーザーがファイルを開いているか、アクセス権限がないため読み込めませんでした。"
                    f"ファイルを閉じてから再チェックしてください。 (詳細: {str(e)})"
                )
            })
        except Exception as e:
            has_lock = self._has_excel_lock_file(filepath)
            lock_note = " 他のユーザーが編集中・保存中の可能性があります。" if has_lock else ""
            errors.append({
                "sheet": "ファイル全体",
                "cell": "N/A",
                "type": "読込失敗",
                "detail": f"Excelファイルを開くことができませんでした。破損またはパスワード保護の可能性があります。{lock_note} (エラー: {str(e)})"
            })
        return errors

    def _parse_xlsx_xlsm(self, filepath, start_row_val, end_row_val, cols_info, check_cfg=None):
        errors = []
        if check_cfg is None:
            check_cfg = self._snapshot_check_config()

        # ネットワーク／クラウドドライブ上のファイルを直接開き続けず、タイムアウト付きでメモリへ一括読み込みする
        file_bytes = self._read_file_bytes_with_timeout(filepath)

        need_smart = check_cfg.get("smart_scan", True)
        need_mng = check_cfg.get("mng_no", True)
        need_code = check_cfg.get("code_integrity", True)
        need_num = check_cfg.get("numeric_format", True)
        need_time = check_cfg.get("time_multiples", True)
        need_tmpl = check_cfg.get("template_compare", True) and bool(self.template_cache)
        need_data_checks = need_smart or need_mng or need_code or need_num or need_time

        wb = None
        wb_formula = None
        try:
            # 値ベースのチェックが1つ以上有効な場合のみ data_only=True で開く
            if need_data_checks:
                wb = openpyxl.load_workbook(io.BytesIO(file_bytes), read_only=True, data_only=True)
                sheet_names = wb.sheetnames
            elif need_tmpl:
                wb_formula = openpyxl.load_workbook(io.BytesIO(file_bytes), read_only=True, data_only=False)
                sheet_names = wb_formula.sheetnames
            else:
                return errors

            # 基準テンプレート比較が必要なシートがある場合、メモリ上の同じバイト列から1回だけ数式用ブックを開く
            if need_tmpl and wb_formula is None:
                has_matching_sheet = any(
                    self._should_check_sheet(s) and s in self.template_cache
                    for s in sheet_names
                )
                if has_matching_sheet:
                    wb_formula = openpyxl.load_workbook(io.BytesIO(file_bytes), read_only=True, data_only=False)

            # 必要な最大列を事前計算（1シートにつき1回だけ iter_rows するため）
            max_col_base = 0
            if need_smart:
                max_col_base = max(max_col_base, 50)
            if need_mng or need_code:
                max_col_base = max(max_col_base, max(cols_info['mng'], cols_info['kat'], cols_info['sag'], cols_info['tot'], 7) + 1)
            if need_num:
                max_col_base = max(max_col_base, max(cols_info['mng'], cols_info['kat'], cols_info['sag'], 42) + 1)
            if need_time:
                max_col_base = max(max_col_base, 44)

            for sheet_name in sheet_names:
                if self.cancel_requested:
                    break

                if not self._should_check_sheet(sheet_name):
                    continue

                # 値ベースのチェック（1シートにつきXMLパースを1回だけ実施し、全チェックで使い回す）
                if wb is not None:
                    sheet = wb[sheet_name]
                    # max_row == 0 の空シートのみ除外し、dimension欠落で max_row is None の場合もチェック漏れを防ぐ
                    if sheet.max_row != 0:
                        max_row_needed = 0
                        unbounded_rows = False
                        if need_smart:
                            max_row_needed = max(max_row_needed, 250)
                        if need_mng or need_code or need_num:
                            row_lim = end_row_val if end_row_val is not None else sheet.max_row
                            if row_lim is None:
                                unbounded_rows = True
                            else:
                                max_row_needed = max(max_row_needed, row_lim)
                        if need_time:
                            max_row_needed = max(max_row_needed, 7)

                        iter_max_row = None if unbounded_rows else max_row_needed
                        sheet_rows = list(
                            sheet.iter_rows(
                                min_row=1,
                                max_row=iter_max_row,
                                max_col=max_col_base,
                                values_only=True,
                            )
                        )
                        if sheet_rows:
                            # 1. 氏名・日付等のスマートスキャンチェック
                            if need_smart:
                                self._scan_sheet_data_xlsx(sheet_rows, sheet_name, errors)

                            # 2. & 3. 管理No・コードの未入力整合性検証
                            if need_mng or need_code:
                                self._check_code_integrity_xlsx(
                                    sheet_rows, sheet_name, errors, start_row_val, end_row_val, cols_info, check_cfg
                                )

                            # 5. 時間単位チェック (倍数可変)
                            if need_time:
                                self._check_time_multiples_xlsx(
                                    sheet_rows, sheet_name, errors, check_cfg.get("time_multiple_val", 60)
                                )

                            # 4. 数値フォーマットチェック (空白か数値以外の検証)
                            if need_num:
                                self._check_numeric_format_xlsx(
                                    sheet_rows, sheet_name, errors, start_row_val, end_row_val, cols_info
                                )

                # 6. 基準テンプレート比較
                if wb_formula is not None and sheet_name in self.template_cache:
                    self._compare_with_template_xlsx(wb_formula, sheet_name, errors, start_row_val, end_row_val, cols_info)
        finally:
            if wb_formula is not None:
                try:
                    wb_formula.close()
                except Exception:
                    pass
            if wb is not None:
                try:
                    wb.close()
                except Exception:
                    pass
        return errors

    # ------------------------------------------
    # 空白か数値以外のフォーマット検証ロジック (.xlsx 用)
    # ------------------------------------------
    def _check_numeric_format_xlsx(self, sheet_rows, sheet_name, errors, start_row_val, end_row_val, cols_info):
        start_row = start_row_val
        end_row_limit = min(end_row_val, len(sheet_rows)) if end_row_val is not None else len(sheet_rows)
        if end_row_limit < start_row:
            return
        
        mng_idx = cols_info['mng']
        kat_idx = cols_info['kat']
        sag_idx = cols_info['sag']
        
        # M(12) 〜 AQ(42)  ※0-indexed
        m_to_aq_indices = list(range(12, 43))
        
        # チェック対象の列インデックスのセット（列文字も事前解決して高速化）
        check_col_indices = sorted({c for c in ([mng_idx, kat_idx, sag_idx] + m_to_aq_indices) if c >= 0})
        if not check_col_indices:
            return
        col_letters = {c: openpyxl.utils.get_column_letter(c + 1) for c in check_col_indices}

        for r_idx in range(start_row, end_row_limit + 1):
            row = sheet_rows[r_idx - 1]
            row_len = len(row)
            for c_idx in check_col_indices:
                if c_idx < row_len:
                    val = row[c_idx]
                    if val is None or (isinstance(val, (int, float)) and not isinstance(val, bool)):
                        continue
                    val_str = self._get_clean_value(val)
                    if val_str == "" or val_str.lower() == "none":
                        continue
                    
                    try:
                        float(val_str)
                    except ValueError:
                        cell_pos = f"{col_letters[c_idx]}{r_idx}"
                        errors.append({
                            "sheet": sheet_name,
                            "cell": cell_pos,
                            "type": "数値フォーマットチェック",
                            "detail": f"空白か数値であるべきセルに、それ以外の値（'{val_str}'）が入力されています。"
                        })

    # ------------------------------------------
    # テンプレート書き換え検証ロジック (除外セル判定)
    # ------------------------------------------
    def _is_input_cell(self, r, c, start_row_val, end_row_val, cols_info):
        """セル位置 (r, c) [0-indexed] がユーザーの入力可能エリア（除外対象）か判定する"""
        start_row = start_row_val - 1
        end_row = end_row_val if end_row_val is not None else 100000

        # 新規除外設定：M3からAQ3およびM4をテンプレート比較エラーから除外
        # M3からAQ3: 3行目 (0-indexedで r == 2), M(13列目, c == 12) 〜 AQ(43列目, c == 42)
        if r == 2 and (12 <= c <= 42):
            return True
            
        # M4: 4行目 (0-indexedで r == 3), M(13列目, c == 12)
        if r == 3 and c == 12:
            return True

        # 指定されたテンプレート厳格チェック対象範囲は、入力セル（除外対象）から完全に除外する（必ず False を返す）
        # 1. G2からAS6: 2 <= 行 <= 6, G(7列) <= 列 <= AS(45列) (0-indexed: 1 <= r <= 5, 6 <= c <= 44)
        if (1 <= r <= 5) and (6 <= c <= 44):
            return False
            
        # 2. B7からAS7: 行 == 7, B(2列) <= 列 <= AS(45列) (0-indexed: r == 6, 1 <= c <= 44)
        if (r == 6) and (1 <= c <= 44):
            return False
            
        # 3. B4からL6: 4 <= 行 <= 6, B(2列) <= 列 <= L(12列) (0-indexed: 3 <= r <= 5, 1 <= c <= 11)
        if (3 <= r <= 5) and (1 <= c <= 11):
            return False
            
        # 4. J8からJ158: 8 <= 行 <= 158, 列 == J(10列) (0-indexed: 7 <= r <= 157, c == 9)
        if (7 <= r <= 157) and (c == 9):
            return False
            
        # 5. L8からL158: 8 <= 行 <= 158, 列 == L(12列) (0-indexed: 7 <= r <= 157, c == 11)
        if (7 <= r <= 157) and (c == 11):
            return False
            
        # 6. AR8からAR158: 8 <= 行 <= 158, 列 == AR(44列) (0-indexed: 7 <= r <= 157, c == 43)
        if (7 <= r <= 157) and (c == 43):
            return False
            
        # 7. A8からA158: 8 <= 行 <= 158, 列 == A(1列) (0-indexed: 7 <= r <= 157, c == 0)
        if (7 <= r <= 157) and (c == 0):
            return False

        # M6〜AR7（行インデックス 5, 6 かつ 列インデックス 12〜43）
        if r in (5, 6) and (12 <= c <= 43):
            return True
            
        # ユーザー指定の入力＆走査可能セルの除外範囲（8行目(7)〜158行目(157)）
        if start_row <= r < end_row:
            # B8からI158 (列インデックス B(1)〜I(8))
            if 1 <= c <= 8:
                return True
            # K8からK158 (列インデックス K(10))
            if c == 10:
                return True
            # M8からAQ158 (列インデックス M(12)〜AQ(42))
            if 12 <= c <= 42:
                return True
            # AS8からAS158 (列インデックス AS(44)) を除外
            if c == 44:
                return True
                    
        # 氏名・日付等の周辺（B3〜N3周辺など、日報ヘッダー部の入力欄を自動除外）
        if r in (2, 3) and (1 <= c <= 6):
            return True
            
        return False

    def _compare_with_template_xlsx(self, wb_formula, sheet_name, errors, start_row_val, end_row_val, cols_info):
        temp_entry = self.template_cache[sheet_name]
        
        if sheet_name not in wb_formula.sheetnames:
            return
        sheet_formula = wb_formula[sheet_name]

        # 最適化済みキャッシュ(事前フィルタ済み辞書形式)の場合
        if isinstance(temp_entry, dict):
            max_row = temp_entry.get("max_row", 0)
            max_col = temp_entry.get("max_col", 0)
            checks = temp_entry.get("checks", [])
            if not checks or max_row <= 0 or max_col <= 0:
                return

            # 末尾の不要な空行・空列をパースしないよう上限を指定して1回で読み込み
            rows_formula = list(
                sheet_formula.iter_rows(
                    min_row=1,
                    max_row=max_row,
                    max_col=max_col,
                    values_only=True,
                )
            )
            nrows = len(rows_formula)
            for r_idx, c_idx, cell_pos, val_temp in checks:
                if r_idx >= nrows:
                    continue
                row_target = rows_formula[r_idx]
                if c_idx >= len(row_target):
                    continue
                val_target = self._get_clean_value(row_target[c_idx])
                if val_target != val_temp:
                    errors.append({
                        "sheet": sheet_name,
                        "cell": cell_pos,
                        "type": "基準テンプレート不整合チェック",
                        "detail": f"入力セル以外の固定文字または数式が変更されています。[基準数式: '{val_temp}' / 対象数式: '{val_target}']"
                    })
            return

        # 互換フォールバック（2次元リスト形式のキャッシュが直接設定された場合）
        temp_data = temp_entry
        max_col = max((len(r) for r in temp_data), default=0)
        if not temp_data or max_col == 0:
            return
        rows_formula = list(
            sheet_formula.iter_rows(
                min_row=1,
                max_row=len(temp_data),
                max_col=max_col,
                values_only=True,
            )
        )
        nrows = len(rows_formula)
        for r_idx in range(min(nrows, len(temp_data))):
            row_target = rows_formula[r_idx]
            row_temp = temp_data[r_idx]
            for c_idx in range(min(len(row_target), len(row_temp))):
                if self._is_input_cell(r_idx, c_idx, start_row_val, end_row_val, cols_info):
                    continue
                val_target = self._get_clean_value(row_target[c_idx])
                val_temp = row_temp[c_idx]
                if val_target != val_temp:
                    cell_pos = f"{openpyxl.utils.get_column_letter(c_idx + 1)}{r_idx + 1}"
                    errors.append({
                        "sheet": sheet_name,
                        "cell": cell_pos,
                        "type": "基準テンプレート不整合チェック",
                        "detail": f"入力セル以外の固定文字または数式が変更されています。[基準数式: '{val_temp}' / 対象数式: '{val_target}']"
                    })

    # ------------------------------------------
    # M6〜AR6, M7〜AR7 時間チェック用ロジック (.xlsx 用)
    # ------------------------------------------
    def _check_time_multiples_xlsx(self, sheet_rows, sheet_name, errors, multiple=60):
        if not isinstance(multiple, int) or multiple <= 0:
            multiple = 60

        # 6行目と7行目をチェック (0-indexed: 5, 6)
        for r_idx in (6, 7):
            if r_idx > len(sheet_rows):
                continue
            row = sheet_rows[r_idx - 1]
            # M(13列目 -> index 12) から AR(44列目 -> index 43)
            end_c = min(44, len(row))
            for c_idx in range(12, end_c):
                val = row[c_idx]
                val_str = self._get_clean_value(val)
                if val_str == "" or val_str.lower() == "none":
                    continue

                cell_pos = f"{openpyxl.utils.get_column_letter(c_idx + 1)}{r_idx}"
                try:
                    num_val = float(val_str)
                    if not num_val.is_integer():
                        errors.append({
                            "sheet": sheet_name,
                            "cell": cell_pos,
                            "type": "勤務時間単位チェック",
                            "detail": f"{r_idx}行目のセル値（{val_str}）は整数（0または{multiple}の倍数）ではありません。"
                        })
                        continue
                    
                    num_int = int(num_val)
                    if num_int != 0 and num_int % multiple != 0:
                        errors.append({
                            "sheet": sheet_name,
                            "cell": cell_pos,
                            "type": "勤務時間単位チェック",
                            "detail": f"{r_idx}行目のセル値（{num_int}）は0または{multiple}の倍数ではありません。"
                        })
                except ValueError:
                    errors.append({
                        "sheet": sheet_name,
                        "cell": cell_pos,
                        "type": "勤務時間単位チェック",
                        "detail": f"{r_idx}行目のセルに数値以外の値（'{val_str}'）が入力されています。"
                    })

    # ------------------------------------------
    # 管理Noと型枠/作業コードの未入力整合性検証 (.xlsx 用)
    # ------------------------------------------
    def _check_code_integrity_xlsx(self, sheet_rows, sheet_name, errors, start_row_val, end_row_val, cols_info, check_cfg=None):
        if check_cfg is None:
            check_cfg = self._snapshot_check_config()
        chk_mng = check_cfg.get("mng_no", True)
        chk_code = check_cfg.get("code_integrity", True)

        start_row = start_row_val
        end_row_limit = min(end_row_val, len(sheet_rows)) if end_row_val is not None else len(sheet_rows)
        if end_row_limit < start_row:
            return
        
        mng_idx = cols_info['mng']
        kat_idx = cols_info['kat']
        sag_idx = cols_info['sag']
        tot_idx = cols_info['tot']

        max_col_idx = max(mng_idx, kat_idx, sag_idx, tot_idx, 7)
        if max_col_idx < 0:
            return

        mng_col_letter = openpyxl.utils.get_column_letter(mng_idx + 1) if mng_idx >= 0 else "?"

        for r_idx in range(start_row, end_row_limit + 1):
            row = sheet_rows[r_idx - 1]
            row_len = len(row)

            mng_val = self._get_clean_value(row[mng_idx]) if 0 <= mng_idx < row_len else ""
                
            is_valid_mng = False
            if mng_val and mng_val != "None":
                if mng_val.isdigit():
                    val_num = int(mng_val)
                    if not (40000 <= val_num <= 50000):
                        is_valid_mng = True
                elif len(mng_val) >= 4:
                    is_valid_mng = True
                            
            # 合計値（実績）の算出（固定された指定列の値のみを見る）
            total_num = 0.0
            if 0 <= tot_idx < row_len:
                total_val = self._get_clean_value(row[tot_idx])
                if total_val:
                    try:
                        total_num = float(total_val)
                    except ValueError:
                        pass
                        
            kat_val = self._get_clean_value(row[kat_idx]) if 0 <= kat_idx < row_len else ""
            text_sag_val = self._get_clean_value(row[sag_idx]) if 0 <= sag_idx < row_len else ""
                    
            is_kat_empty = (kat_val == "" or kat_val == "None" or kat_val == "0")
            is_sag_empty = (text_sag_val == "" or text_sag_val == "None" or text_sag_val == "0")

            # C〜H列 (インデックス 2〜7) の空白以外チェック
            c_to_h_has_value = False
            for c_idx in range(2, min(8, row_len)):
                val_str = self._get_clean_value(row[c_idx])
                if val_str != "" and val_str.lower() != "none":
                    c_to_h_has_value = True
                    break

            # C,D,E,F,G,Hが空白以外で、B,I,Kが空白の場合にエラー (コード整合性チェックの一部)
            if chk_code and c_to_h_has_value and not is_valid_mng and is_kat_empty and is_sag_empty:
                errors.append({
                    "sheet": sheet_name,
                    "cell": f"{mng_col_letter}{r_idx}",
                    "type": "コード未入力チェック",
                    "detail": f"{r_idx}行目のC〜H列に記述がありますが、管理No(B)、型枠コード(I)、作業コード(K)がすべて未入力です。"
                })
                continue

            # 2. 管理No未入力チェックが有効な場合
            if chk_mng and not is_valid_mng and total_num > 0:
                errors.append({
                    "sheet": sheet_name,
                    "cell": f"{mng_col_letter}{r_idx}",
                    "type": "管理No未入力チェック",
                    "detail": f"作業実績（合計 {total_num}）が入力されていますが、管理Noが未入力です。"
                })

            # 3. コード未入力チェックが有効な場合
            elif chk_code and is_valid_mng:
                if is_kat_empty and is_sag_empty:
                    errors.append({
                        "sheet": sheet_name,
                        "cell": f"{mng_col_letter}{r_idx}",
                        "type": "コード未入力チェック",
                        "detail": f"管理No '{mng_val}' が指定されていますが、型枠コードと作業コードの両方が未入力です。"
                    })

    # ------------------------------------------
    # 汎用スマートスキャンルールエンジン
    # ------------------------------------------
    def _get_cell_from_rows(self, sheet_rows, r, c):
        """1-indexed の (r, c) に対応するセル値をメモリ上の2次元リストから安全に取得する"""
        if r < 1 or c < 1 or r > len(sheet_rows):
            return None
        row = sheet_rows[r - 1]
        if c > len(row):
            return None
        return row[c - 1]

    def _scan_sheet_data_xlsx(self, sheet_or_rows, sheet_name, errors):
        # 2次元リストが渡された場合はそのまま再利用し、シートオブジェクトが渡された場合も互換対応する
        if isinstance(sheet_or_rows, list):
            sheet_rows = sheet_or_rows
        else:
            sheet_rows = list(sheet_or_rows.iter_rows(max_row=250, max_col=50, values_only=True))
        scan_limit = min(200, len(sheet_rows))

        for r_idx in range(1, scan_limit + 1):
            row = sheet_rows[r_idx - 1]
            for c_idx, cell_val in enumerate(row, start=1):
                if cell_val is None or not isinstance(cell_val, str):
                    continue
                
                clean_val = cell_val.replace(" ", "").replace("　", "")
                
                if any(k in clean_val for k in ["氏名", "担当者", "名前", "記述者", "作成者"]) and "印" not in clean_val:
                    self._validate_neighbor_xlsx(sheet_rows, sheet_name, r_idx, c_idx, "氏名", errors)

                if any(k in clean_val for k in ["日付", "年月日", "作成日", "報告日"]):
                    self._validate_neighbor_xlsx(sheet_rows, sheet_name, r_idx, c_idx, "日付", errors)

                if any(k == clean_val for k in ["時間", "工数", "作業時間", "h", "H"]):
                    self._validate_table_column_xlsx(sheet_rows, sheet_name, r_idx, c_idx, errors)

    def _validate_neighbor_xlsx(self, sheet_rows, sheet_name, r, c, item_type, errors):
        candidates = []
        candidates.append((r, c + 1, "右隣"))
        candidates.append((r + 1, c, "下"))

        validated = False
        for target_r, target_c, direction in candidates:
            val = self._get_cell_from_rows(sheet_rows, target_r, target_c)
            if val is not None and str(val).strip() != "":
                val_str = str(val).strip()
                cell_pos_str = f"{openpyxl.utils.get_column_letter(target_c)}{target_r}"
                
                if item_type == "日付":
                    if isinstance(val, (datetime, date)):
                        pass
                    else:
                        if not self._is_valid_date_string(val_str):
                            errors.append({
                                "sheet": sheet_name,
                                "cell": cell_pos_str,
                                "type": "氏名・日付等スマートスキャン",
                                "detail": f"「{item_type}」セルの{direction}に有効な日付が入力されていません。入力値: '{val_str}'"
                            })
                validated = True
                break

        if not validated:
            col_letter = openpyxl.utils.get_column_letter(c)
            errors.append({
                "sheet": sheet_name,
                "cell": f"{col_letter}{r}",
                "type": "氏名・日付等スマートスキャン",
                "detail": f"「{item_type}」セルの周辺（右隣または下）に有効なデータが入力されていません。"
            })

    def _validate_table_column_xlsx(self, sheet_rows, sheet_name, header_r, header_c, errors):
        consecutive_empty = 0
        r = header_r + 1
        max_rows = len(sheet_rows)
        
        while consecutive_empty < 3 and r <= max_rows:
            val = self._get_cell_from_rows(sheet_rows, r, header_c)
            cell_pos_str = f"{openpyxl.utils.get_column_letter(header_c)}{r}"
            
            other_data_filled = False
            for col_idx in range(1, 20):
                if col_idx != header_c:
                    other_val = self._get_cell_from_rows(sheet_rows, r, col_idx)
                    if other_val is not None and str(other_val).strip() != "":
                        other_data_filled = True
                        break
            
            if val is None or str(val).strip() == "":
                if other_data_filled:
                    errors.append({
                        "sheet": sheet_name,
                        "cell": cell_pos_str,
                        "type": "氏名・日付等スマートスキャン",
                        "detail": "業務記述行ですが、作業時間(工数)が空欄になっています。"
                    })
                consecutive_empty += 1
            else:
                consecutive_empty = 0
                try:
                    num_val = float(val)
                    if num_val < 0:
                        errors.append({
                            "sheet": sheet_name,
                            "cell": cell_pos_str,
                            "type": "氏名・日付等スマートスキャン",
                            "detail": f"作業時間に負の値が入力されています。入力値: {num_val}"
                        })
                    elif num_val > 24:
                        errors.append({
                            "sheet": sheet_name,
                            "cell": cell_pos_str,
                            "type": "氏名・日付等スマートスキャン",
                            "detail": f"1日の作業工数として過大な時間(24h超)が入力されています。入力値: {num_val}"
                        })
                except ValueError:
                    errors.append({
                        "sheet": sheet_name,
                        "cell": cell_pos_str,
                        "type": "氏名・日付等スマートスキャン",
                        "detail": f"時間入力欄に数字以外の値が入力されています。入力値: '{val}'"
                    })
            r += 1

    def _is_valid_date_string(self, text):
        patterns = [
            r"^\d{4}[-/]\d{1,2}[-/]\d{1,2}$",
            r"^\d{1,2}[-/]\d{1,2}$",
            r"^\d{4}年\d{1,2}月\d{1,2}日$",
            r"^\d{1,2}月\d{1,2}日$"
        ]
        text_clean = text.strip()
        for p in patterns:
            if re.match(p, text_clean):
                return True
        return False

if __name__ == "__main__":
    root = tk.Tk()
    app = DailyReportCheckerApp(root)
    root.mainloop()