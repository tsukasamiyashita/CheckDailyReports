# tsukasamiyashita/checkdailyreports/CheckDailyReports-94e7e606e86357cba1e8adce22bf563302ea0859/app.py
import os
import io
import re
import sys
import time
import json
import threading
from datetime import datetime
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

        # スタイル設定
        self.style = ttk.Style()
        self.style.theme_use("clam")
        
        # 配色定義
        self.bg_color = "#f3f4f6"
        self.primary_color = "#2563eb"
        self.accent_color = "#dc2626"
        
        self.root.configure(bg=self.bg_color)
        
        # Treeviewの表示スタイルカスタム（行の高さを26pxにし、文字フォントを調整）
        self.style.configure("Treeview", 
                             rowheight=26, 
                             font=("Yu Gothic UI", 10))
        self.style.configure("Treeview.Heading", 
                             font=("Yu Gothic UI", 10, "bold"))
        
        # 状態保持変数
        self.template_file = tk.StringVar() # 基準テンプレートファイルのパス
        self.filename_filter_var = tk.StringVar(value="") # ファイル名に含まれる文字フィルター(カンマ区切り可)
        self.auto_today_ym_var = tk.BooleanVar(value=True) # 起動時にファイル名フィルターを現在の年月(YYYY-MM)にする(デフォルトON)
        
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
        
        # フィルター用データ保持
        self.all_error_data = [] # 検出された全エラーデータをメモリ保持
        self.detected_error_types = set(["すべて"]) # 検出されたユニークなエラー区分の保持用

        # UIの構築
        self._build_ui()

        # メニューバーの構築
        self._build_menu()

        # 保存されているデフォルト設定の読み込み
        self._load_config()

        # ウィンドウを閉じるイベントを設定
        self.root.protocol("WM_DELETE_WINDOW", self._on_closing)

    def _build_ui(self):
        # メインコンテナ
        main_frame = ttk.Frame(self.root, padding=15)
        main_frame.pack(fill=tk.BOTH, expand=True)

        # ヘッダーエリア
        header_frame = ttk.Frame(main_frame)
        header_frame.pack(fill=tk.X, pady=(0, 10))
        
        title_label = tk.Label(
            header_frame, 
            text="日報入力ミス自動チェックツール", 
            font=("Yu Gothic UI", 16, "bold"),
            bg=self.bg_color,
            fg="#1f2937"
        )
        title_label.pack(side=tk.LEFT)
        
        ver_label = tk.Label(
            header_frame,
            text="v1.3.0",
            font=("Yu Gothic UI", 10, "italic"),
            bg=self.bg_color,
            fg="#6b7280"
        )
        ver_label.pack(side=tk.LEFT, padx=10, pady=(5, 0))

        # フォルダ選択エリア (複数フォルダ用リストボックスに変更)
        folder_frame = ttk.LabelFrame(main_frame, text=" 1. 対象フォルダ選択 (複数登録可能) ", padding=10)
        folder_frame.pack(fill=tk.X, pady=(0, 10))

        # 上段: フォルダリストと操作ボタン
        folder_top_row = ttk.Frame(folder_frame)
        folder_top_row.pack(fill=tk.X, expand=True)

        # リストボックスとスクロールバーのコンテナ
        list_container = ttk.Frame(folder_top_row)
        list_container.pack(side=tk.LEFT, fill=tk.BOTH, expand=True, padx=(0, 5))

        self.folder_scrollbar = ttk.Scrollbar(list_container, orient=tk.VERTICAL)
        self.folder_scrollbar.pack(side=tk.RIGHT, fill=tk.Y)

        self.folder_listbox = tk.Listbox(
            list_container, 
            height=4, 
            font=("Yu Gothic UI", 10), 
            yscrollcommand=self.folder_scrollbar.set,
            selectmode=tk.SINGLE
        )
        self.folder_listbox.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        self.folder_scrollbar.config(command=self.folder_listbox.yview)

        # 操作ボタンのコンテナ (右側配置)
        btn_container = ttk.Frame(folder_top_row)
        btn_container.pack(side=tk.RIGHT, fill=tk.Y)

        add_btn = ttk.Button(btn_container, text="追加 (＋)", command=self._add_folder)
        add_btn.pack(fill=tk.X, pady=2)

        remove_btn = ttk.Button(btn_container, text="削除 (ー)", command=self._remove_folder)
        remove_btn.pack(fill=tk.X, pady=2)

        save_folder_btn = ttk.Button(btn_container, text="保存", command=self._save_config_with_message)
        save_folder_btn.pack(fill=tk.X, pady=2)

        # 下段: ファイル名フィルター入力欄 (指定文字を含むExcelファイルのみチェック)
        file_filter_row = ttk.Frame(folder_frame)
        file_filter_row.pack(fill=tk.X, pady=(8, 0))

        ttk.Label(
            file_filter_row,
            text="ファイル名フィルター (含む文字・任意 / カンマ区切りで複数可):",
            font=("Yu Gothic UI", 9)
        ).pack(side=tk.LEFT, padx=(0, 6))

        self.filename_filter_entry = ttk.Entry(
            file_filter_row,
            textvariable=self.filename_filter_var,
            font=("Yu Gothic UI", 10)
        )
        self.filename_filter_entry.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=(0, 5))

        self.today_ym_btn = ttk.Button(
            file_filter_row,
            text="現在の年月",
            width=11,
            command=self._set_filename_filter_today_ym
        )
        self.today_ym_btn.pack(side=tk.LEFT, padx=(0, 5))

        self.prev_ym_btn = ttk.Button(
            file_filter_row,
            text="先月の年月",
            width=11,
            command=self._set_filename_filter_prev_ym
        )
        self.prev_ym_btn.pack(side=tk.LEFT, padx=(0, 5))

        clear_name_filter_btn = ttk.Button(
            file_filter_row,
            text="クリア",
            width=8,
            command=lambda: self.filename_filter_var.set("")
        )
        clear_name_filter_btn.pack(side=tk.LEFT, padx=(0, 8))

        self.auto_today_ym_chk = ttk.Checkbutton(
            file_filter_row,
            text="起動時に現在の年月を自動設定",
            variable=self.auto_today_ym_var
        )
        self.auto_today_ym_chk.pack(side=tk.LEFT)

        # 基準テンプレートファイル選択エリア
        template_frame = ttk.LabelFrame(main_frame, text=" 2. 基準テンプレートファイル選択 (入力以外の書き換えチェック用) ", padding=10)
        template_frame.pack(fill=tk.X, pady=(0, 10))

        self.template_entry = ttk.Entry(template_frame, textvariable=self.template_file, font=("Yu Gothic UI", 10))
        self.template_entry.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=(0, 5))

        browse_temp_btn = ttk.Button(template_frame, text="参照...", command=self._browse_template)
        browse_temp_btn.pack(side=tk.LEFT, padx=(0, 5))

        save_temp_btn = ttk.Button(template_frame, text="保存", command=self._save_config_with_message)
        save_temp_btn.pack(side=tk.RIGHT)

        # 動作ボタンエリア
        btn_frame = ttk.Frame(main_frame)
        btn_frame.pack(fill=tk.X, pady=(0, 10))

        self.start_btn = tk.Button(
            btn_frame, 
            text="チェック開始", 
            bg=self.primary_color, 
            fg="white", 
            font=("Yu Gothic UI", 11, "bold"),
            activebackground="#1d4ed8",
            activeforeground="white",
            relief=tk.FLAT,
            padx=15,
            pady=6,
            command=self._start_check_thread
        )
        self.start_btn.pack(side=tk.LEFT, padx=(0, 10))

        self.stop_btn = tk.Button(
            btn_frame, 
            text="中止", 
            bg="#9ca3af", 
            fg="white", 
            font=("Yu Gothic UI", 11, "bold"),
            activebackground="#78716c",
            activeforeground="white",
            relief=tk.FLAT,
            state=tk.DISABLED,
            padx=15,
            pady=6,
            command=self._stop_check
        )
        self.stop_btn.pack(side=tk.LEFT, padx=(0, 10))

        # 設定画面を呼び出すボタンを追加
        self.settings_btn = tk.Button(
            btn_frame, 
            text="チェック項目設定...", 
            bg="#10b981", 
            fg="white", 
            font=("Yu Gothic UI", 10, "bold"),
            activebackground="#059669",
            activeforeground="white",
            relief=tk.FLAT,
            padx=15,
            pady=6,
            command=self._show_settings_popup
        )
        self.settings_btn.pack(side=tk.LEFT)

        # 進捗バーと進捗テキスト
        self.progress_frame = ttk.Frame(main_frame)
        self.progress_frame.pack(fill=tk.X, pady=(0, 10))
        
        self.progress_bar = ttk.Progressbar(self.progress_frame, orient="horizontal", mode="determinate")
        self.progress_bar.pack(fill=tk.X, side=tk.TOP, pady=(0, 2))
        
        self.status_label = tk.Label(
            self.progress_frame, 
            text="フォルダを選択して「チェック開始」をクリックしてください。", 
            font=("Yu Gothic UI", 9),
            bg=self.bg_color,
            fg="#4b5563",
            anchor="w"
        )
        self.status_label.pack(fill=tk.X, side=tk.BOTTOM)

        # 結果表示エリア（リスト）
        list_frame = ttk.LabelFrame(main_frame, text=" 3. チェック結果一覧 (エラー検出箇所) ", padding=10)
        list_frame.pack(fill=tk.BOTH, expand=True)

        # Excelライクなフィルターバーエリア
        filter_bar = ttk.Frame(list_frame, padding=(0, 0, 0, 10))
        filter_bar.pack(fill=tk.X, side=tk.TOP)

        ttk.Label(filter_bar, text="エラー区分で抽出: ", font=("Yu Gothic UI", 10)).pack(side=tk.LEFT, padx=(0, 5))
        self.filter_type_var = tk.StringVar(value="すべて")
        self.filter_type_combobox = ttk.Combobox(filter_bar, textvariable=self.filter_type_var, state="readonly", width=22, font=("Yu Gothic UI", 10))
        self.filter_type_combobox.pack(side=tk.LEFT, padx=(0, 20))
        self.filter_type_combobox.bind("<<ComboboxSelected>>", self._on_filter_changed)
        self.filter_type_combobox.config(values=["すべて"])

        ttk.Label(filter_bar, text="キーワード検索: ", font=("Yu Gothic UI", 10)).pack(side=tk.LEFT, padx=(0, 5))
        self.filter_keyword_var = tk.StringVar()
        self.filter_keyword_entry = ttk.Entry(filter_bar, textvariable=self.filter_keyword_var, width=25, font=("Yu Gothic UI", 10))
        self.filter_keyword_entry.pack(side=tk.LEFT, padx=(0, 8))
        self.filter_keyword_entry.bind("<KeyRelease>", self._on_filter_changed)

        clear_filter_btn = ttk.Button(filter_bar, text="フィルター解除", command=self._clear_filter)
        clear_filter_btn.pack(side=tk.LEFT)

        print_btn = ttk.Button(filter_bar, text="結果を印刷...", command=self._print_results)
        print_btn.pack(side=tk.RIGHT)

        # スクロールバー
        scroll_y = ttk.Scrollbar(list_frame, orient=tk.VERTICAL)
        scroll_x = ttk.Scrollbar(list_frame, orient=tk.HORIZONTAL)

        # Treeview（カラム設定）
        cols = ("file_path", "sheet_name", "cell_pos", "error_type", "detail")
        self.tree = ttk.Treeview(
            list_frame, 
            columns=cols, 
            show="headings", 
            yscrollcommand=scroll_y.set, 
            xscrollcommand=scroll_x.set
        )
        
        # 縞模様用のタグ設定 (even: 白, odd: 少し濃く調整したソフトなグレー #e5e7eb)
        self.tree.tag_configure("even", background="#ffffff")
        self.tree.tag_configure("odd", background="#e5e7eb")
        
        scroll_y.config(command=self.tree.yview)
        scroll_y.pack(side=tk.RIGHT, fill=tk.Y)
        scroll_x.config(command=self.tree.xview)
        scroll_x.pack(side=tk.BOTTOM, fill=tk.X)
        self.tree.pack(fill=tk.BOTH, expand=True)

        # カラムヘッダー設定
        self.tree.heading("file_path", text="ファイル名 / パス")
        self.tree.heading("sheet_name", text="シート名")
        self.tree.heading("cell_pos", text="セル位置")
        self.tree.heading("error_type", text="エラー区分")
        self.tree.heading("detail", text="エラー詳細内容")

        # カラム幅調整
        self.tree.column("file_path", width=200, anchor="w")
        self.tree.column("sheet_name", width=100, anchor="center")
        self.tree.column("cell_pos", width=80, anchor="center")
        self.tree.column("error_type", width=130, anchor="center")
        self.tree.column("detail", width=400, anchor="w")

        # ダブルクリックイベント（詳細表示）
        self.tree.bind("<Double-1>", self._show_detail_popup)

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
        popup.geometry("500x440")
        popup.resizable(False, False)
        popup.transient(self.root)
        popup.grab_set()
        popup.configure(bg="#f3f4f6")

        # タイトルラベル
        title_lbl = tk.Label(
            popup,
            text="🛠️ チェック項目の選択",
            font=("Yu Gothic UI", 12, "bold"),
            bg="#f3f4f6",
            fg="#1f2937",
            anchor="w"
        )
        title_lbl.pack(fill=tk.X, padx=20, pady=(15, 5))

        desc_lbl = tk.Label(
            popup,
            text="自動チェックを行う検証項目を選択してください。不要なチェックをオフにすることで、処理の高速化や特定のエラー検出を省略できます。",
            font=("Yu Gothic UI", 9),
            bg="#f3f4f6",
            fg="#4b5563",
            justify=tk.LEFT,
            wraplength=460,
            anchor="w"
        )
        desc_lbl.pack(fill=tk.X, padx=20, pady=(0, 15))

        # 設定オプション配置用のフレーム
        opts_frame = ttk.LabelFrame(popup, text=" 検証項目リスト ", padding=15)
        opts_frame.pack(fill=tk.BOTH, expand=True, padx=20, pady=5)

        # 各種チェックボックス (エラー区分名に整合させている)
        chk1 = ttk.Checkbutton(opts_frame, text="氏名・日付等スマートスキャンチェック (氏名/日付の記入漏れ、日付形式など)", variable=self.cfg_check_smart_scan)
        chk1.pack(anchor="w", pady=4)

        chk2 = ttk.Checkbutton(opts_frame, text="管理No未入力チェック (作業実績があるが管理Noが無い場合)", variable=self.cfg_check_mng_no)
        chk2.pack(anchor="w", pady=4)

        chk3 = ttk.Checkbutton(opts_frame, text="コード未入力チェック (管理No設定時、型枠・作業コードが未入力の場合)", variable=self.cfg_check_code_integrity)
        chk3.pack(anchor="w", pady=4)

        chk4 = ttk.Checkbutton(opts_frame, text="数値フォーマットチェック (必須入力エリア内の空白、数値以外を検出)", variable=self.cfg_check_numeric_format)
        chk4.pack(anchor="w", pady=4)

        # 時間単位（倍数指定対応）用のフレーム
        time_frame = ttk.Frame(opts_frame)
        time_frame.pack(anchor="w", pady=4, fill=tk.X)
        
        chk5 = ttk.Checkbutton(time_frame, text="勤務時間単位チェック (端数時間の入力エラーを検出)  倍数(分):", variable=self.cfg_check_time_multiples)
        chk5.pack(side=tk.LEFT)
        
        time_entry = ttk.Entry(time_frame, textvariable=self.cfg_time_multiple_val, width=5, font=("Yu Gothic UI", 10))
        time_entry.pack(side=tk.LEFT, padx=5)

        chk6 = ttk.Checkbutton(opts_frame, text="基準テンプレート不整合チェック (固定文字列や数式セルの書き換えを検出)", variable=self.cfg_check_template_compare)
        chk6.pack(anchor="w", pady=4)

        # フッターボタン
        btn_frame = ttk.Frame(popup, padding=(0, 15, 0, 15))
        btn_frame.pack(side=tk.BOTTOM, fill=tk.X)

        def save_and_close():
            # 倍数設定値のバリデーション
            val = self.cfg_time_multiple_val.get().strip()
            try:
                val_int = int(val)
                if val_int <= 0:
                    raise ValueError
            except ValueError:
                messagebox.showerror("エラー", "勤務時間単位チェックの倍数は、1以上の整数で入力してください。")
                return

            self._save_config()
            messagebox.showinfo("保存完了", "チェック項目の設定を「CheckDailyReportsSettings」フォルダ内に保存しました。")
            popup.destroy()

        save_btn = ttk.Button(btn_frame, text="設定を保存して閉じる", width=22, command=save_and_close)
        save_btn.pack(side=tk.LEFT, expand=True, padx=(20, 5))

        cancel_btn = ttk.Button(btn_frame, text="キャンセル", width=12, command=popup.destroy)
        cancel_btn.pack(side=tk.LEFT, expand=True, padx=(5, 20))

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
        except:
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
                        if d and os.path.exists(d):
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
            elif self.auto_today_ym_var.get():
                # 初回起動時(設定ファイル未作成時)もデフォルトONに従って現在の年月を設定
                self._set_filename_filter_today_ym()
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
                "time_multiple_val": self.cfg_time_multiple_val.get()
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

        self.is_processing = True
        self.cancel_requested = False
        self.start_btn.config(state=tk.DISABLED, bg="#9ca3af")
        self.stop_btn.config(state=tk.NORMAL, bg=self.accent_color)
        self.settings_btn.config(state=tk.DISABLED)
        self.progress_bar["value"] = 0
        self.status_label.config(text="チェックを準備中...")
        
        # リストとフィルターの初期化
        for item in self.tree.get_children():
            self.tree.delete(item)
        self.all_error_data = []
        self.detected_error_types = set(["すべて"])
        self.filter_type_combobox.config(values=["すべて"])
        self.filter_type_var.set("すべて")
        self.filter_keyword_var.set("")

        # スレッド起動前にメインスレッド側でフィルター文字列を取得
        filename_filter_raw = self.filename_filter_var.get().strip()

        # スレッド起動 (展開されたリストとテンプレートパス・ファイル名フィルターを渡す)
        thread = threading.Thread(
            target=self._run_checker,
            args=(targets, start_row_val, end_row_val, cols_info, temp_file_path, filename_filter_raw),
            daemon=True
        )
        thread.start()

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

    def _load_template_data(self, temp_file_path):
        """基準テンプレートExcelファイルの全内容（数式は数式文字列のまま）をメモリに読み込んで保持する"""
        self.template_cache = {}
        ext = os.path.splitext(temp_file_path)[1].lower()
        if ext not in (".xlsx", ".xlsm"):
            return False, "基準テンプレートファイルは .xlsx または .xlsm 形式を指定してください。"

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
                self.template_cache[sheet_name] = []
                for row in sheet.iter_rows(values_only=True):
                    row_data = [self._get_clean_value(cell) for cell in row]
                    self.template_cache[sheet_name].append(row_data)
            return True, ""
        except FileReadCancelledError:
            return False, "__CANCELLED__"
        except FileReadTimeoutError:
            return False, "基準テンプレートファイルの読み込みがタイムアウトしました。他のユーザーがファイルを開いているか、同期処理中の可能性があります。"
        except PermissionError as e:
            return False, f"基準テンプレートファイルにアクセスできませんでした。他のユーザーが開いている可能性があります。\n(詳細: {str(e)})"
        except Exception as e:
            print(f"Template load error: {e}")
            return False, f"基準テンプレートファイルの読み込みに失敗しました。xlsx/xlsm形式であることを確認してください。\n(詳細: {str(e)})"
        finally:
            if wb is not None:
                try:
                    wb.close()
                except Exception:
                    pass

    def _run_checker(self, targets, start_row_val, end_row_val, cols_info, temp_file_path="", filename_filter_raw=""):
        # 基準テンプレートの読み込み (バックグラウンドスレッドで安全に実施)
        if temp_file_path and self.cfg_check_template_compare.get():
            self.root.after(0, self._update_progress, 0, "基準テンプレートファイルを解析中...")
            ok, err_msg = self._load_template_data(temp_file_path)
            if not ok:
                if err_msg == "__CANCELLED__" or self.cancel_requested:
                    self.root.after(0, self._finish_checker, 0, "チェックを中止しました。")
                else:
                    self.root.after(0, self._finish_checker_with_error, err_msg)
                return

        self.root.after(0, self._update_progress, 0, "対象フォルダ内のExcelファイルを検索中...")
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
            self.root.after(0, self._finish_checker, 0, "チェックを中止しました。")
            return

        # ファイル重複を排除
        files_to_check = list(dict.fromkeys(files_to_check))

        total_files = len(files_to_check)
        if total_files == 0:
            if filter_keywords:
                empty_msg = f"ファイル名フィルター「{filename_filter_raw}」に一致するExcelファイル(xlsx/xlsm)が見つかりませんでした。"
            else:
                empty_msg = "対象のExcelファイル(xlsx/xlsm)が見つかりませんでした。"
            self.root.after(0, self._finish_checker, 0, empty_msg)
            return

        errors_found = 0
        skipped_files = 0
        for i, filepath in enumerate(files_to_check):
            if self.cancel_requested:
                break

            # 進捗更新表示用の相対パス (一致する親フォルダの相対パスを取得)
            relative_name = os.path.basename(filepath)
            for t in targets:
                if filepath.startswith(t):
                    relative_name = os.path.relpath(filepath, t)
                    break

            progress_percent = int(((i + 1) / total_files) * 100)
            self.root.after(
                0, 
                self._update_progress, 
                progress_percent, 
                f"検証中 ({i+1}/{total_files}): {relative_name}"
            )

            # チェック実施
            errors = self._check_excel_file(filepath, start_row_val, end_row_val, cols_info)
            if self.cancel_requested:
                break
            if errors:
                if any(err.get("type") == "読込スキップ" for err in errors):
                    skipped_files += 1
                errors_found += len(errors)
                self.root.after(0, self._add_errors_to_list, filepath, errors)

        if self.cancel_requested:
            msg = "チェックを中止しました。"
        elif skipped_files > 0:
            msg = (
                f"チェック完了。全 {total_files} ファイル中 {errors_found} 件のエラーを検出しました"
                f"（うち {skipped_files} ファイルは他ユーザー使用中またはタイムアウトのためスキップ）。"
            )
        else:
            msg = f"チェック完了。全 {total_files} ファイル中 {errors_found} 件のエラーを検出しました。"
        self.root.after(0, self._finish_checker, errors_found, msg)

    def _update_progress(self, percent, text):
        self.progress_bar["value"] = percent
        self.status_label.config(text=text)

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
        """Treeviewへ行データを挿入し、偶数・奇数のストライプ模様を割り当てる"""
        current_count = len(self.tree.get_children())
        tag_stripe = "even" if current_count % 2 == 0 else "odd"
        self.tree.insert("", tk.END, values=(
            item["basename"],
            item["sheet"],
            item["cell"],
            item["type"],
            item["detail"]
        ), tags=(item["filepath"], tag_stripe))

    def _on_filter_changed(self, event=None):
        """フィルターが変更された際にTreeviewをクリアして再描画する"""
        for item in self.tree.get_children():
            self.tree.delete(item)

        for item in self.all_error_data:
            if self._match_filter(item):
                self._insert_to_tree(item)

    def _clear_filter(self):
        """すべてのフィルターをリセットして全件表示に戻す"""
        self.filter_type_var.set("すべて")
        self.filter_keyword_var.set("")
        self._on_filter_changed()

    def _finish_checker(self, errors_found, message):
        self.is_processing = False
        self.progress_bar["value"] = 100 if not self.cancel_requested else 0
        self.status_label.config(text=message)
        self.start_btn.config(state=tk.NORMAL, bg=self.primary_color)
        self.stop_btn.config(state=tk.DISABLED, bg="#9ca3af")
        self.settings_btn.config(state=tk.NORMAL)
        
        if self.cancel_requested:
            messagebox.showinfo("中止", "処理を中断しました。")
        elif errors_found > 0:
            messagebox.showwarning("チェック完了", f"入力ミスまたは読込エラーが {errors_found} 件検出されました。リストを確認してください。")
        else:
            messagebox.showinfo("チェック完了", "入力ミスは検出されませんでした。")

    def _finish_checker_with_error(self, error_message):
        self.is_processing = False
        self.progress_bar["value"] = 0
        self.status_label.config(text="エラーによりチェックを中断しました。")
        self.start_btn.config(state=tk.NORMAL, bg=self.primary_color)
        self.stop_btn.config(state=tk.DISABLED, bg="#9ca3af")
        self.settings_btn.config(state=tk.NORMAL)
        messagebox.showerror("エラー", error_message)

    def _show_detail_popup(self, event):
        selected_item = self.tree.selection()
        if not selected_item:
            return
        
        values = self.tree.item(selected_item[0], "values")
        if len(values) < 5:
            return
            
        popup = tk.Toplevel(self.root)
        popup.title("エラー詳細情報")
        popup.geometry("550x350")
        popup.transient(self.root)
        popup.grab_set()

        frm = ttk.Frame(popup, padding=15)
        frm.pack(fill=tk.BOTH, expand=True)

        labels = [
            ("ファイル名:", values[0]),
            ("シート名:", values[1]),
            ("セル位置:", values[2]),
            ("エラー種別:", values[3])
        ]

        for i, (lbl, val) in enumerate(labels):
            tk.Label(frm, text=lbl, font=("Yu Gothic UI", 10, "bold"), anchor="w").grid(row=i, column=0, sticky="nw", pady=5)
            tk.Label(frm, text=val, font=("Yu Gothic UI", 10), justify="left", anchor="w", wraplength=400).grid(row=i, column=1, sticky="nw", pady=5, padx=10)

        tk.Label(frm, text="詳細説明:", font=("Yu Gothic UI", 10, "bold"), anchor="w").grid(row=4, column=0, sticky="nw", pady=5)
        
        detail_txt = tk.Text(frm, font=("Yu Gothic UI", 10), height=6, wrap=tk.WORD, bg="#f9fafb", relief=tk.SOLID, bd=1)
        detail_txt.insert(tk.END, values[4])
        detail_txt.config(state=tk.DISABLED)
        detail_txt.grid(row=4, column=1, sticky="nsew", pady=5, padx=10)

        frm.rowconfigure(4, weight=1)
        frm.columnconfigure(1, weight=1)

        close_btn = ttk.Button(frm, text="閉じる", command=popup.destroy)
        close_btn.grid(row=5, column=0, columnspan=2, pady=(15, 0))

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
            # Excelをバックグラウンドで起動
            excel = win32com.client.Dispatch("Excel.Application")
            excel.Visible = False
            excel.DisplayAlerts = False
            
            wb = excel.Workbooks.Add()
            ws = wb.Sheets(1)
            ws.Name = "エラーチェック結果"
            
            # ヘッダー書き込み
            headers = ["ファイル名 / パス", "シート名", "セル位置", "エラー区分", "エラー詳細内容"]
            for col, header in enumerate(headers, 1):
                ws.Cells(1, col).Value = header
                
            # データ書き込み
            for row, item_id in enumerate(items, 2):
                values = self.tree.item(item_id, "values")
                for col, val in enumerate(values, 1):
                    ws.Cells(row, col).Value = str(val)
                    
            # 書式設定（罫線とレイアウト）
            used_range = ws.UsedRange
            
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
            except:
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
    def _check_excel_file(self, filepath, start_row_val, end_row_val, cols_info):
        errors = []
        ext = os.path.splitext(filepath)[1].lower()

        try:
            if ext in (".xlsx", ".xlsm"):
                errors.extend(self._parse_xlsx_xlsm(filepath, start_row_val, end_row_val, cols_info))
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

    def _parse_xlsx_xlsm(self, filepath, start_row_val, end_row_val, cols_info):
        errors = []
        # ネットワーク／クラウドドライブ上のファイルを直接開き続けず、タイムアウト付きでメモリへ一括読み込みする
        file_bytes = self._read_file_bytes_with_timeout(filepath)

        wb = None
        wb_formula = None
        try:
            # 日報ロジックチェックは data_only=True で実施
            wb = openpyxl.load_workbook(io.BytesIO(file_bytes), read_only=True, data_only=True)

            # 基準テンプレート比較が必要なシートがある場合は、メモリ上の同じバイト列から1回だけ数式用ブックを開く
            need_template_compare = (
                self.cfg_check_template_compare.get()
                and bool(self.template_cache)
                and any(
                    self._should_check_sheet(s) and s in self.template_cache
                    for s in wb.sheetnames
                )
            )
            if need_template_compare:
                wb_formula = openpyxl.load_workbook(io.BytesIO(file_bytes), read_only=True, data_only=False)

            for sheet_name in wb.sheetnames:
                if self.cancel_requested:
                    break

                sheet = wb[sheet_name]
                
                if sheet.max_row is None or sheet.max_row == 0:
                    continue
                    
                if not self._should_check_sheet(sheet_name):
                    continue

                # 1. 氏名・日付等のスマートスキャンチェック
                if self.cfg_check_smart_scan.get():
                    self._scan_sheet_data_xlsx(sheet, sheet_name, errors)

                # 2. & 3. 管理No・コードの未入力整合性検証
                if self.cfg_check_mng_no.get() or self.cfg_check_code_integrity.get():
                    self._check_code_integrity_xlsx(sheet, sheet_name, errors, start_row_val, end_row_val, cols_info)

                # 5. 時間単位チェック (倍数可変)
                if self.cfg_check_time_multiples.get():
                    self._check_time_multiples_xlsx(sheet, sheet_name, errors)

                # 4. 数値フォーマットチェック (空白か数値以外の検証)
                if self.cfg_check_numeric_format.get():
                    self._check_numeric_format_xlsx(sheet, sheet_name, errors, start_row_val, end_row_val, cols_info)
                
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
    def _check_numeric_format_xlsx(self, sheet, sheet_name, errors, start_row_val, end_row_val, cols_info):
        start_row = start_row_val
        end_row_limit = end_row_val if end_row_val is not None else sheet.max_row
        
        mng_idx = cols_info['mng']
        kat_idx = cols_info['kat']
        sag_idx = cols_info['sag']
        
        # M(12) 〜 AQ(42)  ※0-indexed
        m_to_aq_indices = list(range(12, 43))
        
        # チェック対象の列インデックス of セット
        check_col_indices = set([mng_idx, kat_idx, sag_idx] + m_to_aq_indices)
        check_col_indices = {c for c in check_col_indices if c >= 0}
        
        if not check_col_indices:
            return
            
        max_col_idx = max(check_col_indices)
        
        for r_idx, row in enumerate(sheet.iter_rows(min_row=start_row, max_row=end_row_limit, max_col=max_col_idx+1, values_only=True), start=start_row):
            for c_idx in check_col_indices:
                if c_idx < len(row):
                    val = row[c_idx]
                    val_str = self._get_clean_value(val)
                    if val_str == "" or val_str.lower() == "none":
                        continue
                    
                    try:
                        float(val_str)
                    except ValueError:
                        col_letter = openpyxl.utils.get_column_letter(c_idx + 1)
                        cell_pos = f"{col_letter}{r_idx}"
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
        temp_data = self.template_cache[sheet_name]
        
        if sheet_name not in wb_formula.sheetnames:
            return
        sheet_formula = wb_formula[sheet_name]
        rows_formula = list(sheet_formula.iter_rows(values_only=True))
        
        nrows = len(rows_formula)
        
        for r_idx in range(min(nrows, len(temp_data))):
            row_target = rows_formula[r_idx]
            row_temp = temp_data[r_idx]
            for c_idx in range(min(len(row_target), len(row_temp))):
                if self._is_input_cell(r_idx, c_idx, start_row_val, end_row_val, cols_info):
                    continue
                    
                val_target = self._get_clean_value(row_target[c_idx])
                val_temp = row_temp[c_idx]
                
                # 数式（=LOOKUP(...)）または固定値を比較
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
    def _check_time_multiples_xlsx(self, sheet, sheet_name, errors):
        # ユーザー設定の倍数をパース
        try:
            multiple = int(self.cfg_time_multiple_val.get().strip())
            if multiple <= 0:
                multiple = 60
        except ValueError:
            multiple = 60

        # 6行目と7行目をチェック
        for r_idx in [6, 7]:
            # M(13)からAR(44)のセル値を取得。openpyxlは1始まり。
            row_cells = list(sheet.iter_rows(min_row=r_idx, max_row=r_idx, min_col=13, max_col=44, values_only=True))
            if not row_cells or len(row_cells) == 0:
                continue
            
            row_values = row_cells[0]
            for idx, val in enumerate(row_values):
                col_idx = 13 + idx
                cell_pos = f"{openpyxl.utils.get_column_letter(col_idx)}{r_idx}"
                
                val_str = self._get_clean_value(val)
                if val_str == "" or val_str.lower() == "none":
                    continue
                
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
    def _check_code_integrity_xlsx(self, sheet, sheet_name, errors, start_row_val, end_row_val, cols_info):
        # 必要な範囲のみをロードするよう変更（高速化と範囲の正確化）
        start_row = start_row_val
        end_row_limit = end_row_val if end_row_val is not None else sheet.max_row
        
        mng_idx = cols_info['mng']
        kat_idx = cols_info['kat']
        sag_idx = cols_info['sag']
        tot_idx = cols_info['tot']

        # 最大インデックスの計算
        # C〜H列(インデックス2〜7)もチェックするため、max_col_idxが7以上になるように保証する
        max_col_idx = max(mng_idx, kat_idx, sag_idx, tot_idx, 7)
        if max_col_idx < 0:
            return # 列が指定されていない場合はスキップ

        for r_idx, row in enumerate(sheet.iter_rows(min_row=start_row, max_row=end_row_limit, max_col=max_col_idx+1, values_only=True), start=start_row):
            mng_val = ""
            if 0 <= mng_idx < len(row):
                mng_val = self._get_clean_value(row[mng_idx])
                
            is_valid_mng = False
            if mng_val and mng_val != "None" and mng_val != "":
                if mng_val.isdigit():
                    val_num = int(mng_val)
                    if not (40000 <= val_num <= 50000):
                        is_valid_mng = True
                elif len(mng_val) >= 4:
                    is_valid_mng = True
                            
            # 合計値（実績）の算出（固定された指定列の値のみを見る）
            total_num = 0.0
            if 0 <= tot_idx < len(row):
                total_val = self._get_clean_value(row[tot_idx])
                try:
                    total_num = float(total_val)
                except ValueError:
                    pass
                        
            kat_val = ""
            if 0 <= kat_idx < len(row):
                kat_val = self._get_clean_value(row[kat_idx])
                    
            text_sag_val = ""
            if 0 <= sag_idx < len(row):
                text_sag_val = self._get_clean_value(row[sag_idx])
                    
            is_kat_empty = (kat_val == "" or kat_val == "None" or kat_val == "0")
            is_sag_empty = (text_sag_val == "" or text_sag_val == "None" or text_sag_val == "0")

            # C〜H列 (インデックス 2〜7) の空白以外チェック
            c_to_h_has_value = False
            for c_idx in range(2, 8):
                if c_idx < len(row):
                    val_str = self._get_clean_value(row[c_idx])
                    if val_str != "" and val_str.lower() != "none":
                        c_to_h_has_value = True
                        break

            # 新規要件: C,D,E,F,G,Hが空白以外で、B,I,Kが空白の場合にエラー (コード整合性チェックの一部)
            if self.cfg_check_code_integrity.get() and c_to_h_has_value and not is_valid_mng and is_kat_empty and is_sag_empty:
                col_letter = openpyxl.utils.get_column_letter(mng_idx + 1) if mng_idx >= 0 else "?"
                cell_pos_str = f"{col_letter}{r_idx}"
                errors.append({
                    "sheet": sheet_name,
                    "cell": cell_pos_str,
                    "type": "コード未入力チェック",
                    "detail": f"{r_idx}行目のC〜H列に記述がありますが、管理No(B)、型枠コード(I)、作業コード(K)がすべて未入力です。"
                })
                continue # 既存のエラーと重複しないようスキップ

            # 2. 管理No未入力チェックが有効な場合
            if self.cfg_check_mng_no.get() and not is_valid_mng and total_num > 0:
                col_letter = openpyxl.utils.get_column_letter(mng_idx + 1) if mng_idx >= 0 else "?"
                cell_pos_str = f"{col_letter}{r_idx}"
                errors.append({
                    "sheet": sheet_name,
                    "cell": cell_pos_str,
                    "type": "管理No未入力チェック",
                    "detail": f"作業実績（合計 {total_num}）が入力されていますが、管理Noが未入力です。"
                })

            # 3. コード未入力チェックが有効な場合
            elif self.cfg_check_code_integrity.get() and is_valid_mng:
                # 型枠コード、あるいは作業コードの「両方とも」が未入力の場合にエラーとする
                if is_kat_empty and is_sag_empty:
                    col_letter = openpyxl.utils.get_column_letter(mng_idx + 1) if mng_idx >= 0 else "?"
                    cell_pos_str = f"{col_letter}{r_idx}"
                    errors.append({
                        "sheet": sheet_name,
                        "cell": cell_pos_str,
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

    def _scan_sheet_data_xlsx(self, sheet, sheet_name, errors):
        # read_only シートに対する sheet.cell() の繰り返し呼び出し(毎回XML再パースによるフリーズ)を
        # 防ぐため、必要範囲を一度だけメモリへ展開してから走査する
        sheet_rows = list(sheet.iter_rows(max_row=250, max_col=50, values_only=True))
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
                    if isinstance(val, (datetime, tk.Variable)):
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