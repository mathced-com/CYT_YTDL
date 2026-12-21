import tkinter as tk
from tkinter import ttk, filedialog, messagebox, simpledialog
import yt_dlp
import threading
import os
import sys
import re
import time
import urllib.request
import io
import json
import subprocess
import zipfile
import shutil
import ssl
import ctypes
import math

ssl._create_default_https_context = ssl._create_unverified_context
APP_VERSION = "2.4.7"
GITHUB_REPO = "mathced-com/CYT_YTDL"

# ===========================================================================
# 簡體轉繁體 (OpenCC 繁體臺灣標準 s2tw)
# ===========================================================================
try:
    import opencc
    _cc_s2tw = opencc.OpenCC('s2tw')
    def to_traditional(text):
        if not text:
            return ""
        return _cc_s2tw.convert(str(text))
except Exception:
    def to_traditional(text):
        return str(text) if text else ""

# ===========================================================================
# 全域 FFmpeg 與 FFprobe 絕對路徑自適應解析
# ===========================================================================
_app_dir = os.path.dirname(sys.executable) if getattr(sys, 'frozen', False) else os.path.dirname(os.path.abspath(__file__))
ffmpeg_path = os.path.join(_app_dir, "ffmpeg.exe")
ffprobe_path = os.path.join(_app_dir, "ffprobe.exe")

if not os.path.exists(ffmpeg_path):
    ffmpeg_path = "ffmpeg"
if not os.path.exists(ffprobe_path):
    ffprobe_path = "ffprobe"



# ===========================================================================
# 使用者回饋系統的 Google Apps Script 後台網址
# 若未來有更換新的後台 URL，請直接在此處進行替換即可！
# ===========================================================================
FEEDBACK_API_URL = "https://script.google.com/macros/s/AKfycbztgKmePvfpuWwvNgKMJK_uRyUvanOpG0TkHpCwTGyDHn1k2SyGDNNnRJFEYmFmmOLA/exec"


try:
    from PIL import Image, ImageTk
    HAS_PIL = True
except ImportError:
    HAS_PIL = False

# 移除 os.chdir 以免鎖定暫存資料夾
# 後續路徑皆改用 self.app_dir 等絕對路徑管理

class ScrollableFrame(ttk.Frame):
    def __init__(self, container, *args, **kwargs):
        super().__init__(container, *args, **kwargs)
        self.canvas = tk.Canvas(self, highlightthickness=0)
        self.scrollbar = ttk.Scrollbar(self, orient="vertical", command=self.canvas.yview)
        self.scrollable_frame = ttk.Frame(self.canvas)

        self.scrollable_frame.bind(
            "<Configure>",
            lambda e: self.canvas.configure(
                scrollregion=self.canvas.bbox("all")
            )
        )

        self.canvas_window = self.canvas.create_window((0, 0), window=self.scrollable_frame, anchor="nw")
        self.canvas.configure(yscrollcommand=self.scrollbar.set)

        self.canvas.pack(side="left", fill="both", expand=True)
        self.scrollbar.pack(side="right", fill="y")
        
        # 讓內部 frame 寬度填滿 canvas，以便靠右排版正常運作
        self.canvas.bind(
            "<Configure>",
            lambda e: self.canvas.itemconfig(self.canvas_window, width=e.width)
        )
        
        self.canvas.bind_all("<MouseWheel>", self._on_mousewheel)

    def _on_mousewheel(self, event):
        self.canvas.yview_scroll(int(-1*(event.delta/120)), "units")

class CancelLogger:
    def __init__(self, gui):
        self.gui = gui
    def debug(self, msg):
        if not getattr(self.gui, 'is_analyzing', False):
            raise ValueError("USER_CANCELLED")
    def info(self, msg):
        if not getattr(self.gui, 'is_analyzing', False):
            raise ValueError("USER_CANCELLED")
    def warning(self, msg):
        if not getattr(self.gui, 'is_analyzing', False):
            raise ValueError("USER_CANCELLED")
    def error(self, msg):
        if not getattr(self.gui, 'is_analyzing', False):
            raise ValueError("USER_CANCELLED")

class YouTubeDownloaderGUI:
    def __init__(self, root):
        self.root = root
        self.root.title(f"CYT_網路影音下載器 v{APP_VERSION}")
        self.root.geometry("850x730")
        self.root.resizable(False, False)
        
        self.app_dir = os.path.dirname(sys.executable) if getattr(sys, 'frozen', False) else os.path.dirname(os.path.abspath(__file__))
        
        try:
            self.root.iconbitmap(self.resource_path("icon.ico"))
        except Exception:
            pass
            
        # 清理更新時遺留的舊版檔案
        for f in os.listdir(self.app_dir):
            if f.endswith('.old'):
                try:
                    os.remove(os.path.join(self.app_dir, f))
                except Exception:
                    pass
        
        default_dl_dir = os.path.join(self.app_dir, "download")
        os.makedirs(default_dl_dir, exist_ok=True)
        self.download_path = tk.StringVar(value=default_dl_dir)
        self.format_choice = tk.StringVar(value="mp4")
        self.quality_choice = tk.StringVar()
        
        self.video_info = None
        self.is_playlist = False
        
        self.playlist_all_vars = []
        self.playlist_all_entries = []
        self.playlist_current_page = 0
        
        # 章節分割相關
        self.current_chapters = []
        self.split_by_chapters = tk.BooleanVar(value=False)
        self._downloaded_filepath = None  # 追蹤最後下載的完整檔案路徑
        
        # 字幕相關
        self.download_subtitles = tk.BooleanVar(value=False)
        self.selected_sub_lang = tk.StringVar(value="")
        self.current_subtitles_map = {}  # 顯示名稱 -> (語言代碼, 是否為自動字幕)
        
        # 自訂檔名與簡繁轉換相關
        self.custom_filename_var = tk.StringVar(value="")
        self.raw_parsed_title = ""
        self.append_video_id = tk.BooleanVar(value=False)
        
        # 載入持久化配置
        self.config_path = os.path.join(self.app_dir, "config.json")
        self.load_config()
        
        # 暫停與取消狀態標記
        self.is_paused = False
        self.is_cancelled = False
        self.is_analyzing = False
        self.playlist_status_labels = []
        
        self.create_widgets()
        self.update_quality_options()
        
        # 如果配置中有舊的品質設定，嘗試套用
        conf = self._get_config_data()
        if conf.get("quality_choice"):
            if conf["quality_choice"] in self.quality_combo['values']:
                self.quality_choice.set(conf["quality_choice"])

        self.check_ffmpeg_environment()
        
        if not HAS_PIL:
            messagebox.showwarning("缺少套件", "系統缺少 Pillow 套件，將無法顯示影片封面。")

        # 啟動 2 秒後自動背景靜默檢查更新
        self.root.after(2000, lambda: self.check_app_update(is_auto=True))

    def resource_path(self, relative_path):
        try:
            base_path = sys._MEIPASS
        except Exception:
            base_path = os.path.dirname(os.path.abspath(__file__))
        return os.path.join(base_path, relative_path)

    def load_config(self):
        default_dl_dir = os.path.join(self.app_dir, "download")
        data = self._get_config_data()
        
        # 讀取下載路徑，預設為主程式目錄下的 download 資料夾
        dl_path = data.get("download_path", default_dl_dir)
        
        # 智慧相容性與 fallback 檢查：
        # 1. 如果設定檔中的路徑含有歷史開發遺留路徑 (例如 YTDL_temp)
        # 2. 或者該路徑在當前電腦上並不存在 (例如以前儲存的特定外接碟磁碟機或特定目錄被刪除)
        # 則嘗試建立它；如果建立失敗 (如沒有該磁碟槽)，則強制 fallback 至預設的主程式 download 目錄。
        if "YTDL_temp" in dl_path or not os.path.exists(dl_path):
            try:
                os.makedirs(dl_path, exist_ok=True)
            except Exception:
                dl_path = default_dl_dir
        
        # 確保該資料夾最終 100% 存在於硬碟中，若沒有則自動生成
        try:
            os.makedirs(dl_path, exist_ok=True)
        except Exception:
            # 備用安全防線：降規至目前工作目錄下的 download
            dl_path = os.path.abspath("download")
            os.makedirs(dl_path, exist_ok=True)
            
        self.download_path = tk.StringVar(value=dl_path)
        self.format_choice = tk.StringVar(value=data.get("format_choice", "mp4"))
        self.quality_choice = tk.StringVar(value=data.get("quality_choice", ""))
        self.cookie_browser = tk.StringVar(value=data.get("cookie_browser", "無"))
        self.cookie_file_path = tk.StringVar(value=data.get("cookie_file_path", ""))
        self.threads_choice = tk.IntVar(value=data.get("threads_choice", 1))
        self.url_entry_var = tk.StringVar()
        self.url_entry_var.trace_add("write", self.on_url_change)

    def _get_config_data(self):
        if os.path.exists(self.config_path):
            try:
                with open(self.config_path, "r", encoding="utf-8") as f:
                    return json.load(f)
            except Exception:
                pass
        return {}

    def save_config(self, *args):
        data = {
            "download_path": self.download_path.get(),
            "format_choice": self.format_choice.get(),
            "quality_choice": self.quality_choice.get(),
            "cookie_browser": self.cookie_browser.get(),
            "cookie_file_path": self.cookie_file_path.get(),
            "threads_choice": self.threads_choice.get() if hasattr(self, 'threads_choice') else 1
        }
        try:
            with open(self.config_path, "w", encoding="utf-8") as f:
                json.dump(data, f, ensure_ascii=False, indent=4)
        except Exception:
            pass

    def _on_tab_changed(self, event):
        sel = self.notebook.select()
        if not sel: return
        text = self.notebook.tab(sel, "text")
        if "音樂編輯" in text:
            if hasattr(self, 'audio_editor'): self.audio_editor._refresh_list()
        elif "影片編輯" in text:
            if hasattr(self, 'video_editor'): self.video_editor._refresh_list()
        elif "轉檔" in text:
            if hasattr(self, 'converter'): self.converter._refresh_list()

    def create_widgets(self):
        # === 全局標題列 (在 Notebook 之上) ===
        header_frame = tk.Frame(self.root, bg="white")
        header_frame.pack(fill="x", pady=10)
        
        try:
            logo_img = Image.open(self.resource_path("icon.png"))
            logo_img = logo_img.resize((32, 32), Image.LANCZOS)
            self.logo_photo = ImageTk.PhotoImage(logo_img)
            tk.Label(header_frame, image=self.logo_photo, bg="white").pack(side="left", padx=(20, 10))
        except Exception:
            pass
            
        tk.Label(header_frame, text=f"CYT_網路影音下載器 v{APP_VERSION}", font=("Microsoft JhengHei", 18, "bold"), bg="white").pack(side="left")

        # 右側使用者回饋按鈕 (Flat UI, 暖橘色)
        self.feedback_btn = tk.Button(
            header_frame, 
            text="💡 使用者回饋", 
            command=self.open_feedback_dialog, 
            font=("Microsoft JhengHei", 10, "bold"), 
            bg="#FF9800", 
            fg="white", 
            relief="flat", 
            padx=10, 
            pady=3,
            cursor="hand2"
        )
        self.feedback_btn.pack(side="right", padx=(5, 20))

        # 右側使用說明按鈕 (Flat UI, 藍色)
        self.help_btn = tk.Button(
            header_frame, 
            text="📖 使用說明", 
            command=self.open_help_dialog, 
            font=("Microsoft JhengHei", 10, "bold"), 
            bg="#2196F3", 
            fg="white", 
            relief="flat", 
            padx=10, 
            pady=3,
            cursor="hand2"
        )
        self.help_btn.pack(side="right", padx=5)

        # 右側檢查主程式更新按鈕 (Flat UI, 扁平化深黃色)
        self.update_btn = tk.Button(
            header_frame,
            text="🔄 檢查主程式更新",
            command=self.check_app_update,
            font=("Microsoft JhengHei", 10, "bold"),
            bg="#FFB300",
            fg="white",
            relief="flat",
            padx=10,
            pady=3,
            cursor="hand2"
        )
        self.update_btn.pack(side="right", padx=5)

        # === 標簿頁 (Notebook) ===
        self.notebook = ttk.Notebook(self.root)
        self.notebook.pack(fill="both", expand=True, padx=10, pady=5)
        
        # Tab 1: YouTube 下載器
        tab_download = tk.Frame(self.notebook)
        self.notebook.add(tab_download, text="  ⬇️ 影音下載器  ")
        
        # Tab 2: 音樂編輯工具
        tab_audio_editor = tk.Frame(self.notebook)
        self.notebook.add(tab_audio_editor, text="  🎵 音樂編輯工具  ")
        self.audio_editor = AudioEditorTab(tab_audio_editor, self.download_path)
        
        # Tab 3: 影片編輯工具
        tab_video_editor = tk.Frame(self.notebook)
        self.notebook.add(tab_video_editor, text="  🎬 影片編輯工具  ")
        self.video_editor = VideoEditorTab(tab_video_editor, self.download_path)
        
        # Tab 4: 影音轉檔器
        tab_converter = tk.Frame(self.notebook)
        self.notebook.add(tab_converter, text="  🔄 影音轉檔器  ")
        self.converter = VideoConverterTab(tab_converter, self.download_path)
        
        self.notebook.bind("<<NotebookTabChanged>>", self._on_tab_changed)

        # === 以下為 Tab 1 (下載器) 的 UI ===
        parent = tab_download
        
        url_frame = tk.Frame(parent)
        url_frame.pack(fill="x", padx=15, pady=5)
        tk.Label(url_frame, text="網址：", font=("Microsoft JhengHei", 12)).pack(side="left")
        
        self.url_entry = tk.Entry(url_frame, width=35, font=("Microsoft JhengHei", 10))
        self.url_entry.pack(side="left", padx=5, fill="x", expand=True)
        
        # 按鈕順序：貼上、清除、解析
        tk.Button(url_frame, text="貼上", command=self.paste_url, font=("Microsoft JhengHei", 10), bg="#FFEB3B").pack(side="left", padx=2)
        
        self.clear_btn = tk.Button(url_frame, text="清除網址", command=self.clear_url, font=("Microsoft JhengHei", 10))
        self.clear_btn.pack(side="left", padx=2)

        self.analyze_btn = tk.Button(url_frame, text="解析網址", command=self.start_analyze, bg="#2196F3", fg="white", font=("Microsoft JhengHei", 10, "bold"))
        self.analyze_btn.pack(side="left", padx=2)
        
        # 步驟提示
        hint_text = "執行步驟：\n一、貼上影音來源網址\n二、點擊「解析網址」\n三、點擊「開始下載」"
        hint_label = tk.Label(url_frame, text=hint_text, fg="#E91E63", font=("Microsoft JhengHei", 9, "bold"), justify="left")
        hint_label.pack(side="left", padx=5)
        
        # 先建立底部框架並鎖定在視窗最下方，保證不被清單擠出畫面
        bottom_frame = tk.Frame(parent)
        bottom_frame.pack(side="bottom", fill="x", pady=5)
        
        self.info_frame = tk.LabelFrame(parent, text="影片預覽 / 播放清單", font=("Microsoft JhengHei", 10))
        self.info_frame.pack(fill="both", expand=True, padx=15, pady=5)
        
        self.title_label = tk.Label(self.info_frame, text="請輸入網址並點選「解析網址」", fg="gray", wraplength=680, justify="left")
        self.title_label.pack(pady=5, padx=10)
        
        self.select_btn_frame = tk.Frame(self.info_frame)
        self.select_all_btn = tk.Button(self.select_btn_frame, text="全部勾選", command=self.select_all, font=("Microsoft JhengHei", 10), bg="#4CAF50", fg="white")
        self.select_all_btn.pack(side="left", padx=5)
        
        self.deselect_all_btn = tk.Button(self.select_btn_frame, text="取消全選", command=self.deselect_all, font=("Microsoft JhengHei", 10))
        self.deselect_all_btn.pack(side="left", padx=5)
        
        # 本頁全選與本頁取消按鈕，預先建立但不 pack，由 show_playlist 動態決定是否 pack
        self.select_page_btn = tk.Button(self.select_btn_frame, text="本頁全部勾選", command=self.select_page, font=("Microsoft JhengHei", 10), bg="#2196F3", fg="white")
        self.deselect_page_btn = tk.Button(self.select_btn_frame, text="本頁全部取消", command=self.deselect_page, font=("Microsoft JhengHei", 10))
        
        # 分頁控制
        self.prev_btn = tk.Button(self.select_btn_frame, text="◀ 上一頁", command=self.prev_page, font=("Microsoft JhengHei", 9))
        self.prev_btn.pack(side="left", padx=10)
        self.page_label = tk.Label(self.select_btn_frame, text="第 1 / 1 頁", font=("Microsoft JhengHei", 9, "bold"))
        self.page_label.pack(side="left")
        self.next_btn = tk.Button(self.select_btn_frame, text="下一頁 ▶", command=self.next_page, font=("Microsoft JhengHei", 9))
        self.next_btn.pack(side="left", padx=10)
 
        self.selection_label = tk.Label(self.select_btn_frame, text="已勾選: 0 / 0", font=("Microsoft JhengHei", 10, "bold"), fg="#E91E63")

        self.selection_label = tk.Label(self.select_btn_frame, text="已勾選: 0 / 0", font=("Microsoft JhengHei", 10, "bold"), fg="#E91E63")
        self.selection_label.pack(side="left", padx=15)
        
        self.select_btn_frame.pack(pady=3)
        self.select_btn_frame.pack_forget()
        
        self.list_frame = ScrollableFrame(self.info_frame)
        
        format_frame = tk.Frame(bottom_frame)
        format_frame.pack(fill="x", padx=15, pady=3)
        tk.Label(format_frame, text="格式：", font=("Microsoft JhengHei", 12)).pack(side="left")
        tk.Radiobutton(format_frame, text="MP4", variable=self.format_choice, value="mp4", command=self.on_format_change).pack(side="left", padx=2)
        tk.Radiobutton(format_frame, text="MKV", variable=self.format_choice, value="mkv", command=self.on_format_change).pack(side="left", padx=2)
        tk.Radiobutton(format_frame, text="MP3", variable=self.format_choice, value="mp3", command=self.on_format_change).pack(side="left", padx=2)
        tk.Radiobutton(format_frame, text="WAV", variable=self.format_choice, value="wav", command=self.on_format_change).pack(side="left", padx=2)
        
        tk.Label(format_frame, text="   品質：", font=("Microsoft JhengHei", 12)).pack(side="left")
        self.quality_combo = ttk.Combobox(format_frame, textvariable=self.quality_choice, state="readonly", width=18)
        self.quality_combo.pack(side="left", padx=5)
        self.quality_combo.bind("<<ComboboxSelected>>", self.save_config)

        tk.Label(format_frame, text="   同時下載數：", font=("Microsoft JhengHei", 10)).pack(side="left")
        self.threads_combo = ttk.Combobox(format_frame, textvariable=self.threads_choice, state="readonly", width=5)
        self.threads_combo['values'] = [1, 2, 3, 4, 5]
        self.threads_combo.pack(side="left", padx=5)
        self.threads_combo.bind("<<ComboboxSelected>>", self.save_config)
        
        path_frame = tk.Frame(bottom_frame)
        path_frame.pack(fill="x", padx=15, pady=3)
        tk.Label(path_frame, text="儲存：", font=("Microsoft JhengHei", 12)).pack(side="left")
        self.path_entry = tk.Entry(path_frame, textvariable=self.download_path, width=40, state="readonly", font=("Microsoft JhengHei", 10))
        self.path_entry.pack(side="left", padx=5, fill="x", expand=True)
        tk.Button(path_frame, text="選擇", command=self.browse_folder).pack(side="left", padx=2)
        tk.Button(path_frame, text="開啟", command=self.open_download_folder, bg="#9C27B0", fg="white").pack(side="left", padx=2)
        
        # Cookies 來源設定
        cookie_frame = tk.Frame(bottom_frame)
        cookie_frame.pack(fill="x", padx=15, pady=3)
        tk.Label(cookie_frame, text="Cookies 來源：", font=("Microsoft JhengHei", 10)).pack(side="left")
        self.cookie_browser_combo = ttk.Combobox(cookie_frame, textvariable=self.cookie_browser, state="readonly", width=16)
        self.cookie_browser_combo['values'] = ["無", "chrome", "edge", "選擇 .txt 檔案..."]
        self.cookie_browser_combo.pack(side="left", padx=5)
        self.cookie_browser_combo.bind("<<ComboboxSelected>>", self.on_cookie_browser_change)
        
        self.cookie_tip_label = tk.Label(cookie_frame, text="(下載私人/限定影片時必備)", font=("Microsoft JhengHei", 8), fg="gray")
        self.cookie_tip_label.pack(side="left")
        
        tk.Button(cookie_frame, text="💡 FB/私人影片下載教學", font=("Microsoft JhengHei", 8), command=self.show_fb_tutorial, fg="#1976D2", relief="flat", cursor="hand2").pack(side="left", padx=10)
        
        status_frame = tk.Frame(bottom_frame)
        status_frame.pack(fill="x", padx=15, pady=3)
        self.progress_bar = ttk.Progressbar(status_frame, orient="horizontal", length=740, mode="determinate")
        self.progress_bar.pack(pady=2)
        self.status_label = tk.Label(status_frame, text="等待解析...", fg="blue", font=("Microsoft JhengHei", 10))
        self.status_label.pack(pady=2)
        
        # 執行與控制按鈕區
        btn_frame = tk.Frame(bottom_frame)
        btn_frame.pack(pady=5)
        self.download_btn = tk.Button(btn_frame, text="開始下載", font=("Microsoft JhengHei", 12, "bold"), bg="#4CAF50", fg="white", width=12, command=self.start_download, state="disabled")
        self.download_btn.pack(side="left", padx=5)
        
        self.pause_btn = tk.Button(btn_frame, text="暫停", font=("Microsoft JhengHei", 10), command=self.toggle_pause, state="disabled", width=8)
        self.pause_btn.pack(side="left", padx=5)
        
        self.cancel_btn = tk.Button(btn_frame, text="取消", font=("Microsoft JhengHei", 10), command=self.cancel_download, state="disabled", bg="#f44336", fg="white", width=8)
        self.cancel_btn.pack(side="left", padx=5)
        
        # 僅在開發環境 (非 frozen EXE) 顯示修復下載核心按鈕
        if not getattr(sys, 'frozen', False):
            self.repair_btn = tk.Button(btn_frame, text="修復下載核心", command=self.update_ytdlp, bg="#FF9800", fg="white", font=("Microsoft JhengHei", 9))
            self.repair_btn.pack(side="left", padx=5)

    def select_all(self):
        for var in self.playlist_all_vars:
            var.set(True)
        self.update_selection_count()
            
    def deselect_all(self):
        for var in self.playlist_all_vars:
            var.set(False)
        self.update_selection_count()

    def select_page(self):
        if not hasattr(self, 'playlist_all_vars') or not self.playlist_all_vars:
            return
        start_idx = self.playlist_current_page * 50
        end_idx = min(start_idx + 50, len(self.playlist_all_vars))
        for i in range(start_idx, end_idx):
            self.playlist_all_vars[i].set(True)
        self.update_selection_count()

    def deselect_page(self):
        if not hasattr(self, 'playlist_all_vars') or not self.playlist_all_vars:
            return
        start_idx = self.playlist_current_page * 50
        end_idx = min(start_idx + 50, len(self.playlist_all_vars))
        for i in range(start_idx, end_idx):
            self.playlist_all_vars[i].set(False)
        self.update_selection_count()

    def update_selection_count(self):
        total = len(self.playlist_all_vars)
        selected = sum(1 for var in self.playlist_all_vars if var.get())
        self.selection_label.config(text=f"已勾選: {selected} / {total}")

    def paste_url(self):
        try:
            clipboard = self.root.clipboard_get()
            self.url_entry.delete(0, tk.END)
            self.url_entry.insert(0, clipboard)
        except Exception:
            messagebox.showwarning("貼上失敗", "剪貼簿中沒有可讀取的內容。")

    def open_download_folder(self):
        path = self.download_path.get()
        if os.path.exists(path):
            os.startfile(path)
        else:
            messagebox.showerror("錯誤", "找不到指定的資料夾路徑。")

    def toggle_pause(self):
        if self.is_paused:
            self.is_paused = False
            self.pause_btn.config(text="暫停", bg="SystemButtonFace")
            self.update_progress_ui(self.progress_bar['value'], "繼續下載...", "blue")
        else:
            self.is_paused = True
            self.pause_btn.config(text="繼續", bg="#FFC107")
            self.update_progress_ui(self.progress_bar['value'], "下載已暫停", "orange")

    def cancel_download(self):
        if messagebox.askyesno("確認取消", "確定要取消目前的下載任務嗎？"):
            self.is_cancelled = True
            self.is_paused = False # 釋放可能在暫停狀態的迴圈
            self.update_progress_ui(self.progress_bar['value'], "正在終止下載程序，請稍候...", "red")
            self.cancel_btn.config(state="disabled")
            self.pause_btn.config(state="disabled")

    def on_cookie_browser_change(self, event=None):
        if self.cookie_browser.get() == "選擇 .txt 檔案...":
            f = filedialog.askopenfilename(filetypes=[("Text files", "*.txt"), ("All files", "*.*")])
            if f:
                self.cookie_file_path.set(f)
                self.save_config()
                messagebox.showinfo("成功", f"已載入 Cookies 檔案：\n{os.path.basename(f)}")
            else:
                self.cookie_browser.set("無")
        else:
            self.save_config()

    def on_url_change(self, *args):
        url = self.url_entry.get().strip().lower()
        if not url:
            self.cookie_tip_label.config(text="(下載私人/限定影片時必備)", fg="gray")
            return
            
        if "facebook.com" in url or "fb.watch" in url or "reel" in url:
            self.cookie_tip_label.config(text="💡 偵測到 FB 網址：建議用「.txt 檔案」載入 Cookies 確保成功。", fg="#D32F2F")
        elif "instagram.com" in url:
            self.cookie_tip_label.config(text="💡 偵測到 IG 網址：建議開啟 Cookies 支援。", fg="#C2185B")
        elif "youtube.com" in url or "youtu.be" in url:
            self.cookie_tip_label.config(text="💡 YouTube 影片通常選「無」即可順暢下載。", fg="#388E3C")
        elif "douyin.com" in url or "tiktok.com" in url:
            self.cookie_tip_label.config(text="⚠️ 抖音強制要求 Cookies 解析：請務必載入 .txt 檔案！", fg="#D32F2F")
        else:
            self.cookie_tip_label.config(text="(下載私人/限定影片時必備)", fg="gray")

    def show_fb_tutorial(self):
        tutorial = (
            "【Facebook 私人/限動影片下載指南】\n\n"
            "1. 在瀏覽器安裝外掛「Get cookies.txt LOCALLY」。\n"
            "2. 在瀏覽器打開 FB 並確認已登入。\n"
            "3. 點擊外掛圖示，點選「Export」下載 .txt 檔案。\n"
            "4. 在本程式「Cookies 來源」選「選擇 .txt 檔案...」並載入該檔。\n"
            "5. 貼上網址後即可解析下載。\n\n"
            "※ 提示：使用 .txt 檔案不需要關閉瀏覽器，且成功率最高！"
        )
        messagebox.showinfo("下載教學", tutorial)

    def on_format_change(self):
        self.update_quality_options()
        self.save_config()

    def update_quality_options(self):
        fmt = self.format_choice.get()
        if fmt in ["mp4", "mkv"]:
            options = ["最高畫質 (自動)", "1080p", "720p", "480p", "360p"]
        elif fmt == "wav":
            options = ["無損音質 (WAV)"]
        else: # mp3
            options = ["最高音質 (320k)", "標準音質 (192k)", "普通音質 (128k)"]
        self.quality_combo['values'] = options
        self.quality_combo.current(0)

    def browse_folder(self):
        folder = filedialog.askdirectory(initialdir=self.download_path.get())
        if folder:
            self.download_path.set(folder)
            self.save_config()

    def update_ytdlp(self):
        # 如果是打包好的 exe 版本，yt-dlp 已經被封裝在裡面，無法透過 pip 單獨更新
        if getattr(sys, 'frozen', False):
            messagebox.showinfo("提示", "您目前使用的是免安裝執行檔版本，yt-dlp 下載核心已直接整合於主程式中。\n\n如需更新下載核心，請直接點選旁邊的「檢查主程式更新」按鈕即可！")
            return
            
        self.update_progress_ui(0, "正在檢查 yt-dlp 核心版本... 請稍候", "orange")
        def run_check_and_update():
            import subprocess
            import json
            import urllib.request
            import re

            creationflags = 0
            if sys.platform == "win32":
                creationflags = getattr(subprocess, 'CREATE_NO_WINDOW', 0)

            # 1. 取得本機目前 yt-dlp 版本
            current_ver = None
            try:
                ver_proc = subprocess.run(
                    [sys.executable, "-m", "yt_dlp", "--version"],
                    capture_output=True,
                    text=True,
                    timeout=10,
                    creationflags=creationflags
                )
                if ver_proc.returncode == 0:
                    current_ver = ver_proc.stdout.strip()
            except Exception:
                pass

            if not current_ver:
                try:
                    import yt_dlp
                    current_ver = getattr(yt_dlp.version, '__version__', "未知")
                except Exception:
                    current_ver = "未知"

            # 2. 連線 PyPI 取得線上最新版本
            latest_ver = None
            try:
                req = urllib.request.Request(
                    "https://pypi.org/pypi/yt-dlp/json",
                    headers={"User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64)"}
                )
                with urllib.request.urlopen(req, timeout=6) as resp:
                    pypi_data = json.loads(resp.read().decode('utf-8'))
                    latest_ver = pypi_data.get("info", {}).get("version")
            except Exception:
                pass

            # 版本解析與比較輔助函數
            def parse_v(v_str):
                try:
                    from packaging import version
                    return version.parse(v_str)
                except Exception:
                    parts = [int(p) for p in re.findall(r'\d+', str(v_str))]
                    return tuple(parts)

            has_update = False
            if latest_ver and current_ver and current_ver != "未知":
                try:
                    has_update = parse_v(latest_ver) > parse_v(current_ver)
                except Exception:
                    has_update = (latest_ver != current_ver)

            # 情況 A：已是最新版本
            if latest_ver and not has_update:
                def show_latest():
                    messagebox.showinfo(
                        "下載核心檢查",
                        f"目前 yt-dlp 下載核心已是最新版本，無需更新！\n\n【當前版本】v{current_ver}"
                    )
                    self.update_progress_ui(0, f"準備就緒 (yt-dlp v{current_ver} 已是最新)", "blue")
                self.root.after(0, show_latest)
                return

            # 情況 B：發現新版本，或無法查詢最新版本需手動確認
            confirm = [False]
            event = threading.Event()

            def ask_user():
                if latest_ver and has_update:
                    prompt = (
                        f"偵測到 yt-dlp 下載核心有新版本！\n\n"
                        f"【目前本機版本】v{current_ver}\n"
                        f"【線上最新版本】v{latest_ver}\n\n"
                        f"是否立即進行核心更新？"
                    )
                else:
                    prompt = (
                        f"目前無法連線至 PyPI 查詢最新版本號（可能受網路連線影響）。\n\n"
                        f"【目前本機版本】v{current_ver}\n\n"
                        f"是否仍要嘗試連線執行核心修復與更新？"
                    )
                confirm[0] = messagebox.askyesno("更新下載核心", prompt)
                event.set()

            self.root.after(0, ask_user)
            event.wait()

            if not confirm[0]:
                self.root.after(0, lambda: self.update_progress_ui(0, f"準備就緒 (維持 yt-dlp v{current_ver})", "blue"))
                return

            # 使用者確認更新，開始執行 pip install -U yt-dlp
            update_status_text = f"正在更新核心 (v{current_ver} ➔ v{latest_ver})... 請稍候" if latest_ver else "正在更新 yt-dlp 核心... 請稍候"
            self.root.after(0, lambda: self.update_progress_ui(0, update_status_text, "orange"))

            try:
                proc = subprocess.run(
                    [sys.executable, "-m", "pip", "install", "-U", "yt-dlp"],
                    capture_output=True,
                    text=True,
                    timeout=90,
                    creationflags=creationflags
                )
                if proc.returncode == 0:
                    # 重新取得安裝後的最新版本號
                    ver_proc2 = subprocess.run(
                        [sys.executable, "-m", "yt_dlp", "--version"],
                        capture_output=True,
                        text=True,
                        timeout=10,
                        creationflags=creationflags
                    )
                    new_ver = ver_proc2.stdout.strip() if ver_proc2.returncode == 0 else (latest_ver or "最新版")

                    success_msg = (
                        f"yt-dlp 下載核心已成功修復/更新！\n\n"
                        f"【版本更新紀錄】\n"
                        f"舊版本：v{current_ver}\n"
                        f"新版本：v{new_ver}\n\n"
                        f"（v{current_ver} ➔ v{new_ver}）"
                    )
                    self.root.after(0, lambda: messagebox.showinfo("修復完成", success_msg))
                    self.root.after(0, lambda: self.update_progress_ui(0, f"準備就緒 (yt-dlp v{new_ver})", "blue"))
                else:
                    err_msg = proc.stderr.strip() or "更新過程回傳異常錯誤碼。"
                    self.root.after(0, lambda: messagebox.showerror("更新失敗", f"修復下載核心時發生錯誤：\n{err_msg}"))
                    self.root.after(0, lambda: self.update_progress_ui(0, "下載核心修復失敗", "red"))
            except Exception as e:
                self.root.after(0, lambda: messagebox.showerror("錯誤", f"修復下載核心失敗：\n{str(e)}"))
                self.root.after(0, lambda: self.update_progress_ui(0, "下載核心修復失敗", "red"))

        threading.Thread(target=run_check_and_update, daemon=True).start()

    def check_ffmpeg_environment(self):
        ffmpeg_exe = os.path.join(self.app_dir, "ffmpeg.exe")
        ffprobe_exe = os.path.join(self.app_dir, "ffprobe.exe")
        
        if os.path.exists(ffmpeg_exe) and os.path.exists(ffprobe_exe):
            return
            
        def download_ffmpeg():
            self.root.after(0, lambda: self.update_progress_ui(0, "首次啟動：準備下載 FFmpeg 元件...", "orange"))
            self.root.after(0, lambda: self.download_btn.config(state="disabled"))
            self.root.after(0, lambda: self.analyze_btn.config(state="disabled"))
            try:
                def reporthook(blocknum, blocksize, totalsize):
                    if totalsize > 0:
                        readsofar = blocknum * blocksize
                        percent = min(100.0, (readsofar / totalsize) * 100)
                        self.root.after(0, lambda: self.update_progress_ui(percent, f"首次啟動：正在下載 FFmpeg 元件... ({percent:.1f}%)", "orange"))

                url = "https://www.gyan.dev/ffmpeg/builds/ffmpeg-release-essentials.zip"
                zip_path = os.path.join(self.app_dir, "ffmpeg.zip")
                urllib.request.urlretrieve(url, zip_path, reporthook=reporthook)
                
                self.root.after(0, lambda: self.update_progress_ui(100, "下載完成，正在提取元件 (這需要幾十秒，請耐心等候)...", "orange"))
                with zipfile.ZipFile(zip_path, 'r') as zip_ref:
                    bin_path = None
                    for name in zip_ref.namelist():
                        if name.endswith('bin/ffmpeg.exe'):
                            bin_path = os.path.dirname(name)
                            break
                    if bin_path:
                        for exe in ['ffmpeg.exe', 'ffprobe.exe']:
                            source = f"{bin_path}/{exe}"
                            target = os.path.join(self.app_dir, exe)
                            with zip_ref.open(source) as zf, open(target, 'wb') as f:
                                shutil.copyfileobj(zf, f)
                self.root.after(0, lambda: self.update_progress_ui(0, "元件配置完成，可以開始使用！", "green"))
            except Exception as e:
                err_str = str(e)
                self.root.after(0, lambda: messagebox.showerror("錯誤", f"FFmpeg 下載失敗：\n{err_str}"))
                self.root.after(0, lambda: self.update_progress_ui(0, "環境不完整，可能無法進行影片轉檔", "red"))
            finally:
                if os.path.exists(zip_path):
                    try:
                        os.remove(zip_path)
                    except:
                        pass
                self.root.after(0, lambda: self.download_btn.config(state="normal" if self.video_info else "disabled"))
                self.root.after(0, lambda: self.analyze_btn.config(state="normal"))

        threading.Thread(target=download_ffmpeg, daemon=True).start()

    def check_app_update(self, is_auto=False):
        if not is_auto:
            self.update_progress_ui(0, "正在檢查主程式更新...", "blue")
        def run_check():
            try:
                req = urllib.request.Request(f"https://api.github.com/repos/{GITHUB_REPO}/releases/latest", headers={'User-Agent': 'Mozilla/5.0'})
                response = urllib.request.urlopen(req, timeout=10)
                data = json.loads(response.read().decode('utf-8'))
                latest_version = data.get("tag_name", "").replace("v", "")
                
                if not latest_version:
                    if not is_auto:
                        self.root.after(0, lambda: self.update_progress_ui(0, "無法取得版本資訊", "red"))
                    return
                    
                if latest_version != APP_VERSION:
                    assets = data.get("assets", [])
                    download_url = None
                    for asset in assets:
                        if asset.get("name") == "CYT_YTDL.zip":
                            download_url = asset.get("browser_download_url")
                            break
                            
                    if download_url:
                        self.root.after(0, lambda: self.prompt_update(latest_version, download_url))
                    else:
                        if not is_auto:
                            self.root.after(0, lambda: messagebox.showinfo("發現新版本", f"目前最新版本為 {latest_version}，但開發者尚未上傳執行檔。"))
                            self.root.after(0, lambda: self.update_progress_ui(0, "檢查完畢", "blue"))
                else:
                    if not is_auto:
                        self.root.after(0, lambda: messagebox.showinfo("檢查更新", "您目前使用的已經是最新版本！"))
                        self.root.after(0, lambda: self.update_progress_ui(0, "準備就緒", "blue"))
            except urllib.error.HTTPError as e:
                if not is_auto:
                    if e.code == 404:
                        self.root.after(0, lambda: messagebox.showinfo("檢查更新", "專案尚未發布任何版本 (Release)。"))
                        self.root.after(0, lambda: self.update_progress_ui(0, "無可用更新", "blue"))
                    else:
                        self.root.after(0, lambda: self.update_progress_ui(0, f"檢查失敗: {e}", "red"))
            except Exception as e:
                if not is_auto:
                    self.root.after(0, lambda: self.update_progress_ui(0, f"檢查失敗: {e}", "red"))
        
        threading.Thread(target=run_check, daemon=True).start()

    def prompt_update(self, latest_version, download_url):
        if messagebox.askyesno("發現新版本", f"發現新版本 v{latest_version}！\n是否要立即下載並更新？\n\n注意：更新程式後，需手動關閉並重新啟動，才會使用最新版本。"):
            self.perform_update(download_url)
        else:
            self.update_progress_ui(0, "已取消更新", "blue")

    def perform_update(self, download_url):
        self.download_btn.config(state="disabled")
        self.analyze_btn.config(state="disabled")
        self.update_progress_ui(0, "正在準備下載新版本...", "orange")
        
        def run_update():
            try:
                def reporthook(blocknum, blocksize, totalsize):
                    if totalsize > 0:
                        readsofar = blocknum * blocksize
                        percent = min(100.0, (readsofar / totalsize) * 100)
                        self.root.after(0, lambda: self.update_progress_ui(percent, f"正在下載新版本... ({percent:.1f}%)", "orange"))

                new_zip_name = "CYT_YTDL_update.zip"
                new_zip_path = os.path.join(self.app_dir, new_zip_name)
                new_exe_name = "CYT_YTDL_update.exe"
                new_exe_path = os.path.join(self.app_dir, new_exe_name)
                
                # 1. 下載 ZIP
                urllib.request.urlretrieve(download_url, new_zip_path, reporthook=reporthook)
                
                # 2. 解壓縮
                self.root.after(0, lambda: self.update_progress_ui(100, "下載完成，正在解壓縮元件...", "orange"))
                try:
                    with zipfile.ZipFile(new_zip_path, 'r') as zip_ref:
                        # 尋找 ZIP 內的 exe 與 使用說明.txt / 程式說明.txt
                        for name in zip_ref.namelist():
                            lname = name.lower()
                            if lname.endswith('.exe'):
                                with zip_ref.open(name) as zf, open(new_exe_path, 'wb') as f:
                                    shutil.copyfileobj(zf, f)
                            elif "使用說明.txt" in name or "程式說明.txt" in name:
                                target_txt = os.path.join(self.app_dir, "使用說明.txt")
                                with zip_ref.open(name) as zf, open(target_txt, 'wb') as f:
                                    shutil.copyfileobj(zf, f)
                    # 刪除暫存的 ZIP
                    if os.path.exists(new_zip_path):
                        os.remove(new_zip_path)
                except Exception as e:
                    self.root.after(0, lambda: messagebox.showerror("錯誤", f"解壓縮更新檔失敗：\n{e}"))
                    return

                self.root.after(0, lambda: self.update_progress_ui(100, "新版本準備就緒！等待確認重啟...", "green"))
                
                def ask_restart():
                    if messagebox.askyesno("更新準備就緒", "新版本已下載完畢！\n\n需關閉程式後重新開啟，才會使用最新版本。\n\n請問是否立刻關閉程式？"):
                        if getattr(sys, 'frozen', False):
                            current_exe_path = sys.executable
                            old_exe_path = current_exe_path + ".old"
                            
                            try:
                                # 嘗試替換檔案
                                if os.path.exists(old_exe_path):
                                    try: os.remove(old_exe_path)
                                    except: pass
                                
                                os.rename(current_exe_path, old_exe_path)
                                os.rename(new_exe_path, current_exe_path)
                                
                                messagebox.showinfo("更新成功", "新版本已替換完成！\n\n請在關閉本視窗後，重新手動執行程式以使用最新版本。")
                                self.root.destroy()
                                return
                            except Exception as e:
                                messagebox.showerror("錯誤", f"替換檔案失敗，請檢查權限或嘗試手動更新：\n{e}")
                                self.update_progress_ui(0, "更新失敗", "red")
                        else:
                            messagebox.showinfo("開發者模式", "您目前在開發環境下，請手動更新程式碼即可。")
                            self.update_progress_ui(0, "開發環境無需更新", "blue")
                    else:
                        if os.path.exists(new_exe_path):
                            try:
                                os.remove(new_exe_path)
                            except:
                                pass
                        self.update_progress_ui(0, "已取消更新安裝", "blue")
                        self.download_btn.config(state="normal" if self.video_info else "disabled")
                        self.analyze_btn.config(state="normal")
                        
                self.root.after(0, ask_restart)
                
            except Exception as e:
                err_str = str(e)
                self.root.after(0, lambda: messagebox.showerror("錯誤", f"更新失敗：\n{err_str}"))
                self.root.after(0, lambda: self.update_progress_ui(0, "更新失敗", "red"))
                self.root.after(0, lambda: self.download_btn.config(state="normal" if self.video_info else "disabled"))
                self.root.after(0, lambda: self.analyze_btn.config(state="normal"))

        threading.Thread(target=run_update, daemon=True).start()

    def clear_url(self):
        self.url_entry.delete(0, tk.END)
        self.title_label.config(text="請輸入網址並點選「解析網址」")
        for widget in self.list_frame.scrollable_frame.winfo_children():
            widget.destroy()
        self.list_frame.pack_forget()
        self.select_btn_frame.pack_forget()
        self.download_btn.config(state="disabled")
        self.video_info = None
        self.is_playlist = False
        self.update_progress_ui(0, "等待解析...", "blue")

    def start_analyze(self):
        if getattr(self, 'is_analyzing', False):
            self.is_analyzing = False
            self.analyze_btn.config(text="正在取消...", state="disabled")
            self.update_progress_ui(0, "正在中斷解析程序...", "orange")
            return

        url = self.url_entry.get().strip()
        if not url:
            messagebox.showwarning("警告", "請輸入 YouTube 網址！")
            return
            
        self.is_analyzing = True
        self.analyze_btn.config(text="停止解析", bg="#f44336", fg="white", activebackground="#d32f2f", activeforeground="white")
        self.download_btn.config(state="disabled")
        self.update_progress_ui(0, "正在解析網址與抓取標題，請稍候...", "blue")
        self.title_label.config(text="解析中...")
        self.list_frame.pack_forget()
        self.select_btn_frame.pack_forget()
        
        threading.Thread(target=self.process_analyze, args=(url,), daemon=True).start()

    def reset_analyze_button(self):
        self.is_analyzing = False
        self.analyze_btn.config(
            text="解析網址",
            state="normal",
            bg="#2196F3",
            fg="white",
            activebackground="#2196F3",
            activeforeground="white"
        )
        
    def process_analyze(self, url):
        import urllib.parse
        parsed_url = urllib.parse.urlparse(url)
        query_params = urllib.parse.parse_qs(parsed_url.query)
        if 'list' in query_params and 'youtube.com' in parsed_url.netloc:
            playlist_id = query_params['list'][0]
            # YT Mix (合輯) 的清單 ID 通常以 RD 開頭，這種清單不能直接轉換為 /playlist?list= 否則會報錯
            if not playlist_id.startswith("RD"):
                url = f"https://www.youtube.com/playlist?list={playlist_id}"
                
        # 預解析網址：追蹤重定向 (處理 FB share 或短網址)
        if "facebook.com" in url or "douyin.com" in url or "t.co" in url or "bit.ly" in url:
            try:
                headers = {'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/122.0.0.0 Safari/537.36'}
                req = urllib.request.Request(url, headers=headers)
                with urllib.request.urlopen(req, timeout=5) as response:
                    url = response.geturl()
                # 重新解析 query 以便後續處理
                parsed_url = urllib.parse.urlparse(url)
                query_params = urllib.parse.parse_qs(parsed_url.query)
            except:
                pass

        # 抖音網址優化處理 (強化參數提取)
        if "douyin.com" in url:
            # 優先搜尋 modal_id 參數
            match = re.search(r'modal_id=(\d+)', url)
            if match:
                url = f"https://www.douyin.com/video/{match.group(1)}"
            elif "/jingxuan" in url or "/video/" in url:
                # 確保網址格式正確
                pass

        ydl_opts = {
            'extract_flat': 'in_playlist', # 單一影片改用深層解析以應對加密，清單則用扁平快速解析
            'quiet': True,
            'no_warnings': True,
            'nocheckcertificate': True,
            'socket_timeout': 15,
            'user_agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/124.0.0.0 Safari/537.36',
            'logger': CancelLogger(self),
        }
        
        # 抖音額外優化 (深度偽裝)
        if "douyin.com" in url:
            ydl_opts['http_headers'] = {
                'Referer': url,
                'Accept': 'text/html,application/xhtml+xml,application/xml;q=0.9,image/avif,image/webp,image/apng,*/*;q=0.8',
                'Accept-Language': 'zh-TW,zh;q=0.9,en-US;q=0.8,en;q=0.7',
                'Sec-Ch-Ua': '"Chromium";v="124", "Google Chrome";v="124", "Not-A.Brand";v="99"',
                'Sec-Ch-Ua-Mobile': '?0',
                'Sec-Ch-Ua-Platform': '"Windows"',
                'Sec-Fetch-Dest': 'document',
                'Sec-Fetch-Mode': 'navigate',
                'Sec-Fetch-Site': 'same-origin',
                'Sec-Fetch-User': '?1',
                'Upgrade-Insecure-Requests': '1',
            }

        # 增加 Cookies 支援
        browser_choice = self.cookie_browser.get()
        use_cookies = False
        if browser_choice == "選擇 .txt 檔案...":
            cookie_file = self.cookie_file_path.get()
            if os.path.exists(cookie_file):
                ydl_opts['cookiefile'] = cookie_file
                use_cookies = True
        elif browser_choice != "無":
            ydl_opts['cookiesfrombrowser'] = (browser_choice,)
            use_cookies = True

        try:
            try:
                with yt_dlp.YoutubeDL(ydl_opts) as ydl:
                    info = ydl.extract_info(url, download=False)
            except Exception as e:
                # 智慧降級：如果帶 Cookies 失敗，嘗試不帶 Cookies 重解析
                if use_cookies:
                    temp_opts = ydl_opts.copy()
                    if 'cookiefile' in temp_opts: del temp_opts['cookiefile']
                    if 'cookiesfrombrowser' in temp_opts: del temp_opts['cookiesfrombrowser']
                    with yt_dlp.YoutubeDL(temp_opts) as ydl:
                        info = ydl.extract_info(url, download=False)
                        # 如果無 Cookies 成功了，發送提示
                        self.root.after(0, lambda: self.update_progress_ui(0, "Cookies 解析受阻，已自動切換至相容模式解析成功", "orange"))
                else:
                    raise e
                    
            self.video_info = info
            
            if 'entries' in info:
                self.is_playlist = True
                entries = list(info.get('entries') or [])
                total = len(entries)
                self.playlist_all_entries = entries
                self.playlist_all_vars = [tk.BooleanVar(value=True) for _ in range(total)]
                self.playlist_status_labels = [None] * total
                self.playlist_current_page = 0
                
                if total > 50:
                    def ask_playlist_action():
                        # 建立自定義彈窗以支援「1」、「2」、「3」與「取消」按鈕
                        dialog = tk.Toplevel(self.root)
                        dialog.title("播放清單處理方式")
                        dialog.geometry("500x280")
                        dialog.resizable(False, False)
                        dialog.transient(self.root)
                        dialog.grab_set()
                        
                        # 讓視窗置中
                        dialog.update_idletasks()
                        x = self.root.winfo_x() + (self.root.winfo_width() // 2) - (dialog.winfo_width() // 2)
                        y = self.root.winfo_y() + (self.root.winfo_height() // 2) - (dialog.winfo_height() // 2)
                        dialog.geometry(f"+{x}+{y}")

                        msg = (
                            f"偵測到龐大的播放清單 (共 {total} 部影片)！\n\n"
                            "請選擇後續動作：\n\n"
                            "【 1 】載入前 50 筆清單讓我手動勾選。\n"
                            f"【 2 】分頁顯示全部清單 (共 {total} 部)。\n"
                            "【 3 】自訂載入前幾筆 (自行輸入筆數)。\n"
                            "【 4 】取消解析。"
                        )
                        tk.Label(dialog, text=msg, justify="left", font=("Microsoft JhengHei", 10), padx=25, pady=15).pack(anchor="w")

                        btn_frame = tk.Frame(dialog)
                        btn_frame.pack(side="bottom", pady=15)

                        def on_choice(choice):
                            if choice == 1:
                                dialog.destroy()
                                count = min(50, total)
                                self.playlist_all_entries = self.playlist_all_entries[:count]
                                self.playlist_all_vars = self.playlist_all_vars[:count]
                                self.playlist_status_labels = self.playlist_status_labels[:count]
                                self.root.after(0, lambda: self.show_playlist(0))
                            elif choice == 2:
                                dialog.destroy()
                                self.root.after(0, lambda: self.show_playlist(0))
                            elif choice == 3:
                                custom_count = simpledialog.askinteger(
                                    "自訂載入筆數", 
                                    f"請輸入要載入的前幾筆數量 (1 ~ {total})：", 
                                    parent=dialog, 
                                    minvalue=1, 
                                    maxvalue=total, 
                                    initialvalue=min(100, total)
                                )
                                if custom_count is not None:
                                    dialog.destroy()
                                    self.playlist_all_entries = self.playlist_all_entries[:custom_count]
                                    self.playlist_all_vars = self.playlist_all_vars[:custom_count]
                                    self.playlist_status_labels = self.playlist_status_labels[:custom_count]
                                    self.root.after(0, lambda: self.show_playlist(0))
                            else:
                                dialog.destroy()
                                self.update_progress_ui(0, "已取消解析", "blue")
                                self.analyze_btn.config(state="normal")
                                self.title_label.config(text="請輸入網址並點選「解析網址」")

                        tk.Button(btn_frame, text=" 1. 前50筆 ", width=10, command=lambda: on_choice(1), font=("Microsoft JhengHei", 10, "bold"), bg="#2196F3", fg="white").pack(side="left", padx=6)
                        tk.Button(btn_frame, text=" 2. 全部 ", width=10, command=lambda: on_choice(2), font=("Microsoft JhengHei", 10, "bold"), bg="#4CAF50", fg="white").pack(side="left", padx=6)
                        tk.Button(btn_frame, text=" 3. 前幾筆 ", width=10, command=lambda: on_choice(3), font=("Microsoft JhengHei", 10, "bold"), bg="#FF9800", fg="white").pack(side="left", padx=6)
                        tk.Button(btn_frame, text=" 4. 取消 ", width=10, command=lambda: on_choice(0), font=("Microsoft JhengHei", 10)).pack(side="left", padx=6)

                        dialog.bind("1", lambda e: on_choice(1))
                        dialog.bind("2", lambda e: on_choice(2))
                        dialog.bind("3", lambda e: on_choice(3))
                        dialog.bind("4", lambda e: on_choice(0))
                        dialog.bind("<Escape>", lambda e: on_choice(0))

                    self.root.after(0, ask_playlist_action)
                else:
                    self.root.after(0, lambda: self.show_playlist(0))
            else:
                self.is_playlist = False
                self.playlist_status_labels = []
                # 優先從多個欄位尋找標題 (真實呈現原始解析標題)
                title = info.get('title') or info.get('fulltitle') or f"影片_{info.get('id', '未知')}"
                self.raw_parsed_title = title
                sugg_name = self.get_suggested_filename(info)
                self.custom_filename_var.set(sugg_name)
                dur_str = self.format_duration(info.get('duration'))
                
                # 取得章節資料
                chapters = info.get('chapters') or []
                self.current_chapters = chapters
                
                # 取得字幕資料
                subs_map = self._parse_subtitles_info(info)
                self.current_subtitles_map = subs_map
                
                # 優先從多個欄位尋找圖片
                thumb_url = info.get('thumbnail')
                if not thumb_url and info.get('thumbnails'):
                    thumb_url = info['thumbnails'][-1].get('url') # 抓最後一張通常最大
                    
                self.root.after(0, lambda: self.show_single_video(title, dur_str, thumb_url, chapters, subs_map))
                
        except Exception as e:
            err_str = str(e)
            if "USER_CANCELLED" in err_str or not getattr(self, 'is_analyzing', False):
                self.root.after(0, lambda: self.update_progress_ui(0, "解析已中斷", "orange"))
                self.root.after(0, lambda: self.title_label.config(text="解析已手動取消。"))
                return
            # 抖音專屬中文提示優化
            if "douyin" in url and "Fresh cookies" in err_str:
                msg = (
                    "抖音目前加強了防抓取機制，偵測到您尚未登入或 IP 異常。\n\n"
                    "建議處理方式：\n"
                    "1. 請在瀏覽器中「重新播放一次」該影片（觸發網站更新驗證）。\n"
                    "2. 重新匯出最新的 .txt Cookies 檔案。\n"
                    "3. 確保程式採用『選擇 .txt 檔案』的方式載入後再進行解析。"
                )
                self.root.after(0, lambda: messagebox.showwarning("抖音解析提示", msg))
                self.root.after(0, lambda: self.update_progress_ui(0, "需要最新的 Cookies 才能解析", "red"))
            elif "login.php" in err_str or "facebook.com/login" in err_str:
                msg = (
                    "此影片可能為私人影片或限時動態，且目前的 Cookies 已失效或權限不足。\n\n"
                    "建議處理方式：\n"
                    "1. 請在瀏覽器中「重新播放一次」該影片（確認可正常收看）。\n"
                    "2. 重新匯出最新的 .txt Cookies 檔案後再嘗試解析。"
                )
                self.root.after(0, lambda: messagebox.showwarning("FB 解析提示", msg))
                self.root.after(0, lambda: self.update_progress_ui(0, "FB 登入失效，請更新 Cookies", "red"))
            else:
                self.root.after(0, lambda: self.title_label.config(text="解析失敗，請確認網址是否正確。"))
                self.root.after(0, lambda: self.update_progress_ui(0, "發生錯誤", "red"))
                self.root.after(0, lambda: messagebox.showerror("錯誤", f"解析失敗：\n{err_str}"))
        finally:
            self.root.after(0, lambda: self.reset_analyze_button())

    def format_duration(self, seconds):
        if not seconds:
            return ""
        m, s = divmod(int(seconds), 60)
        h, m = divmod(m, 60)
        return f" [{h}:{m:02d}:{s:02d}]" if h else f" [{m:02d}:{s:02d}]"

    def show_playlist_summary(self, title, entries):
        self.title_label.config(text=f"【播放清單】\n{title} (共 {len(entries)} 部影片)")
        for widget in self.list_frame.scrollable_frame.winfo_children():
            widget.destroy()
            
        self.list_frame.pack(fill="both", expand=True, padx=10, pady=5)
        self.select_btn_frame.pack_forget()
        
        row_frame = tk.Frame(self.list_frame.scrollable_frame, pady=5)
        row_frame.pack(fill="x", anchor="w")
        
        txt_label = tk.Label(row_frame, text=f"💡 為避免介面卡頓，已隱藏清單明細。\n\n共有 {len(entries)} 部影片已準備就緒！\n請確認下方的「格式」與「儲存資料夾」無誤後，點擊「開始下載」即可自動下載全集。", justify="left", wraplength=500, font=("Microsoft JhengHei", 11, "bold"), fg="#2196F3")
        txt_label.pack(side="left", anchor="w", padx=20, pady=20)
        
        self.playlist_entries = entries
        self.playlist_vars = []  # 空的 var 代表總結模式 (全選)
        self.download_btn.config(state="normal")
        self.update_progress_ui(0, "解析完成！點擊「開始下載」以下載全集", "green")

    def _parse_subtitles_info(self, info):
        """解析影片資訊中的字幕並整理為友善名稱字典"""
        if not info:
            return {}
            
        subs = info.get('subtitles') or {}
        auto_subs = info.get('automatic_captions') or {}
        
        lang_names = {
            'zh-Hant': '繁體中文',
            'zh-TW': '繁體中文 (台灣)',
            'zh-HK': '繁體中文 (香港)',
            'zh-Hans': '簡體中文',
            'zh-CN': '簡體中文 (中國)',
            'zh-SG': '簡體中文 (新加坡)',
            'zh': '中文',
            'en': '英文 (English)',
            'en-US': '美式英文 (US)',
            'en-GB': '英式英文 (UK)',
            'ja': '日文 (Japanese)',
            'ko': '韓文 (Korean)',
            'es': '西班牙文 (Spanish)',
            'fr': '法文 (French)',
            'de': '德文 (German)',
            'ru': '俄文 (Russian)',
            'vi': '越南文 (Vietnamese)',
            'th': '泰文 (Thai)',
            'id': '印尼文 (Indonesian)',
        }
        
        result = {}
        # 1. 創作者/官方提供字幕
        for code, flist in subs.items():
            raw_name = flist[0].get('name') if flist and isinstance(flist, list) else ''
            display = lang_names.get(code) or raw_name or code
            display_name = f"{display} [{code}]"
            result[display_name] = (code, False)
            
        # 2. 自動產生字幕（選取常用重要語言）
        primary_auto_langs = ['zh-Hant', 'zh-TW', 'zh-Hans', 'zh', 'en', 'ja', 'ko']
        for code in primary_auto_langs:
            if code in auto_subs and code not in subs:
                flist = auto_subs[code]
                raw_name = flist[0].get('name') if flist and isinstance(flist, list) else ''
                display = lang_names.get(code) or raw_name or code
                display_name = f"{display} (自動) [{code}]"
                result[display_name] = (code, True)
                
        # 3. 若手動完全無字幕，列出自動字幕前 15 種
        if not result and auto_subs:
            for code, flist in list(auto_subs.items())[:15]:
                raw_name = flist[0].get('name') if flist and isinstance(flist, list) else ''
                display = lang_names.get(code) or raw_name or code
                display_name = f"{display} (自動) [{code}]"
                result[display_name] = (code, True)
                
        return result

    def download_subtitles_only(self):
        """僅下載指定語言的字幕檔案 (.srt)"""
        if not getattr(self, 'video_info', None):
            messagebox.showwarning("提示", "請先解析影片網址！")
            return
            
        sel_display = self.selected_sub_lang.get()
        if not sel_display or not getattr(self, 'current_subtitles_map', None):
            messagebox.showwarning("提示", "本影片未偵測到可用字幕！")
            return
            
        sub_info = self.current_subtitles_map.get(sel_display)
        if not sub_info:
            messagebox.showwarning("提示", "無效的字幕語言選項！")
            return
            
        lang_code, is_auto = sub_info
        url = self.url_entry.get().strip()
        save_dir = self.download_path.get()
        if not os.path.exists(save_dir):
            try:
                os.makedirs(save_dir, exist_ok=True)
            except Exception:
                save_dir = os.path.abspath("download")
                os.makedirs(save_dir, exist_ok=True)
                
        self.update_progress_ui(0, f"正在下載字幕 ({sel_display})...", "blue")
        
        def run_sub_download():
            clean_name = ""
            if hasattr(self, 'custom_filename_var') and self.custom_filename_var.get().strip():
                clean_name = re.sub(r'[\\/:*?"<>|\r\n]', '_', self.custom_filename_var.get().strip()).strip()[:100]
            
            use_id_tag = getattr(self, 'append_video_id', None) and self.append_video_id.get()
            id_suffix = " [%(id)s]" if use_id_tag else ""
            sub_outtmpl = os.path.join(save_dir, f"{clean_name}{id_suffix}.%(ext)s") if clean_name else os.path.join(save_dir, f"%(title).100s{id_suffix}.%(ext)s")

            ydl_opts = {
                'quiet': True,
                'skip_download': True,
                'writesubtitles': True,
                'writeautomaticsub': is_auto,
                'subtitleslangs': [lang_code],
                'subtitlesformat': 'srt',
                'outtmpl': sub_outtmpl,
                'windowsfilenames': True,
                'postprocessors': [{'key': 'FFmpegSubtitlesConvertor', 'format': 'srt'}],
                'ffmpeg_location': self.app_dir,
                'nocheckcertificate': True,
                'socket_timeout': 30,
            }
            
            browser_choice = self.cookie_browser.get()
            if browser_choice == "選擇 .txt 檔案...":
                cookie_file = self.cookie_file_path.get()
                if os.path.exists(cookie_file):
                    ydl_opts['cookiefile'] = cookie_file
            elif browser_choice != "無":
                ydl_opts['cookiesfrombrowser'] = (browser_choice,)
                
            try:
                with yt_dlp.YoutubeDL(ydl_opts) as ydl:
                    ydl.download([url])
                    
                self.root.after(0, lambda: self.update_progress_ui(100.0, "字幕 (.srt) 下載完成！", "green"))
                self.root.after(0, lambda: messagebox.showinfo(
                    "字幕下載成功", 
                    f"字幕檔案已成功下載！\n\n語言：{sel_display}\n儲存至：\n{save_dir}"
                ))
            except Exception as e:
                err_str = str(e)
                if "429" in err_str or "too many requests" in err_str.lower():
                    friendly_msg = (
                        f"YouTube 字幕請求遭到暫時限制 (HTTP 429: Too Many Requests)。\n\n"
                        f"建議解決方式：\n"
                        f"1. 在下方「Cookies 來源」選擇已登入 YouTube 的瀏覽器 (如 Chrome / Edge) 後重試\n"
                        f"2. 稍待幾分鐘後再重新嘗試下載字幕\n\n"
                        f"原始訊息：{err_str}"
                    )
                    self.root.after(0, lambda: self.update_progress_ui(0, "字幕下載受限 (HTTP 429)", "orange"))
                    self.root.after(0, lambda m=friendly_msg: messagebox.showwarning("字幕下載受限", m))
                else:
                    self.root.after(0, lambda: self.update_progress_ui(0, "字幕下載失敗", "red"))
                    self.root.after(0, lambda m=err_str: messagebox.showerror("錯誤", f"下載字幕失敗：\n{m}"))
                
        threading.Thread(target=run_sub_download, daemon=True).start()

    def to_traditional(self, text):
        """將字串轉換為繁體中文 (臺灣標準)"""
        return to_traditional(text)

    def get_suggested_filename(self, info):
        """智慧提取並精簡乾淨的繁體檔名"""
        if not info:
            return "video"
        desc = info.get('description', '') or ''
        title = info.get('title', '') or ''
        
        # 1. 移除 FB / YouTube 等常見統計前綴 (如 "631K views · 8.4K reactions | ")
        clean_title = re.sub(
            r'^\s*[\d\.,]+[KkMmBb]?\s*(?:views|觀看次數|次瀏覽)\s*[·•\|\-]\s*[\d\.,]+[KkMmBb]?\s*(?:reactions|個讚|讚)?\s*[\|｜\-—]?\s*',
            '', title, flags=re.IGNORECASE
        ).strip()
        
        # 2. 如果 description 有內容且比 title 更具體/乾淨（FB 常見情況）
        desc_lines = [l.strip() for l in desc.splitlines() if l.strip()]
        candidate = clean_title
        if desc_lines and (len(clean_title) > 60 or not clean_title):
            candidate = desc_lines[0]
            if len(desc_lines) > 1 and len(candidate) < 25 and len(desc_lines[1]) < 35:
                candidate = candidate.rstrip('，,。') + '，' + desc_lines[1]

        # 3. 移除 Hashtag (#xxx)
        candidate = re.sub(r'#\S+', '', candidate)
        # 4. 移除多餘尾綴管道符 (例如 | 頻道名稱)
        candidate = re.sub(r'\s*[|｜]\s*[^|｜]+$', '', candidate)
        # 5. 清理 Windows 非法字元與換行
        candidate = re.sub(r'[\\/:*?"<>|\r\n]', ' ', candidate)
        candidate = re.sub(r'\s+', ' ', candidate).strip(' -_—,，')
        
        # 6. 控制適當長度 (60 字元內)
        if len(candidate) > 60:
            candidate = candidate[:60].strip(' -_—,，')
            
        final_str = candidate or clean_title[:60] or "video"
        return final_str

    def _reset_trad_button_state(self):
        """重設轉繁體按鈕狀態為初始的「🀄 轉繁體」"""
        self._is_trad_converted = False
        self._before_trad_filename = ""
        if hasattr(self, 'btn_trad') and self.btn_trad and self.btn_trad.winfo_exists():
            self.btn_trad.config(text="🀄 轉繁體", bg="#FFF8E1", fg="#F57F17")

    def _toggle_traditional_title(self):
        """僅切換檔名設定中的文字為繁體或復原為原本字體，不影響上方解析標題"""
        curr = self.custom_filename_var.get().strip()
        if not curr:
            return

        if getattr(self, '_is_trad_converted', False):
            # 目前為已轉繁體狀態，復原回原本字體
            if getattr(self, '_before_trad_filename', None) is not None:
                self.custom_filename_var.set(self._before_trad_filename)
            self._reset_trad_button_state()
        else:
            # 備份目前字體，並轉換為繁體
            self._before_trad_filename = self.custom_filename_var.get()
            trad_text = self.to_traditional(curr)
            self.custom_filename_var.set(trad_text)
            self._is_trad_converted = True
            if hasattr(self, 'btn_trad') and self.btn_trad and self.btn_trad.winfo_exists():
                self.btn_trad.config(text="↩️ 復原原字", bg="#E0F7FA", fg="#006064")

    def _apply_smart_title(self):
        """將目前檔名替換為智慧精簡檔名 (保留原語系)"""
        if hasattr(self, 'video_info') and self.video_info:
            self._reset_trad_button_state()
            self.custom_filename_var.set(self.get_suggested_filename(self.video_info))

    def _apply_selected_text_to_filename(self):
        """將在標題文字框中反白選取的文字直接填入檔名設定框"""
        sel_text = ""
        if hasattr(self, 'parsed_title_text'):
            try:
                sel_text = self.parsed_title_text.get("sel.first", "sel.last").strip()
            except Exception:
                pass
        if sel_text:
            clean_sel = re.sub(r'[\\/:*?"<>|\r\n]', ' ', sel_text)
            clean_sel = re.sub(r'\s+', ' ', clean_sel).strip(' -_—,，')
            if len(clean_sel) > 80:
                clean_sel = clean_sel[:80].strip(' -_—,，')
            self._reset_trad_button_state()
            self.custom_filename_var.set(clean_sel)
        else:
            messagebox.showinfo("提示", "請先用滑鼠在上方標題文字中「反白選取」您想要的片段，再點擊此按鈕！")

    def _copy_to_clipboard(self, text):
        """將文字複製到剪貼簿"""
        try:
            self.root.clipboard_clear()
            self.root.clipboard_append(text)
        except Exception:
            pass

    def _reset_original_title(self):
        """恢復平台原始標題 (保留原樣真實呈現並做基本安全限制)"""
        if getattr(self, 'raw_parsed_title', None):
            self._reset_trad_button_state()
            safe = self._sanitize_filename(self.raw_parsed_title)[:100].strip()
            self.custom_filename_var.set(safe)

    def show_single_video(self, title, dur_str, thumb_url, chapters=None, subs_map=None):
        self.title_label.config(text="【單一影片解析結果】")
        self._is_trad_converted = False
        self._before_trad_filename = ""
        for widget in self.list_frame.scrollable_frame.winfo_children():
            widget.destroy()
            
        # 有章節、字幕或自訂檔名時需要更多高度
        canvas_height = 320 if (chapters and subs_map) else (270 if (chapters or subs_map) else 220)
        self.list_frame.pack(fill="both", expand=True, padx=10, pady=5)
        self.list_frame.canvas.config(height=canvas_height)
        try:
            self.list_frame.scrollbar.pack_forget() # 隱藏捲軸
        except:
            pass
        
        row_frame = tk.Frame(self.list_frame.scrollable_frame, pady=8)
        row_frame.pack(fill="x", anchor="w")
        
        thumb_label = tk.Label(row_frame, text="無圖片", bg="#e0e0e0", width=14, height=3)
        thumb_label.pack(side="left", padx=5)
        
        # 可選取、可反白複製的標題文字區域
        title_box_frame = tk.Frame(row_frame)
        title_box_frame.pack(side="left", fill="both", expand=True, padx=10)

        self.parsed_title_text = tk.Text(
            title_box_frame,
            height=3,
            wrap="word",
            font=("Microsoft JhengHei", 10),
            bg=self.root.cget("bg"),
            relief="flat",
            bd=0,
            cursor="xterm",
            exportselection=True
        )
        self.parsed_title_text.insert("1.0", f"{title}\n時間: {dur_str.strip() if dur_str else '未知'}")
        self.parsed_title_text.config(state="disabled")
        self.parsed_title_text.pack(fill="x", expand=True)

        # 支援右鍵快速選單
        def show_title_menu(event):
            menu = tk.Menu(self.root, tearoff=0)
            sel_text = ""
            try:
                sel_text = self.parsed_title_text.get("sel.first", "sel.last").strip()
            except Exception:
                pass
            if sel_text:
                preview = sel_text[:14] + ("..." if len(sel_text) > 14 else "")
                menu.add_command(label=f"🏷️ 將反白文字設為檔名 (「{preview}」)", command=self._apply_selected_text_to_filename)
                menu.add_command(label="📋 複製反白文字 (Ctrl+C)", command=lambda: self._copy_to_clipboard(sel_text))
            else:
                menu.add_command(label="🏷️ 將完整標題設為檔名", command=self._reset_original_title)
                menu.add_command(label="📋 複製完整標題", command=lambda: self._copy_to_clipboard(title))
            menu.tk_popup(event.x_root, event.y_root)

        self.parsed_title_text.bind("<Button-3>", show_title_menu)
        
        if HAS_PIL and thumb_url:
            # 處理 Bilibili 可能缺少的協定頭
            if thumb_url.startswith("//"):
                thumb_url = "https:" + thumb_url
            threading.Thread(target=self.load_thumbnail, args=(thumb_url, thumb_label), daemon=True).start()

        # 檔名自訂與智慧精簡區塊
        name_edit_frame = tk.LabelFrame(
            self.list_frame.scrollable_frame,
            text=" 🏷️ 下載檔名設定（可直接修改、點擊按鈕或反白上方文字設定） ",
            font=("Microsoft JhengHei", 9, "bold"),
            fg="#1976D2",
            padx=10,
            pady=6
        )
        name_edit_frame.pack(fill="x", padx=5, pady=(0, 6))

        entry_sub_frame = tk.Frame(name_edit_frame)
        entry_sub_frame.pack(fill="x")

        self.filename_entry = tk.Entry(
            entry_sub_frame,
            textvariable=self.custom_filename_var,
            font=("Microsoft JhengHei", 9),
            relief="solid",
            bd=1
        )
        self.filename_entry.pack(side="left", fill="x", expand=True, padx=(0, 6), ipady=3)

        btn_apply_sel = tk.Button(
            entry_sub_frame,
            text="📌 套用反白選取",
            font=("Microsoft JhengHei", 8, "bold"),
            bg="#E8F5E9",
            fg="#2E7D32",
            relief="flat",
            cursor="hand2",
            command=self._apply_selected_text_to_filename
        )
        btn_apply_sel.pack(side="left", padx=2)

        btn_smart = tk.Button(
            entry_sub_frame,
            text="🪄 智慧精簡",
            font=("Microsoft JhengHei", 8, "bold"),
            bg="#E3F2FD",
            fg="#1565C0",
            relief="flat",
            cursor="hand2",
            command=self._apply_smart_title
        )
        btn_smart.pack(side="left", padx=2)

        self.btn_trad = tk.Button(
            entry_sub_frame,
            text="🀄 轉繁體",
            font=("Microsoft JhengHei", 8),
            bg="#FFF8E1",
            fg="#F57F17",
            relief="flat",
            cursor="hand2",
            command=self._toggle_traditional_title
        )
        self.btn_trad.pack(side="left", padx=2)

        btn_reset = tk.Button(
            entry_sub_frame,
            text="🔄 原始標題",
            font=("Microsoft JhengHei", 8),
            bg="#F5F5F5",
            fg="#616161",
            relief="flat",
            cursor="hand2",
            command=self._reset_original_title
        )
        btn_reset.pack(side="left", padx=2)

        bottom_hint_frame = tk.Frame(name_edit_frame)
        bottom_hint_frame.pack(fill="x", pady=(3, 0))

        hint_lbl = tk.Label(
            bottom_hint_frame,
            text="💡 提示：可直接用滑鼠反白選取上方標題文字並點擊「📌 套用反白選取」；若不需要數字 ID 可保持取消勾選。",
            font=("Microsoft JhengHei", 8),
            fg="#666666",
            anchor="w"
        )
        hint_lbl.pack(side="left")

        chk_append_id = tk.Checkbutton(
            bottom_hint_frame,
            text="附加影片 ID（例：[1257571879...]）",
            variable=self.append_video_id,
            font=("Microsoft JhengHei", 8),
            fg="#555555"
        )
        chk_append_id.pack(side="right")
        
        # 若偵測到章節，顯示分割選項
        if chapters:
            chapter_frame = tk.Frame(self.list_frame.scrollable_frame, pady=5, padx=5)
            chapter_frame.pack(fill="x", anchor="w")
            
            self.split_by_chapters.set(False)  # 每次解析重置
            chk = tk.Checkbutton(
                chapter_frame,
                text=f"✂️ 依章節分割為多個檔案（偵測到 {len(chapters)} 個章節）",
                variable=self.split_by_chapters,
                font=("Microsoft JhengHei", 10, "bold"),
                fg="#7B1FA2",
                command=self._on_chapter_split_toggle
            )
            chk.pack(side="left", padx=5)
            
            # 章節清單預覽
            self.chapter_preview_label = tk.Label(
                self.list_frame.scrollable_frame,
                text=self._build_chapter_preview(chapters),
                justify="left",
                font=("Microsoft JhengHei", 8),
                fg="#555555",
                wraplength=700
            )
            self.chapter_preview_label.pack(fill="x", padx=15, pady=(0, 5))

        # 若偵測到字幕，顯示字幕選項
        if subs_map:
            sub_frame = tk.Frame(self.list_frame.scrollable_frame, pady=5, padx=5)
            sub_frame.pack(fill="x", anchor="w")
            
            self.download_subtitles.set(False)
            chk_sub = tk.Checkbutton(
                sub_frame,
                text="💬 同步下載字幕 (.srt)：",
                variable=self.download_subtitles,
                font=("Microsoft JhengHei", 10, "bold"),
                fg="#00796B"
            )
            chk_sub.pack(side="left", padx=5)
            
            lang_options = list(subs_map.keys())
            default_choice = lang_options[0]
            for opt in lang_options:
                if any(x in opt for x in ["繁體中文", "zh-Hant", "zh-TW"]):
                    default_choice = opt
                    break
                elif any(x in opt for x in ["簡體中文", "zh-Hans"]):
                    default_choice = opt
                elif any(x in opt for x in ["英文", "[en]"]):
                    default_choice = opt
                    
            self.selected_sub_lang.set(default_choice)
            self.sub_lang_combo = ttk.Combobox(
                sub_frame,
                textvariable=self.selected_sub_lang,
                values=lang_options,
                state="readonly",
                width=24,
                font=("Microsoft JhengHei", 9)
            )
            self.sub_lang_combo.pack(side="left", padx=5)
            
            sub_only_btn = tk.Button(
                sub_frame,
                text="📥 僅下載此字幕",
                font=("Microsoft JhengHei", 9, "bold"),
                bg="#009688",
                fg="white",
                relief="flat",
                cursor="hand2",
                command=self.download_subtitles_only
            )
            sub_only_btn.pack(side="left", padx=8)
        else:
            no_sub_label = tk.Label(
                self.list_frame.scrollable_frame,
                text="💬 本影片未提供字幕",
                font=("Microsoft JhengHei", 9),
                fg="gray"
            )
            no_sub_label.pack(anchor="w", padx=15, pady=(2, 5))
        
        self.update_progress_ui(0, "解析完成！請確認資訊後點擊「開始下載」", "green")
        self.download_btn.config(state="normal")
        
        # 強制更新捲動區域，解決預覽消失問題
        self.root.after(100, lambda: self.list_frame.canvas.configure(scrollregion=self.list_frame.canvas.bbox("all")))

    def _build_chapter_preview(self, chapters):
        """建立章節預覽文字"""
        parts = []
        for i, ch in enumerate(chapters[:5]):  # 最多預覽前5個
            start = int(ch.get('start_time', 0))
            h, rem = divmod(start, 3600)
            m, s = divmod(rem, 60)
            t = f"{h:02d}:{m:02d}:{s:02d}" if h else f"{m:02d}:{s:02d}"
            parts.append(f"{i+1}. {t} {ch.get('title', '')}")
        if len(chapters) > 5:
            parts.append(f"... 共 {len(chapters)} 個章節")
        return "  |  ".join(parts)

    def _on_chapter_split_toggle(self):
        """章節分割勾選框切換時的提示"""
        if self.split_by_chapters.get():
            self.update_progress_ui(0, f"✅ 下載後將自動分割為 {len(self.current_chapters)} 個章節檔案", "purple")
        else:
            self.update_progress_ui(0, "解析完成！請確認資訊後點擊「開始下載」", "green")


    def show_playlist(self, page=0):
        title = self.video_info.get('title', '播放清單')
        total_items = len(self.playlist_all_entries)
        total_pages = math.ceil(total_items / 50)
        self.playlist_current_page = page
        
        # 當總數超過 50 筆且具有分頁時，自動動態顯示「本頁全部勾選」與「本頁全部取消」
        if total_items > 50:
            self.select_page_btn.pack(side="left", padx=5, after=self.deselect_all_btn)
            self.deselect_page_btn.pack(side="left", padx=5, after=self.select_page_btn)
        else:
            self.select_page_btn.pack_forget()
            self.deselect_page_btn.pack_forget()
        
        self.title_label.config(text=f"【播放清單】\n{title} (共 {total_items} 部影片)")
        self.page_label.config(text=f"第 {page + 1} / {total_pages} 頁")
        
        # 控制翻頁按鈕可用性
        self.prev_btn.config(state="normal" if page > 0 else "disabled")
        self.next_btn.config(state="normal" if page < total_pages - 1 else "disabled")
        
        for widget in self.list_frame.scrollable_frame.winfo_children():
            widget.destroy()
            
        self.select_btn_frame.pack(pady=3)
        self.list_frame.pack(fill="both", expand=True, padx=10, pady=5)
        try:
            self.list_frame.scrollbar.pack(side="right", fill="y") # 確保捲軸在清單模式下出現
        except:
            pass
        
        start_idx = page * 50
        end_idx = min(start_idx + 50, total_items)
        
        # 開始漸進式渲染
        self.update_progress_ui(0, "正在載入清單項目...", "blue")
        self._render_batch(start_idx, end_idx, start_idx)

    def _render_batch(self, start, end, current):
        # 每次渲染 5 筆
        batch_size = 5
        batch_end = min(current + batch_size, end)
        
        for i in range(current, batch_end):
            entry = self.playlist_all_entries[i]
            var = self.playlist_all_vars[i]
            
            row_frame = tk.Frame(self.list_frame.scrollable_frame, pady=3)
            row_frame.pack(fill="x", anchor="w")
            
            chk = tk.Checkbutton(row_frame, variable=var, command=self.update_selection_count)
            chk.pack(side="left", padx=5)
            
            status_lbl = tk.Label(row_frame, text="⏳ 等待下載", fg="gray", font=("Microsoft JhengHei", 9, "bold"), width=14, anchor="w")
            status_lbl.pack(side="left", padx=5)
            if hasattr(self, 'playlist_status_labels') and len(self.playlist_status_labels) > i:
                self.playlist_status_labels[i] = status_lbl
                
            thumb_label = tk.Label(row_frame, text="等候中", bg="#e0e0e0", width=14, height=3)
            thumb_label.pack(side="left", padx=5)
            
            dur_str = self.format_duration(entry.get('duration'))
            title_text = entry.get('title', f'影片 {i+1}')
            txt_label = tk.Label(row_frame, text=f"{i+1}. {title_text}\n時間: {dur_str.strip() if dur_str else '未知'}", justify="left", wraplength=450, font=("Microsoft JhengHei", 10))
            txt_label.pack(side="left", anchor="w")
            
            if HAS_PIL:
                url = entry.get('thumbnail')
                if not url and entry.get('thumbnails'):
                    url = entry['thumbnails'][0].get('url')
                if url:
                    threading.Thread(target=self.load_thumbnail, args=(url, thumb_label), daemon=True).start()

        self.update_selection_count()
        
        if batch_end < end:
            # 繼續下一批
            self.root.after(10, lambda: self._render_batch(start, end, batch_end))
        else:
            self.update_progress_ui(0, "解析完成！您可以切換分頁進行勾選。", "green")
            self.download_btn.config(state="normal")

    def prev_page(self):
        if self.playlist_current_page > 0:
            self.show_playlist(self.playlist_current_page - 1)

    def next_page(self):
        total_pages = math.ceil(len(self.playlist_all_entries) / 50)
        if self.playlist_current_page < total_pages - 1:
            self.show_playlist(self.playlist_current_page + 1)

    def load_thumbnail(self, url, label):
        try:
            req = urllib.request.Request(url, headers={'User-Agent': 'Mozilla/5.0'})
            raw_data = urllib.request.urlopen(req, timeout=5).read()
            im = Image.open(io.BytesIO(raw_data))
            im.thumbnail((100, 56))
            photo = ImageTk.PhotoImage(im)
            self.root.after(0, lambda: self._set_image(label, photo))
        except Exception:
            pass
            
    def _set_image(self, label, photo):
        label.config(image=photo, text="", width=100, height=56)
        label.image = photo

    def update_progress_ui(self, value, text, color="blue"):
        self.progress_bar['value'] = value
        self.status_label.config(text=text, fg=color)

    def progress_hook(self, d):
        # 攔截下載封包，實現暫停與取消
        while self.is_paused:
            if self.is_cancelled:
                raise ValueError("USER_CANCELLED")
            time.sleep(0.5)
            
        if self.is_cancelled:
            raise ValueError("USER_CANCELLED")

        if d['status'] == 'downloading':
            downloaded = d.get('downloaded_bytes', 0)
            total = d.get('total_bytes') or d.get('total_bytes_estimate', 0)
            percent_val = (downloaded / total * 100) if total > 0 else 0.0
            
            ansi_escape = re.compile(r'\x1B(?:[@-Z\\-_]|\[[0-?]*[ -/]*[@-~])')
            percent_str = ansi_escape.sub('', d.get('_percent_str', f'{percent_val:.1f}%')).strip()
            speed = ansi_escape.sub('', d.get('_speed_str', 'N/A')).strip()
            eta = ansi_escape.sub('', d.get('_eta_str', 'N/A')).strip()
            
            threads_limit = self.threads_choice.get() if hasattr(self, 'threads_choice') else 1
            if self.is_playlist and threads_limit > 1:
                pass
            else:
                self.root.after(0, lambda: self.update_progress_ui(percent_val, f"下載進度: {percent_str} (速度: {speed}, 剩餘: {eta})", "blue"))
            
        elif d['status'] == 'finished':
            threads_limit = self.threads_choice.get() if hasattr(self, 'threads_choice') else 1
            if not (self.is_playlist and threads_limit > 1):
                self.root.after(0, lambda: self.update_progress_ui(100.0, "單檔下載完成！正在合併影像或轉檔... (此階段無法暫停)", "orange"))

    def make_progress_hook(self, idx):
        def hook(d):
            self.item_progress_hook(idx, d)
        return hook

    def item_progress_hook(self, idx, d):
        while self.is_paused:
            if self.is_cancelled:
                raise ValueError("USER_CANCELLED")
            time.sleep(0.5)
            
        if self.is_cancelled:
            raise ValueError("USER_CANCELLED")

        if d['status'] == 'downloading':
            downloaded = d.get('downloaded_bytes', 0)
            total = d.get('total_bytes') or d.get('total_bytes_estimate', 0)
            percent_val = (downloaded / total * 100) if total > 0 else 0.0
            
            if self.is_playlist and hasattr(self, 'playlist_status_labels') and len(self.playlist_status_labels) > idx:
                lbl = self.playlist_status_labels[idx]
                if lbl and lbl.winfo_exists():
                    self.root.after(0, lambda: lbl.config(text=f"⚡ 下載中 ({percent_val:.1f}%)", fg="blue"))
                    
            threads_limit = self.threads_choice.get() if hasattr(self, 'threads_choice') else 1
            if self.is_playlist and threads_limit == 1:
                ansi_escape = re.compile(r'\x1B(?:[@-Z\\-_]|\[[0-?]*[ -/]*[@-~])')
                percent_str = ansi_escape.sub('', d.get('_percent_str', f'{percent_val:.1f}%')).strip()
                speed = ansi_escape.sub('', d.get('_speed_str', 'N/A')).strip()
                eta = ansi_escape.sub('', d.get('_eta_str', 'N/A')).strip()
                cur_idx = getattr(self, 'current_download_index', 0) + 1
                tot_cnt = getattr(self, 'total_download_count', 1)
                self.root.after(0, lambda: self.update_progress_ui(
                    percent_val, 
                    f"({cur_idx}/{tot_cnt}) 下載進度: {percent_str} (速度: {speed}, 剩餘: {eta})", 
                    "blue"
                ))
            elif not self.is_playlist:
                ansi_escape = re.compile(r'\x1B(?:[@-Z\\-_]|\[[0-?]*[ -/]*[@-~])')
                percent_str = ansi_escape.sub('', d.get('_percent_str', f'{percent_val:.1f}%')).strip()
                speed = ansi_escape.sub('', d.get('_speed_str', 'N/A')).strip()
                eta = ansi_escape.sub('', d.get('_eta_str', 'N/A')).strip()
                self.root.after(0, lambda: self.update_progress_ui(
                    percent_val, 
                    f"下載進度: {percent_str} (速度: {speed}, 剩餘: {eta})", 
                    "blue"
                ))
            
        elif d['status'] == 'finished':
            if self.is_playlist and hasattr(self, 'playlist_status_labels') and len(self.playlist_status_labels) > idx:
                lbl = self.playlist_status_labels[idx]
                if lbl and lbl.winfo_exists():
                    self.root.after(0, lambda: lbl.config(text="🔄 合併轉檔中...", fg="orange"))
            elif not self.is_playlist:
                self.root.after(0, lambda: self.update_progress_ui(100.0, "單檔下載完成！正在合併影像或轉檔... (此階段無法暫停)", "orange"))

    def start_download(self):
        save_dir = self.download_path.get()
        if not os.path.exists(save_dir):
            os.makedirs(save_dir)
            
        fmt = self.format_choice.get()
        quality = self.quality_combo.get()
        
        urls_to_download = []
        if self.is_playlist:
            selected_indices = [i for i, var in enumerate(self.playlist_all_vars) if var.get()]
                
            if not selected_indices:
                messagebox.showwarning("提示", "請至少在清單中勾選一部影片！")
                return
            
            entries = self.playlist_all_entries
            for i in selected_indices:
                vid_url = entries[i].get('url') or entries[i].get('webpage_url')
                if not vid_url:
                    vid_id = entries[i].get('id')
                    if vid_id:
                        vid_url = f"https://www.youtube.com/watch?v={vid_id}"
                if vid_url:
                    urls_to_download.append((i, vid_url))
        else:
            urls_to_download.append((0, self.url_entry.get().strip()))

        self.download_btn.config(state="disabled")
        self.analyze_btn.config(state="disabled")
        
        # 啟用控制按鈕並重置狀態
        self.is_cancelled = False
        self.is_paused = False
        self.pause_btn.config(state="normal", text="暫停", bg="SystemButtonFace")
        self.cancel_btn.config(state="normal")
        self.update_progress_ui(0, "準備開始下載...", "blue")
        
        threading.Thread(target=self.process_download, args=(urls_to_download, save_dir, fmt, quality), daemon=True).start()

    def process_download(self, items, save_dir, fmt, quality):
        threads_limit = self.threads_choice.get() if hasattr(self, 'threads_choice') else 1
        total = len(items)
        
        self.current_download_index = 0
        self.total_download_count = total
        self._downloaded_filepath = None
        
        # 先將所有被勾選的項目之狀態標記為「等待下載」
        if self.is_playlist and hasattr(self, 'playlist_status_labels'):
            for idx, _ in items:
                if idx < len(self.playlist_status_labels):
                    lbl = self.playlist_status_labels[idx]
                    if lbl and lbl.winfo_exists():
                        lbl.config(text="⏳ 等待下載", fg="gray")

        # 初始化 ydl_opts
        # 計算輸出模板 (支援單一影片自訂檔名、簡轉繁與 Windows 檔名長度及字元防護)
        custom_title = ""
        if not self.is_playlist and hasattr(self, 'custom_filename_var'):
            raw_custom = self.custom_filename_var.get().strip()
            if raw_custom:
                custom_title = raw_custom
                custom_title = re.sub(r'[\\/:*?"<>|\r\n]', '_', custom_title).strip()
                if len(custom_title) > 100:
                    custom_title = custom_title[:100].strip()

        use_id_tag = getattr(self, 'append_video_id', None) and self.append_video_id.get()
        id_suffix = " [%(id)s]" if use_id_tag else ""

        if custom_title:
            out_template = os.path.join(save_dir, f"{custom_title}{id_suffix}.%(ext)s")
        else:
            out_template = os.path.join(save_dir, f"%(title).100s{id_suffix}.%(ext)s")

        if fmt in ["mp4", "mkv"]:
            if "最高畫質" in quality:
                if fmt == "mkv":
                    format_str = 'bestvideo+bestaudio/best'
                else:
                    format_str = 'bestvideo[ext=mp4]+bestaudio[ext=m4a]/bestvideo+bestaudio/best'
            elif "1080" in quality:
                format_str = 'bestvideo[height<=1080][ext=mp4]+bestaudio[ext=m4a]/bestvideo[height<=1080]+bestaudio/best[height<=1080]/best'
            elif "720" in quality:
                format_str = 'bestvideo[height<=720][ext=mp4]+bestaudio[ext=m4a]/bestvideo[height<=720]+bestaudio/best[height<=720]/best'
            elif "480" in quality:
                format_str = 'bestvideo[height<=480][ext=mp4]+bestaudio[ext=m4a]/bestvideo[height<=480]+bestaudio/best[height<=480]/best'
            else:
                format_str = 'bestvideo[height<=360][ext=mp4]+bestaudio[ext=m4a]/bestvideo[height<=360]+bestaudio/best[height<=360]/best'
                
            ydl_opts = {
                'outtmpl': out_template,
                'windowsfilenames': True,
                'format': format_str,
                'merge_output_format': fmt,
                'ffmpeg_location': self.app_dir,
                'color': 'no_color',
                'nocheckcertificate': True,
                'no_warnings': True,
                'socket_timeout': 30,
                'user_agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120.0.0.0 Safari/537.36',
                'referer': 'https://www.facebook.com/',
            }
        elif fmt == "wav":
            ydl_opts = {
                'outtmpl': out_template,
                'windowsfilenames': True,
                'format': 'bestaudio/best',
                'postprocessors': [{
                    'key': 'FFmpegExtractAudio',
                    'preferredcodec': 'wav',
                }],
                'ffmpeg_location': self.app_dir,
                'color': 'no_color',
                'nocheckcertificate': True,
                'socket_timeout': 30,
                'user_agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120.0.0.0 Safari/537.36',
            }
        else:
            if "320" in quality:
                kbps = '320'
            elif "192" in quality:
                kbps = '192'
            else:
                kbps = '128'
                
            ydl_opts = {
                'outtmpl': out_template,
                'windowsfilenames': True,
                'format': 'bestaudio/best',
                'postprocessors': [{
                    'key': 'FFmpegExtractAudio',
                    'preferredcodec': 'mp3',
                    'preferredquality': kbps,
                }],
                'ffmpeg_location': self.app_dir,
                'color': 'no_color',
                'nocheckcertificate': True,
                'socket_timeout': 30,
                'user_agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120.0.0.0 Safari/537.36',
            }
            
        ydl_opts['noplaylist'] = True

        # 支援同步下載字幕
        if getattr(self, 'download_subtitles', None) and self.download_subtitles.get() and getattr(self, 'current_subtitles_map', None):
            sel_display = self.selected_sub_lang.get()
            sub_info = self.current_subtitles_map.get(sel_display)
            if sub_info:
                lang_code, is_auto = sub_info
                ydl_opts['writesubtitles'] = True
                if is_auto:
                    ydl_opts['writeautomaticsub'] = True
                ydl_opts['subtitleslangs'] = [lang_code]
                ydl_opts['subtitlesformat'] = 'srt'
                if 'postprocessors' not in ydl_opts:
                    ydl_opts['postprocessors'] = []
                ydl_opts['postprocessors'].insert(0, {
                    'key': 'FFmpegSubtitlesConvertor',
                    'format': 'srt'
                })

        # 定義單個項目的下載執行函數，回傳 (idx, success_status, err_msg, sub_skipped)
        def download_single_item(item_info):
            idx, url = item_info
            
            # 若已取消，直接回傳
            if self.is_cancelled:
                return idx, False, "使用者手動取消", False
                
            # 建立該項目的專屬配置
            item_opts = item_opts_base = ydl_opts.copy()
            if 'postprocessors' in ydl_opts:
                item_opts['postprocessors'] = list(ydl_opts['postprocessors'])
            item_opts['progress_hooks'] = [self.make_progress_hook(idx)]
            
            # 增加 Cookies 支援
            browser_choice = self.cookie_browser.get()
            use_cookies = False
            if browser_choice == "選擇 .txt 檔案...":
                cookie_file = self.cookie_file_path.get()
                if os.path.exists(cookie_file):
                    item_opts['cookiefile'] = cookie_file
                    use_cookies = True
            elif browser_choice != "無":
                item_opts['cookiesfrombrowser'] = (browser_choice,)
                use_cookies = True
                
            # 在 UI 上標記為「下載中」
            if self.is_playlist and hasattr(self, 'playlist_status_labels') and len(self.playlist_status_labels) > idx:
                lbl = self.playlist_status_labels[idx]
                if lbl and lbl.winfo_exists():
                    self.root.after(0, lambda: lbl.config(text="⚡ 連線下載中", fg="blue"))

            def _strip_subtitles_opts(opts):
                cleaned = opts.copy()
                for k in ('writesubtitles', 'writeautomaticsub', 'subtitleslangs', 'subtitlesformat'):
                    cleaned.pop(k, None)
                if 'postprocessors' in cleaned:
                    cleaned['postprocessors'] = [
                        pp for pp in cleaned['postprocessors']
                        if pp.get('key') != 'FFmpegSubtitlesConvertor'
                    ]
                return cleaned

            def _exec_ytdlp(opts):
                fp = None
                info = None
                with yt_dlp.YoutubeDL(opts) as ydl:
                    info = ydl.extract_info(url, download=True)
                    if info:
                        if 'requested_downloads' in info and info['requested_downloads']:
                            fp = info['requested_downloads'][0].get('filepath')
                        else:
                            fp = info.get('filepath') or ydl.prepare_filename(info)
                return info, fp

            # 連線與下載
            download_info = None
            filepath = None
            err_msg = ""
            sub_skipped = False
            current_opts = item_opts
            try:
                download_info, filepath = _exec_ytdlp(current_opts)
                ret_code = 0
            except Exception as e:
                err_str = str(e)
                ret_code = -1
                err_msg = err_str

                # 智慧容錯 1：如果是 YouTube 且 Cookies 下載階段報錯，嘗試不帶 Cookies 重試
                if use_cookies and ("youtube.com" in url or "youtu.be" in url) and ("cookie" in err_str.lower() or "dpapi" in err_str.lower() or "not copy" in err_str.lower()):
                    try:
                        current_opts = current_opts.copy()
                        current_opts.pop('cookiesfrombrowser', None)
                        current_opts.pop('cookiefile', None)
                        download_info, filepath = _exec_ytdlp(current_opts)
                        ret_code = 0
                        err_msg = ""
                    except Exception as ex:
                        err_str = str(ex)
                        err_msg = err_str

                # 智慧容錯 2：若啟用字幕下載且遇到字幕抓取失敗 / HTTP 429 限制，自動略過字幕並繼續下載影片
                err_low = err_str.lower()
                has_sub_enabled = bool(current_opts.get('writesubtitles') or current_opts.get('writeautomaticsub'))
                is_sub_or_429_err = ("subtitle" in err_low) or ("429" in err_low) or ("too many requests" in err_low)
                if ret_code != 0 and not self.is_cancelled and has_sub_enabled and is_sub_or_429_err:
                    try:
                        if self.is_playlist and hasattr(self, 'playlist_status_labels') and len(self.playlist_status_labels) > idx:
                            lbl = self.playlist_status_labels[idx]
                            if lbl and lbl.winfo_exists():
                                self.root.after(0, lambda: lbl.config(text="⚠️ 字幕受限，改下載影片", fg="orange"))
                        elif not self.is_playlist:
                            self.root.after(0, lambda: self.update_progress_ui(0, "字幕受 YouTube 限制 (429)，已自動略過字幕繼續下載影片...", "orange"))
                        no_sub_opts = _strip_subtitles_opts(current_opts)
                        download_info, filepath = _exec_ytdlp(no_sub_opts)
                        ret_code = 0
                        err_msg = ""
                        sub_skipped = True
                    except Exception as ex2:
                        ret_code = -1
                        err_msg = str(ex2)
                    
            if ret_code == 0 and filepath and os.path.exists(filepath):
                # 取得實際下載的視訊解析度高度 (height)
                actual_height = None
                if download_info:
                    if 'requested_downloads' in download_info and download_info['requested_downloads']:
                        req_dl = download_info['requested_downloads'][0]
                        actual_height = req_dl.get('height')
                    if not actual_height and 'requested_formats' in download_info:
                        for rf in download_info['requested_formats']:
                            if rf.get('vcodec') != 'none' and rf.get('height'):
                                actual_height = rf.get('height')
                                break
                    if not actual_height:
                        actual_height = download_info.get('height')

                # 標記為「已完成」
                res_parts = []
                if actual_height:
                    res_parts.append(f"{actual_height}p")
                if sub_skipped:
                    res_parts.append("略過字幕")
                res_tag = f" ({', '.join(res_parts)})" if res_parts else ""
                if self.is_playlist and hasattr(self, 'playlist_status_labels') and len(self.playlist_status_labels) > idx:
                    lbl = self.playlist_status_labels[idx]
                    if lbl and lbl.winfo_exists():
                        self.root.after(0, lambda t=res_tag: lbl.config(text=f"✅ 已完成{t}", fg="green"))
                if not self.is_playlist:
                    self._downloaded_filepath = filepath
                    self._downloaded_resolution = actual_height
                    
                # 下載成功後，主動檢查並清理該影片先前中斷或不同格式遺留的 .part 暫存檔
                try:
                    vid_id = download_info.get('id') if download_info else None
                    if vid_id and os.path.exists(save_dir):
                        for item_name in os.listdir(save_dir):
                            if vid_id in item_name and (item_name.endswith('.part') or item_name.endswith('.ytdl')):
                                part_file = os.path.join(save_dir, item_name)
                                try:
                                    if os.path.isfile(part_file):
                                        os.remove(part_file)
                                except Exception:
                                    pass
                except Exception:
                    pass

                return idx, True, None, sub_skipped
            else:
                # 標記為「失敗」
                if self.is_playlist and hasattr(self, 'playlist_status_labels') and len(self.playlist_status_labels) > idx:
                    lbl = self.playlist_status_labels[idx]
                    if lbl and lbl.winfo_exists():
                        self.root.after(0, lambda: lbl.config(text="❌ 下載失敗", fg="red"))
                return idx, False, err_msg, False

        import concurrent.futures
        success_count = 0
        sub_skipped_count = 0
        failed_errors = []
        
        try:
            # 建立 ThreadPoolExecutor
            with concurrent.futures.ThreadPoolExecutor(max_workers=threads_limit) as executor:
                # 提交所有任務
                futures = {executor.submit(download_single_item, item): item for item in items}
                
                # 監聽完成情況
                for future in concurrent.futures.as_completed(futures):
                    idx, success, item_err, item_sub_skipped = future.result()
                    self.current_download_index += 1
                    if success:
                        success_count += 1
                        if item_sub_skipped:
                            sub_skipped_count += 1
                    elif item_err:
                        failed_errors.append(item_err)
                        
                    # 更新整體進度 UI
                    overall_percent = (self.current_download_index / total) * 100.0
                    if self.is_playlist:
                        if threads_limit > 1:
                            self.root.after(0, lambda p=overall_percent: self.update_progress_ui(
                                p, 
                                f"下載進度: ({self.current_download_index}/{total}) 已完成 {success_count} 部 (同時下載: {threads_limit})", 
                                "blue"
                            ))
                        else:
                            self.root.after(0, lambda p=overall_percent: self.progress_bar.config(value=p))
                    else:
                        self.root.after(0, lambda p=overall_percent: self.progress_bar.config(value=p))
                        
            # 下載完畢後的二次確認與後處理
            if self.is_cancelled:
                self.root.after(0, lambda: self.update_progress_ui(0, "下載任務已取消", "red"))
                self.root.after(0, lambda: messagebox.showinfo("取消", "已成功取消下載任務。\n(未完成的暫存檔已保留，未來重新下載可自動接續進度)"))
            else:
                # 章節分割邏輯
                if (self.split_by_chapters.get() and self.current_chapters
                        and not self.is_playlist and self._downloaded_filepath):
                    chapters_copy = list(self.current_chapters)
                    filepath_copy = self._downloaded_filepath
                    title_copy = custom_title if custom_title else (self.video_info.get('title', '影片') if self.video_info else '影片')
                    self.root.after(0, lambda: self.update_progress_ui(0, f"開始依章節分割 ({len(chapters_copy)} 個章節)...", "purple"))
                    self._split_by_chapters(filepath_copy, chapters_copy, title_copy, save_dir)
                else:
                    sub_warn_msg = ""
                    if sub_skipped_count > 0:
                        if total == 1:
                            sub_warn_msg = (
                                "\n\n⚠️ 字幕提醒：字幕因 YouTube 請求限制 (HTTP 429) 無法取得，"
                                "已自動略過字幕並順利完成影片下載。\n"
                                "（建議稍後再試，或在下方「Cookies 來源」選擇已登入瀏覽器後單獨下載字幕）"
                            )
                        else:
                            sub_warn_msg = (
                                f"\n\n⚠️ 字幕提醒：有 {sub_skipped_count} 部影片的字幕因 YouTube 請求限制 (HTTP 429) 無法取得，"
                                f"已自動略過字幕並順利完成影片下載。"
                            )

                    if success_count == total:
                        res_info = ""
                        if not self.is_playlist and hasattr(self, '_downloaded_resolution') and self._downloaded_resolution:
                            h = self._downloaded_resolution
                            if h <= 360 and ("最高" in quality or "1080" in quality or "720" in quality):
                                res_info = f"\n\n影片實際畫質：{h}p\n（⚠️ 提醒：來源伺服器目前最高僅開放 {h}p 串流）"
                            else:
                                res_info = f"\n\n影片畫質：{h}p"
                        self.root.after(0, lambda: self.update_progress_ui(100.0, f"所有任務皆已處理完成！({success_count}/{total})", "green"))
                        self.root.after(0, lambda msg=res_info, sw=sub_warn_msg: messagebox.showinfo("成功", f"全部下載完畢！\n共成功下載 {success_count} / {total} 部影音。{msg}{sw}\n\n儲存至：\n{save_dir}"))
                    elif success_count > 0:
                        self.root.after(0, lambda: self.update_progress_ui(100.0, f"下載處理完畢：部分成功 ({success_count}/{total})", "orange"))
                        self.root.after(0, lambda sw=sub_warn_msg: messagebox.showwarning("部分完成", f"下載處理完畢！\n共成功下載 {success_count} / {total} 部影音。\n（部分項目下載失敗，請檢查網路或稍後重試）{sw}\n\n儲存至：\n{save_dir}"))
                    else:
                        self.root.after(0, lambda: self.update_progress_ui(0, f"下載失敗 (0/{total})", "red"))
                        detail_msg = ""
                        if failed_errors:
                            detail_msg = f"\n\n詳細錯誤訊息：\n{failed_errors[0][:300]}"
                        self.root.after(0, lambda d=detail_msg: messagebox.showerror(
                            "下載失敗", 
                            f"所有選取的 {total} 部影音皆下載失敗！{d}\n\n可能原因：\n1. 影片有版權或地區限制\n2. 串流加密限制或需登入\n3. 網路連線異常或硬碟路徑異常"
                        ))
                    
        except Exception as e:
            err_str = str(e)
            if "USER_CANCELLED" in err_str:
                self.root.after(0, lambda: self.update_progress_ui(0, "下載任務已取消", "red"))
                self.root.after(0, lambda: messagebox.showinfo("取消", "已成功取消下載任務。\n(未完成的暫存檔已保留，未來重新下載可自動接續進度)"))
            else:
                self.root.after(0, lambda: self.update_progress_ui(0, "下載過程發生錯誤", "red"))
                self.root.after(0, lambda: messagebox.showerror("錯誤", f"下載失敗，可能是網路問題或影片遭版權封鎖：\n{err_str}"))
        finally:
            self.root.after(0, lambda: self.download_btn.config(state="normal"))
            self.root.after(0, lambda: self.analyze_btn.config(state="normal"))
            self.root.after(0, lambda: self.pause_btn.config(state="disabled", text="暫停", bg="SystemButtonFace"))
            self.root.after(0, lambda: self.cancel_btn.config(state="disabled"))
    def _sanitize_filename(self, name):
        """清除檔名中的非法字元"""
        return re.sub(r'[\\/:*?"<>|]', '_', name).strip()

    def _split_by_chapters(self, src_path, chapters, video_title, save_dir):
        """依章節將完整檔案分割為多個子檔案"""
        # 建立輸出子目錄
        safe_title = self._sanitize_filename(video_title)
        out_dir = os.path.join(save_dir, f"{safe_title}_chapters")
        os.makedirs(out_dir, exist_ok=True)
        
        ext = os.path.splitext(src_path)[1]  # 取得副檔名如 .mp4 .mp3
        ffmpeg_path = os.path.join(self.app_dir, 'ffmpeg.exe')
        total = len(chapters)
        errors = []
        
        for i, ch in enumerate(chapters):
            if self.is_cancelled:
                break
            start_sec = ch.get('start_time', 0)
            end_sec = ch.get('end_time', None)
            ch_title = self._sanitize_filename(ch.get('title', f'chapter_{i+1}'))
            out_name = f"{i+1:02d}_{ch_title}{ext}"
            out_path = os.path.join(out_dir, out_name)
            
            # 即時更新進度
            self.root.after(0, lambda idx=i: self.update_progress_ui(
                int(idx / total * 100),
                f"分割章節 {idx+1}/{total}：{chapters[idx].get('title', '')}",
                "purple"
            ))
            
            cmd = [ffmpeg_path, '-y', '-i', src_path, '-ss', str(start_sec)]
            if end_sec is not None:
                cmd += ['-to', str(end_sec)]
            cmd += ['-c', 'copy', out_path]
            
            try:
                result = subprocess.run(cmd, capture_output=True, text=True)
                if result.returncode != 0:
                    errors.append(f"章節 {i+1}: {result.stderr[-200:]}")
            except Exception as e:
                errors.append(f"章節 {i+1}: {str(e)}")
        
        # 完成後通知
        if errors:
            err_msg = '\n'.join(errors[:3])
            self.root.after(0, lambda: messagebox.showwarning(
                "部分章節分割失敗",
                f"以下章節分割時發生錯誤：\n{err_msg}\n\n成功的章節已儲存至：\n{out_dir}"
            ))
        else:
            self.root.after(0, lambda: self.update_progress_ui(100, f"章節分割完成！已分割 {total} 個章節", "green"))
            self.root.after(0, lambda: messagebox.showinfo(
                "章節分割完成",
                f"成功將影片分割為 {total} 個章節檔案！\n\n輸出資料夾：\n{out_dir}\n\n原始完整檔案已保留在：\n{save_dir}"
            ))

    def open_help_dialog(self):
        # 尋找說明檔優先順序：
        # 1. 外部目錄的使用說明.txt（手動解壓縮或自訂）
        # 2. 外部目錄的使用說明.md（開發環境）
        # 3. 內嵌於 EXE (sys._MEIPASS) 的使用說明.txt（綠色單檔模式）
        # 4. 內嵌於 EXE 的使用說明.md
        candidates = [
            os.path.join(self.app_dir, "使用說明.txt"),
            os.path.join(self.app_dir, "使用說明.md"),
            self.resource_path("使用說明.txt"),
            self.resource_path("使用說明.md"),
        ]
        
        content = ""
        for path in candidates:
            if path and os.path.exists(path):
                try:
                    with open(path, "r", encoding="utf-8") as f:
                        read_text = f.read()
                    if read_text and read_text.strip():
                        content = read_text
                        break
                except Exception:
                    continue
        
        if not content.strip():
            messagebox.showerror("找不到說明檔", "在程式目錄與內建模組中均找不到「使用說明.txt」或「使用說明.md」檔案。")
            return
            
        # 建立使用說明 Toplevel 視窗
        help_win = tk.Toplevel(self.root)
        help_win.title("📖 CYT_網路影音下載器 - 使用說明")
        help_win.geometry("680x580")
        help_win.resizable(True, True)
        help_win.transient(self.root)
        help_win.grab_set()
        
        # 視窗置中
        help_win.update_idletasks()
        w_win, h_win = 680, 580
        x = self.root.winfo_x() + (self.root.winfo_width() - w_win) // 2
        y = self.root.winfo_y() + (self.root.winfo_height() - h_win) // 2
        help_win.geometry(f"{w_win}x{h_win}+{x}+{y}")
        
        # 視窗容器
        main_frame = tk.Frame(help_win, bg="#F5F5F5", padx=15, pady=15)
        main_frame.pack(fill="both", expand=True)
        
        # 標題
        title_lbl = tk.Label(main_frame, text="📖 CYT_網路影音下載器 使用說明書", font=("Microsoft JhengHei", 14, "bold"), bg="#F5F5F5", fg="#1976D2")
        title_lbl.pack(anchor="w", pady=(0, 10))
        
        # 文字展示區 (加上 Scrollbar)
        text_frame = tk.Frame(main_frame, bg="white", bd=1, relief="solid")
        text_frame.pack(fill="both", expand=True, pady=5)
        
        scrollbar = tk.Scrollbar(text_frame)
        scrollbar.pack(side="right", fill="y")
        
        text_area = tk.Text(
            text_frame,
            font=("微軟正黑體", 10),
            wrap="char",
            spacing1=2,
            spacing2=2,
            spacing3=4,
            yscrollcommand=scrollbar.set,
            bd=0,
            padx=12,
            pady=10
        )
        text_area.pack(side="left", fill="both", expand=True)
        scrollbar.config(command=text_area.yview)
        
        # 寫入內容並設為唯讀
        text_area.insert(tk.END, content)
        text_area.config(state="disabled")
        
        # 關閉按鈕
        close_btn = tk.Button(main_frame, text="關閉說明", command=help_win.destroy, font=("Microsoft JhengHei", 10, "bold"), bg="#9E9E9E", fg="white", relief="flat", padx=15, pady=5, cursor="hand2")
        close_btn.pack(pady=(10, 0))

    def open_feedback_dialog(self):
        # 建立表單 Toplevel 視窗
        dialog = tk.Toplevel(self.root)
        dialog.title("💡 使用者回饋表單")
        dialog.geometry("480x430")
        dialog.resizable(False, False)
        dialog.transient(self.root)
        dialog.grab_set()
        
        # 視窗置中
        dialog.update_idletasks()
        x = self.root.winfo_x() + (self.root.winfo_width() // 2) - (dialog.winfo_width() // 2)
        y = self.root.winfo_y() + (self.root.winfo_height() // 2) - (dialog.winfo_height() // 2)
        dialog.geometry(f"+{x}+{y}")
        
        # 頂部裝飾條與文字
        top_bar = tk.Frame(dialog, bg="#FF9800", height=4)
        top_bar.pack(fill="x")
        
        tk.Label(dialog, text="💡 用戶問題回報與功能許願", font=("Microsoft JhengHei", 14, "bold"), fg="#333", pady=10).pack()
        
        # 表單容器
        form_frame = tk.Frame(dialog, padx=20, pady=10)
        form_frame.pack(fill="both", expand=True)
        
        # 姓名
        row1 = tk.Frame(form_frame)
        row1.pack(fill="x", pady=5)
        tk.Label(row1, text="您的稱呼：*", font=("Microsoft JhengHei", 10, "bold"), width=10, anchor="w").pack(side="left")
        name_entry = tk.Entry(row1, font=("Microsoft JhengHei", 10))
        name_entry.pack(side="left", fill="x", expand=True)
        
        # E-mail
        row2 = tk.Frame(form_frame)
        row2.pack(fill="x", pady=5)
        tk.Label(row2, text="聯絡信箱：", font=("Microsoft JhengHei", 10), width=10, anchor="w").pack(side="left")
        email_entry = tk.Entry(row2, font=("Microsoft JhengHei", 10))
        email_entry.pack(side="left", fill="x", expand=True)
        
        # 類別
        row3 = tk.Frame(form_frame)
        row3.pack(fill="x", pady=5)
        tk.Label(row3, text="回饋類別：", font=("Microsoft JhengHei", 10), width=10, anchor="w").pack(side="left")
        type_combo = ttk.Combobox(row3, values=["問題回報 🐛", "功能建議 💡", "其他 ✉️"], state="readonly", font=("Microsoft JhengHei", 9))
        type_combo.set("問題回報 🐛")
        type_combo.pack(side="left", fill="x", expand=True)
        
        # 內容
        row4 = tk.Frame(form_frame)
        row4.pack(fill="both", expand=True, pady=5)
        tk.Label(row4, text="詳細說明：*", font=("Microsoft JhengHei", 10, "bold"), width=10, anchor="nw").pack(side="left", pady=(3,0))
        content_text = tk.Text(row4, font=("Microsoft JhengHei", 10), height=8, wrap="word")
        content_text.pack(side="left", fill="both", expand=True)
        
        # 按鈕區
        btn_frame = tk.Frame(dialog, pady=15)
        btn_frame.pack(side="bottom", fill="x")
        
        def on_submit():
            name = name_entry.get().strip()
            email = email_entry.get().strip()
            feedback_type = type_combo.get()
            content = content_text.get("1.0", tk.END).strip()
            
            if not name:
                messagebox.showerror("錯誤", "「您的稱呼」為必填欄位！", parent=dialog)
                return
            if not content:
                messagebox.showerror("錯誤", "「詳細說明」為必填欄位！", parent=dialog)
                return
            if email and not re.match(r"[^@]+@[^@]+\.[^@]+", email):
                messagebox.showerror("錯誤", "請輸入格式正確的聯絡信箱！", parent=dialog)
                return
            
            confirm_msg = f"確認要送出回饋嗎？\n\n【您的稱呼】：{name}\n【聯絡信箱】：{email or '未提供'}\n【回饋類別】：{feedback_type}\n\n說明內容：\n{content}"
            if messagebox.askyesno("送出確認", confirm_msg, parent=dialog):
                self.send_feedback(name, email, feedback_type, content, dialog)
                
        tk.Button(btn_frame, text="🚀 送出回饋", bg="#4CAF50", fg="white", font=("Microsoft JhengHei", 11, "bold"), width=15, command=on_submit).pack(side="right", padx=30)
        tk.Button(btn_frame, text="取消", font=("Microsoft JhengHei", 11), width=10, command=dialog.destroy).pack(side="left", padx=30)

    def send_feedback(self, name, email, feedback_type, content, dialog):
        # 顯示發送中提示並鎖定按鈕
        dialog.title("正在發送...")
        self.update_progress_ui(0, "正在發送回饋資訊給開發者...", "blue")
        
        data = {
            "appName": "CYT_網路影音下載器",
            "userName": name,
            "email": email or "未提供",
            "type": feedback_type,
            "content": content,
            "os": "Windows"
        }
        
        def _send_thread():
            try:
                req_data = json.dumps(data).encode("utf-8")
                req = urllib.request.Request(
                    FEEDBACK_API_URL, 
                    data=req_data, 
                    headers={'Content-Type': 'application/json'},
                    method="POST"
                )
                
                with urllib.request.urlopen(req, timeout=10) as response:
                    res_body = response.read().decode("utf-8")
                    res_json = json.loads(res_body)
                    
                    if res_json.get("status") == "success":
                        self.root.after(0, lambda: self.update_progress_ui(0, "🎉 感謝您的寶貴回饋！送出成功！", "green"))
                        self.root.after(0, lambda: messagebox.showinfo("送出成功", "🎉 您的回饋已成功送達開發者！\n感謝您對 CYT_網路影音下載器的支持與建議！", parent=self.root))
                        self.root.after(0, dialog.destroy)
                    else:
                        err_msg = res_json.get("message", "未知錯誤")
                        self.root.after(0, lambda: self.update_progress_ui(0, f"❌ 送出失敗：{err_msg}", "red"))
                        self.root.after(0, lambda: messagebox.showerror("送出失敗", f"❌ 後台處理失敗：\n{err_msg}", parent=dialog))
            except Exception as e:
                err_msg = str(e)
                self.root.after(0, lambda: self.update_progress_ui(0, f"❌ 發送失敗：{err_msg}", "red"))
                self.root.after(0, lambda: messagebox.showerror("連線錯誤", f"❌ 無法連線至回饋後台伺服器！\n請檢查 API 網址是否正確且已公開發布。\n\n詳細錯誤資訊：\n{err_msg}", parent=dialog))
                
        threading.Thread(target=_send_thread, daemon=True).start()

class MCIPlayer:
    def __init__(self, alias="cyt_mp3_player"):
        try:
            self._mci = ctypes.windll.winmm.mciSendStringW
            self._get_error = ctypes.windll.winmm.mciGetErrorStringW
            self._available = True
        except Exception:
            self._available = False
        self._alias = alias
        self._is_open = False

    def _get_short_path(self, path):
        """MCI 對長路徑或含空格路徑支援較差，轉換為短路徑 (8.3 格式)"""
        buf = ctypes.create_unicode_buffer(512)
        ctypes.windll.kernel32.GetShortPathNameW(path, buf, 512)
        return buf.value

    def _send(self, cmd):
        if not self._available:
            return (0, "")
        buf = ctypes.create_unicode_buffer(256)
        res = self._mci(cmd, buf, 256, 0)
        return (res, buf.value.strip())

    def open(self, path):
        self.close()
        short_path = self._get_short_path(path)
        # 如果短路徑獲取失敗（例如檔案不存在），則使用原始路徑並加雙引號
        p = f'"{short_path}"' if short_path else f'"{path}"'
        
        res, _ = self._send(f'open {p} type mpegvideo alias {self._alias}')
        if res != 0:
            err_buf = ctypes.create_unicode_buffer(256)
            self._get_error(res, err_buf, 256)
            print(f"MCI Open Error: {err_buf.value}")
            return False
            
        self._send(f'set {self._alias} time format milliseconds')
        self._is_open = True
        return True

    def play(self):
        if self._is_open:
            self._send(f'play {self._alias}')

    def pause(self):
        if self._is_open:
            self._send(f'pause {self._alias}')

    def resume(self):
        if self._is_open:
            self._send(f'resume {self._alias}')

    def stop(self):
        if self._is_open:
            self._send(f'stop {self._alias}')
            self._send(f'seek {self._alias} to start')

    def seek(self, ms):
        if self._is_open:
            was_playing = self.get_mode() == "playing"
            self._send(f'seek {self._alias} to {int(ms)}')
            if was_playing:
                self._send(f'play {self._alias}')

    def get_position(self):
        try:
            _, val = self._send(f'status {self._alias} position')
            return int(val)
        except Exception:
            return 0

    def get_length(self):
        try:
            _, val = self._send(f'status {self._alias} length')
            return int(val)
        except Exception:
            return 0

    def get_mode(self):
        _, val = self._send(f'status {self._alias} mode')
        return val

    def set_volume(self, vol):
        """設定音量 0-1000；Windows MCI 使用 setaudio volume"""
        if self._is_open:
            self._send(f'setaudio {self._alias} volume to {int(vol)}')

    def close(self):
        if self._is_open:
            self._send(f'close {self._alias}')
            self._is_open = False


# ===========================================================================
# AudioEditorTab：整合音訊裁剪與合併，共享左側 MP3 檔案列表
# ===========================================================================
class AudioEditorTab:
    def __init__(self, parent, download_path_var):
        self.parent = parent
        self.download_path_var = download_path_var
        self.current_tab = "trim"
        self._folder_path = self.download_path_var.get()
        self._build_ui()

    def _build_ui(self):
        # 左側：檔案列表區
        self.left_frame = tk.Frame(self.parent, width=210)
        self.left_frame.pack(side="left", fill="y", padx=(10, 5), pady=10)
        self.left_frame.pack_propagate(False)

        tk.Label(self.left_frame, text="MP3 檔案列表", font=("Microsoft JhengHei", 11, "bold")).pack(anchor="w")

        folder_frame = tk.Frame(self.left_frame)
        folder_frame.pack(fill="x", pady=3)
        self.folder_entry = tk.Entry(folder_frame, state="readonly", font=("Microsoft JhengHei", 8))
        self.folder_entry.pack(side="left", fill="x", expand=True)
        tk.Button(folder_frame, text="選擇", command=self._browse_folder, font=("Microsoft JhengHei", 8)).pack(side="left", padx=2)
        tk.Button(folder_frame, text="開啟", command=self._open_folder, font=("Microsoft JhengHei", 8)).pack(side="left", padx=2)

        self.file_listbox = tk.Listbox(self.left_frame, font=("Microsoft JhengHei", 9), selectmode="single", activestyle="dotbox")
        self.file_listbox.pack(fill="both", expand=True, pady=5)
        self.file_listbox.bind("<<ListboxSelect>>", self._on_file_select)
        self.file_listbox.bind("<Double-Button-1>", self._on_file_double_click)

        # 重新整理與加入合併清單按鈕
        self.btn_refresh = tk.Button(self.left_frame, text="🔄 重新整理", command=self._refresh_list, font=("Microsoft JhengHei", 9))
        self.btn_refresh.pack(fill="x", pady=2)
        
        self.btn_add_merge = tk.Button(self.left_frame, text="➕ 加入合併清單", command=self._add_to_merge, bg="#4CAF50", fg="white", font=("Microsoft JhengHei", 10, "bold"))

        # 右側：控制區
        self.right_frame = tk.Frame(self.parent)
        self.right_frame.pack(side="left", fill="both", expand=True, padx=(5, 10), pady=10)

        # 頂部子分頁切換按鈕
        tab_selector = tk.Frame(self.right_frame)
        tab_selector.pack(fill="x", pady=(0, 10))

        self.btn_trim = tk.Button(tab_selector, text="✂️ 音訊無損裁剪", font=("Microsoft JhengHei", 10, "bold"),
                                  command=lambda: self.switch_tab("trim"), relief="flat", cursor="hand2", width=18, height=1)
        self.btn_trim.pack(side="left", padx=2)

        self.btn_merge = tk.Button(tab_selector, text="🔗 音訊多檔合併", font=("Microsoft JhengHei", 10, "bold"),
                                   command=lambda: self.switch_tab("merge"), relief="flat", cursor="hand2", width=18, height=1)
        self.btn_merge.pack(side="left", padx=2)

        # 內容容器
        self.content_frame = tk.Frame(self.right_frame)
        self.content_frame.pack(fill="both", expand=True)

        # 子功能模組
        self.trimmer_sub = MP3TrimmerSubFrame(self.content_frame, self)
        self.merger_sub = MP3MergerSubFrame(self.content_frame, self)

        self.switch_tab("trim")
        self._refresh_list()

    def _browse_folder(self):
        folder = filedialog.askdirectory(initialdir=self.download_path_var.get())
        if folder:
            self._folder_path = folder
            self._update_folder_entry(folder)
            self._refresh_list()

    def _open_folder(self):
        folder = self._folder_path or self.download_path_var.get()
        if folder and os.path.exists(folder):
            os.startfile(folder)
        else:
            messagebox.showerror("錯誤", "找不到指定的資料夾路徑。")

    def _update_folder_entry(self, path):
        self.folder_entry.config(state="normal")
        self.folder_entry.delete(0, tk.END)
        self.folder_entry.insert(0, path)
        self.folder_entry.config(state="readonly")

    def _refresh_list(self):
        folder = self._folder_path or self.download_path_var.get()
        self._folder_path = folder
        self._update_folder_entry(folder)
        self.file_listbox.delete(0, tk.END)
        if not folder or not os.path.exists(folder):
            return
        mp3_files = sorted([f for f in os.listdir(folder) if f.lower().endswith('.mp3')])
        for f in mp3_files:
            self.file_listbox.insert(tk.END, f)

    def _on_file_select(self, event=None):
        sel = self.file_listbox.curselection()
        if not sel:
            return
        filename = self.file_listbox.get(sel[0])
        full_path = os.path.join(self._folder_path, filename)
        
        if self.current_tab == "trim":
            self.trimmer_sub.load_file(full_path)
            
    def _on_file_double_click(self, event=None):
        sel = self.file_listbox.curselection()
        if not sel:
            return
        filename = self.file_listbox.get(sel[0])
        full_path = os.path.join(self._folder_path, filename)
        
        if self.current_tab == "merge":
            self.merger_sub._add_to_merge_from_path(full_path)

    def _add_to_merge(self):
        sel = self.file_listbox.curselection()
        if not sel:
            return
        for i in sel:
            filename = self.file_listbox.get(i)
            full_path = os.path.join(self._folder_path, filename)
            self.merger_sub._add_to_merge_from_path(full_path)

    def switch_tab(self, tab):
        self.trimmer_sub._stop()
        self.merger_sub._stop()
        self.current_tab = tab
        if tab == "trim":
            self.btn_trim.config(bg="#1976D2", fg="white")
            self.btn_merge.config(bg="#E0E0E0", fg="black")
            self.btn_add_merge.pack_forget()
            self.merger_sub.pack_forget()
            self.trimmer_sub.pack(fill="both", expand=True)
        else:
            self.btn_trim.config(bg="#E0E0E0", fg="black")
            self.btn_merge.config(bg="#1976D2", fg="white")
            self.btn_add_merge.pack(fill="x", pady=2)
            self.trimmer_sub.pack_forget()
            self.merger_sub.pack(fill="both", expand=True)


class MP3TrimmerSubFrame(tk.Frame):
    def __init__(self, parent, controller):
        super().__init__(parent)
        self.controller = controller
        self.download_path_var = controller.download_path_var
        self.player = MCIPlayer()
        self.current_file = None
        self.total_ms = 0
        self.is_playing = False
        self.is_paused = False
        self.start_time_str = tk.StringVar(value="0:00")
        self.end_time_str = tk.StringVar(value="0:00")
        self._update_job = None
        self._seeking = False
        self._preview_mode = False  
        self._loop_var = tk.BooleanVar(value=False)  
        self._build_ui()

    def _build_ui(self):
        right_frame = self

        # 檔名顯示
        self.file_label = tk.Label(right_frame, text="尚未選取檔案", font=("Microsoft JhengHei", 10, "bold"),
                                   fg="#1565C0", wraplength=480, justify="left")
        self.file_label.pack(anchor="w", pady=(0, 5))

        # 播放控制按鈕
        ctrl_frame = tk.Frame(right_frame)
        ctrl_frame.pack(anchor="w", pady=3)
        tk.Button(ctrl_frame, text="⏮ -5s", command=lambda: self._seek_relative(-5000),
                  font=("Microsoft JhengHei", 9), width=5).pack(side="left", padx=1)
        tk.Button(ctrl_frame, text="◀ -1s", command=lambda: self._seek_relative(-1000),
                  font=("Microsoft JhengHei", 9), width=5).pack(side="left", padx=1)
        self.play_btn = tk.Button(ctrl_frame, text="▶ 播放", command=self._toggle_play,
                                  font=("Microsoft JhengHei", 11, "bold"), bg="#4CAF50", fg="white", width=8, state="disabled")
        self.play_btn.pack(side="left", padx=4)
        self.stop_btn = tk.Button(ctrl_frame, text="⏹ 停止", command=self._stop,
                                  font=("Microsoft JhengHei", 11), width=7, state="disabled")
        self.stop_btn.pack(side="left", padx=2)
        tk.Button(ctrl_frame, text="+1s ▶", command=lambda: self._seek_relative(1000),
                  font=("Microsoft JhengHei", 9), width=5).pack(side="left", padx=1)
        tk.Button(ctrl_frame, text="+5s ⏭", command=lambda: self._seek_relative(5000),
                  font=("Microsoft JhengHei", 9), width=5).pack(side="left", padx=1)
        self.time_label = tk.Label(ctrl_frame, text="00:00 / 00:00", font=("Microsoft JhengHei", 11), fg="#333")
        self.time_label.pack(side="left", padx=10)

        # Canvas 進度條
        canvas_outer = tk.Frame(right_frame, bg="#aaaaaa", pady=1)
        canvas_outer.pack(fill="x", pady=(4, 0))
        self.trim_canvas = tk.Canvas(canvas_outer, height=26, bg="#e0e0e0",
                                     highlightthickness=0, cursor="hand2")
        self.trim_canvas.pack(fill="both", expand=True)
        self.trim_canvas.bind("<ButtonPress-1>", self._canvas_click)
        self.trim_canvas.bind("<B1-Motion>", self._canvas_drag)
        self.trim_canvas.bind("<ButtonRelease-1>", self._canvas_release)
        self.trim_canvas.bind("<Configure>", lambda e: self._draw_trim_canvas())

        # 色彩圖例
        legend_frame = tk.Frame(right_frame)
        legend_frame.pack(anchor="w", pady=(2, 2))
        for color, label in [("#81C784", "裁剪範圍"), ("#1976D2", "起點"), ("#E64A19", "終點"), ("#EF5350", "播放位置")]:
            tk.Frame(legend_frame, bg=color, width=12, height=12).pack(side="left", padx=2)
            tk.Label(legend_frame, text=label, font=("Microsoft JhengHei", 8), fg="#555").pack(side="left", padx=(0, 8))

        ttk.Separator(right_frame, orient="horizontal").pack(fill="x", pady=5)

        # 裁剪設定
        trim_lf = tk.LabelFrame(right_frame, text="✂️ 裁剪設定", font=("Microsoft JhengHei", 10, "bold"), padx=10, pady=6)
        trim_lf.pack(fill="x", pady=3)

        # 試聽與循環播放
        preview_row = tk.Frame(trim_lf)
        preview_row.pack(fill="x", pady=(2, 5))
        self.preview_btn = tk.Button(preview_row, text="▶ 播放標記區段", command=self._preview_section,
                                     font=("Microsoft JhengHei", 10, "bold"), bg="#7B1FA2", fg="white", state="disabled", width=14)
        self.preview_btn.pack(side="left", padx=(0, 5))
        
        self.preview_toggle_btn = tk.Button(preview_row, text="▶ 播放 / 暫停", command=self._preview_toggle,
                                            font=("Microsoft JhengHei", 10, "bold"), bg="#673AB7", fg="white", state="disabled", width=12)
        self.preview_toggle_btn.pack(side="left", padx=5)
        
        tk.Checkbutton(preview_row, text="🔁 循環播放", variable=self._loop_var,
                       font=("Microsoft JhengHei", 10), fg="#4A148C").pack(side="left")
        self.duration_label = tk.Label(preview_row, text="預計長度：0秒", font=("Microsoft JhengHei", 10, "bold"), fg="#E91E63")
        self.duration_label.pack(side="left", padx=15)
        ttk.Separator(trim_lf, orient="horizontal").pack(fill="x", pady=(0, 4))

        # 起點
        start_row = tk.Frame(trim_lf)
        start_row.pack(fill="x", pady=3)
        tk.Label(start_row, text="起點：", font=("Microsoft JhengHei", 11), width=5).pack(side="left")
        self.start_entry = tk.Entry(start_row, textvariable=self.start_time_str, width=10, font=("Microsoft JhengHei", 11))
        self.start_entry.pack(side="left", padx=4)
        tk.Button(start_row, text="◀ -0.1s", command=lambda: self._adjust('start', -0.1),
                  font=("Microsoft JhengHei", 9), width=6).pack(side="left", padx=2)
        tk.Button(start_row, text="+0.1s ▶", command=lambda: self._adjust('start', +0.1),
                  font=("Microsoft JhengHei", 9), width=6).pack(side="left", padx=2)
        tk.Button(start_row, text="📍 標記目前位置", command=self._mark_start,
                  font=("Microsoft JhengHei", 10), bg="#1976D2", fg="white").pack(side="left", padx=8)

        # 終點
        end_row = tk.Frame(trim_lf)
        end_row.pack(fill="x", pady=3)
        tk.Label(end_row, text="終點：", font=("Microsoft JhengHei", 11), width=5).pack(side="left")
        self.end_entry = tk.Entry(end_row, textvariable=self.end_time_str, width=10, font=("Microsoft JhengHei", 11))
        self.end_entry.pack(side="left", padx=4)
        tk.Button(end_row, text="◀ -0.1s", command=lambda: self._adjust('end', -0.1),
                  font=("Microsoft JhengHei", 9), width=6).pack(side="left", padx=2)
        tk.Button(end_row, text="+0.1s ▶", command=lambda: self._adjust('end', +0.1),
                  font=("Microsoft JhengHei", 9), width=6).pack(side="left", padx=2)
        tk.Button(end_row, text="📍 標記目前位置", command=self._mark_end,
                  font=("Microsoft JhengHei", 10), bg="#E64A19", fg="white").pack(side="left", padx=8)

        ttk.Separator(right_frame, orient="horizontal").pack(fill="x", pady=8)

        # 輸出設定
        self.out_folder_row = tk.Frame(right_frame)
        self.out_folder_row.pack(fill="x", pady=3)
        tk.Label(self.out_folder_row, text="儲存資料夾：", font=("Microsoft JhengHei", 10, "bold"), width=12, anchor="w").pack(side="left")
        self.out_folder_var = tk.StringVar()
        self.out_folder_entry = tk.Entry(self.out_folder_row, textvariable=self.out_folder_var, font=("Microsoft JhengHei", 10), state="readonly")
        self.out_folder_entry.pack(side="left", fill="x", expand=True, padx=(0, 5))
        tk.Button(self.out_folder_row, text="選擇", command=self._browse_out_folder, bg="#E91E63", fg="white", font=("Microsoft JhengHei", 9)).pack(side="left")

        out_frame = tk.Frame(right_frame)
        out_frame.pack(fill="x", pady=3)
        tk.Label(out_frame, text="新檔名：", font=("Microsoft JhengHei", 11)).pack(side="left")
        self.out_entry = tk.Entry(out_frame, font=("Microsoft JhengHei", 10), width=35)
        self.out_entry.pack(side="left", padx=5, fill="x", expand=True)
        tk.Label(out_frame, text=".mp3", font=("Microsoft JhengHei", 11)).pack(side="left")

        # 裁剪按鈕
        trim_btn_frame = tk.Frame(right_frame)
        trim_btn_frame.pack(pady=10)
        self.trim_btn = tk.Button(trim_btn_frame, text="✂️  裁剪並儲存新檔案", command=self._do_trim,
                                  font=("Microsoft JhengHei", 13, "bold"), bg="#E53935", fg="white",
                                  width=25, height=2, state="disabled")
        self.trim_btn.pack()

        self.trim_status = tk.Label(right_frame, text="", font=("Microsoft JhengHei", 10), fg="green")
        self.trim_status.pack()

    def _browse_out_folder(self):
        initial_dir = self.out_folder_var.get() or self.download_path_var.get()
        folder = filedialog.askdirectory(initialdir=initial_dir)
        if folder:
            is_writable = True
            test_file = os.path.join(folder, ".write_test")
            try:
                with open(test_file, "w") as f:
                    pass
                os.remove(test_file)
            except Exception:
                is_writable = False
            
            if not is_writable:
                messagebox.showerror("權限錯誤", "所選資料夾為唯讀或無寫入權限，請選擇其他儲存位置。")
            else:
                self.out_folder_var.set(folder)

    def load_file(self, path):
        folder = os.path.dirname(path)
        is_writable = True
        test_file = os.path.join(folder, ".write_test")
        try:
            with open(test_file, "w") as f:
                pass
            os.remove(test_file)
        except Exception:
            is_writable = False
            
        if is_writable:
            self.out_folder_var.set(folder)
        else:
            self.out_folder_var.set(self.download_path_var.get())
            
        self._load_file(path)

    def _load_file(self, path):
        self._stop()
        self.current_file = path
        self.player.open(path)
        self.total_ms = self.player.get_length()
        self.file_label.config(text=f"🎵 {os.path.basename(path)}")
        self.trim_canvas.delete("all")  
        self.time_label.config(text=f"00:00 / {self._fmt(self.total_ms)}")
        self.start_time_str.set("0:00.00")
        self.end_time_str.set(self._fmt_time_str(self.total_ms / 1000))
        self._draw_trim_canvas()
        base = os.path.splitext(os.path.basename(path))[0]
        self.out_entry.delete(0, tk.END)
        self.out_entry.insert(0, f"{base}_trim")
        self.play_btn.config(state="normal")
        self.stop_btn.config(state="normal")
        self.preview_btn.config(state="normal")
        self.preview_toggle_btn.config(state="normal")
        self.trim_btn.config(state="normal")
        self.trim_status.config(text="")

    def _toggle_play(self):
        if not self.current_file:
            return
        mode = self.player.get_mode()
        if mode == "playing":
            self.player.pause()
            self.play_btn.config(text="▶ 播放")
            self.is_paused = True
        elif mode == "paused":
            self.player.resume()
            self.play_btn.config(text="⏸ 暫停")
            self.is_paused = False
            self._preview_mode = False 
            self._start_update_loop()
        else:
            self.player.play()
            self.play_btn.config(text="⏸ 暫停")
            self.is_paused = False
            self._preview_mode = False 
            self._start_update_loop()

    def _stop(self):
        self.player.stop()
        self.play_btn.config(text="▶ 播放")
        self.preview_btn.config(text="▶ 播放標記區段")
        self.preview_toggle_btn.config(text="▶ 播放 / 暫停")
        self.is_paused = False
        if self.current_file:
            self.time_label.config(text=f"00:00 / {self._fmt(self.total_ms)}")
        if self._update_job:
            self.after_cancel(self._update_job)
            self._update_job = None
        self._draw_trim_canvas()

    def _start_update_loop(self):
        if self._update_job:
            self.after_cancel(self._update_job)
        self._do_update()

    def _do_update(self):
        mode = self.player.get_mode()
        if mode == "playing" and not self._seeking:
            pos = self.player.get_position()
            self.time_label.config(text=f"{self._fmt(pos)} / {self._fmt(self.total_ms)}")
            self._draw_trim_canvas(pos)
            if self._preview_mode:
                end_ms = int(self._parse_time(self.end_time_str.get()) * 1000)
                if pos >= end_ms:
                    if self._loop_var.get():
                        s_ms = int(self._parse_time(self.start_time_str.get()) * 1000)
                        self.player.seek(s_ms)
                    else:
                        self._stop()
                        self._preview_mode = False
                        return
        if mode in ("playing", "paused"):
            self._update_job = self.after(200, self._do_update)
            if self._preview_mode:
                if mode == "playing":
                    self.preview_toggle_btn.config(text="⏸ 暫停")
                else:
                    self.preview_toggle_btn.config(text="▶ 播放")
        else:
            self.play_btn.config(text="▶ 播放")
            self.preview_btn.config(text="▶ 播放標記區段")
            self.preview_toggle_btn.config(text="▶ 播放 / 暫停")
            self._preview_mode = False
            self._update_job = None

    def _ms_to_x(self, ms):
        w = self.trim_canvas.winfo_width()
        if self.total_ms <= 0 or w <= 0:
            return 0
        return int(ms / self.total_ms * w)

    def _x_to_ms(self, x):
        w = self.trim_canvas.winfo_width()
        if self.total_ms <= 0 or w <= 0:
            return 0
        ms = int(x / w * self.total_ms)
        return max(0, min(ms, self.total_ms))

    def _draw_trim_canvas(self, pos_ms=None):
        c = self.trim_canvas
        w = c.winfo_width()
        h = c.winfo_height()
        if w <= 1:
            return
        c.delete("all")
        c.create_rectangle(0, 0, w, h, fill="#d0d0d0", outline="")
        if self.total_ms > 0:
            s_sec = self._parse_time(self.start_time_str.get())
            e_sec = self._parse_time(self.end_time_str.get())
            xs = self._ms_to_x(int(s_sec * 1000))
            xe = self._ms_to_x(int(e_sec * 1000))
            c.create_rectangle(xs, 0, xe, h, fill="#81C784", outline="")
            dur = abs(e_sec - s_sec)
            self.duration_label.config(text=f"預計長度：{self._fmt_time_str(dur)}")
            c.create_rectangle(xs - 2, 0, xs + 2, h, fill="#1976D2", outline="")
            c.create_oval(xs - 6, h // 2 - 6, xs + 6, h // 2 + 6, fill="#1976D2", outline="white", width=1)
            c.create_rectangle(xe - 2, 0, xe + 2, h, fill="#E64A19", outline="")
            c.create_oval(xe - 6, h // 2 - 6, xe + 6, h // 2 + 6, fill="#E64A19", outline="white", width=1)
            if pos_ms is None:
                pos_ms = self.player.get_position() if self.player._is_open else 0
            xp = self._ms_to_x(pos_ms)
            c.create_rectangle(xp - 2, 0, xp + 2, h, fill="#EF5350", outline="")
            c.create_oval(xp - 5, 1, xp + 5, h - 1, fill="#EF5350", outline="white", width=1)

    def _canvas_click(self, event):
        self._seeking = True
        ms = self._x_to_ms(event.x)
        self.player.seek(ms)
        self.time_label.config(text=f"{self._fmt(ms)} / {self._fmt(self.total_ms)}")
        self._draw_trim_canvas(ms)

    def _canvas_drag(self, event):
        if self._seeking:
            ms = self._x_to_ms(event.x)
            self.player.seek(ms)
            self.time_label.config(text=f"{self._fmt(ms)} / {self._fmt(self.total_ms)}")
            self._draw_trim_canvas(ms)

    def _canvas_release(self, event):
        self._seeking = False

    def _seek_relative(self, delta_ms):
        if not self.player._is_open:
            return
        pos = self.player.get_position()
        new_pos = max(0, min(pos + delta_ms, self.total_ms))
        self.player.seek(new_pos)
        self.time_label.config(text=f"{self._fmt(new_pos)} / {self._fmt(self.total_ms)}")
        self._draw_trim_canvas(new_pos)

    def _mark_start(self):
        pos_ms = self.player.get_position() if self.player._is_open else 0
        self.start_time_str.set(self._fmt_time_str(pos_ms / 1000))
        self._draw_trim_canvas()

    def _mark_end(self):
        pos_ms = self.player.get_position() if self.player._is_open else self.total_ms
        self.end_time_str.set(self._fmt_time_str(pos_ms / 1000))
        self._draw_trim_canvas()

    def _parse_time(self, t_str):
        try:
            if ":" in t_str:
                parts = t_str.split(":")
                if len(parts) == 2:
                    return float(parts[0]) * 60 + float(parts[1])
            return float(t_str)
        except Exception:
            return 0.0

    def _fmt_time_str(self, sec):
        m = int(sec) // 60
        s = sec % 60
        return f"{m}:{s:05.2f}"

    def _adjust(self, target, delta):
        if target == 'start':
            cur = self._parse_time(self.start_time_str.get())
            val = max(0.0, round(cur + delta, 2))
            self.start_time_str.set(self._fmt_time_str(val))
        else:
            cur = self._parse_time(self.end_time_str.get())
            val = round(cur + delta, 2)
            self.end_time_str.set(self._fmt_time_str(val))
        self._draw_trim_canvas()

    def _preview_section(self):
        if not self.current_file:
            return
        s_sec = self._parse_time(self.start_time_str.get())
        e_sec = self._parse_time(self.end_time_str.get())
        if s_sec > e_sec:
            s_sec, e_sec = e_sec, s_sec
            self.start_time_str.set(self._fmt_time_str(s_sec))
            self.end_time_str.set(self._fmt_time_str(e_sec))
        s_ms = int(s_sec * 1000)
        e_ms = int(e_sec * 1000)
        if s_ms >= e_ms:
            return
        self._preview_mode = True
        self.player.seek(s_ms)
        self.player.play()
        self.play_btn.config(text="⏸ 暫停")
        self.preview_toggle_btn.config(text="⏸ 暫停")
        self._start_update_loop()

    def _preview_toggle(self):
        if not self.current_file:
            return
        mode = self.player.get_mode()
        if mode == "playing":
            self.player.pause()
            self.play_btn.config(text="▶ 播放")
            self.preview_toggle_btn.config(text="▶ 播放")
        elif mode == "paused":
            self.player.resume()
            self.play_btn.config(text="⏸ 暫停")
            self.preview_toggle_btn.config(text="⏸ 暫停")
            self._preview_mode = True 
            self._start_update_loop()

    def _do_trim(self):
        if not self.current_file:
            return
        s = self._parse_time(self.start_time_str.get())
        e = self._parse_time(self.end_time_str.get())
        if s >= e:
            messagebox.showerror("錯誤", "起點必須小於終點。")
            return
        base_out_name = self.out_entry.get().strip()
        if not base_out_name:
            messagebox.showerror("錯誤", "請輸入輸出檔名。")
            return

        out_name = base_out_name
        out_folder = self.out_folder_var.get() or self.download_path_var.get()
        out_path = os.path.join(out_folder, out_name + ".mp3")
        counter = 1
        while os.path.exists(out_path):
            out_name = f"{base_out_name}({counter})"
            out_path = os.path.join(out_folder, out_name + ".mp3")
            counter += 1
            
        if self.player.get_mode() == "playing":
            self.player.pause()
        self.trim_btn.config(state="disabled")
        self.trim_status.config(text="裁剪中，請稍候...", fg="blue")
        threading.Thread(target=self._run_ffmpeg, args=(self.current_file, out_path, s, e), daemon=True).start()

    def _run_ffmpeg(self, in_path, out_path, start_sec, end_sec):
        try:
            cmd = [
                ffmpeg_path, "-y",
                "-i", in_path,
                "-ss", str(start_sec),
                "-to", str(end_sec),
                "-c", "copy",
                out_path
            ]
            result = subprocess.run(cmd, capture_output=True, text=True, timeout=60)
            if result.returncode == 0:
                self.after(0, lambda: self.trim_status.config(
                    text=f"✅ 已成功儲存：{os.path.basename(out_path)}", fg="green"))
                self.after(0, self.controller._refresh_list)
            else:
                err = result.stderr[-300:] if result.stderr else "未知錯誤"
                self.after(0, lambda: self.trim_status.config(
                    text=f"❌ 裁剪失敗：{err}", fg="red"))
        except FileNotFoundError:
            self.after(0, lambda: messagebox.showerror(
                "ffmpeg 找不到",
                "找不到 ffmpeg 執行檔。\n請確認 ffmpeg 已安裝。"))
            self.after(0, lambda: self.trim_status.config(text="", fg="red"))
        except Exception as ex:
            err_msg = str(ex)
            self.after(0, lambda: self.trim_status.config(
                text=f"❌ 錯誤：{err_msg}", fg="red"))
        finally:
            self.after(0, lambda: self.trim_btn.config(state="normal"))

    @staticmethod
    def _fmt(ms):
        s = int(ms) // 1000
        return f"{s // 60:02d}:{s % 60:02d}"

    @staticmethod
    def _fmt_time_str(sec):
        m = int(sec) // 60
        s = sec % 60
        return f"{m}:{s:05.2f}"


class MP3MergerSubFrame(tk.Frame):
    def __init__(self, parent, controller):
        super().__init__(parent)
        self.controller = controller
        self.download_path_var = controller.download_path_var
        self.staged_files = []  
        self.staged_durations = []  
        self.total_ms = 0
        self.fade_var = tk.BooleanVar(value=False)
        self.fade_sec = tk.IntVar(value=3)
        
        self.fade_var.trace_add("write", lambda *args: self._update_total())
        self.fade_sec.trace_add("write", lambda *args: self._update_total())
        
        self._update_job = None
        self._seeking = False
        self._current_song_idx = -1
        self.players = [MCIPlayer(alias="merger_p1"), MCIPlayer(alias="merger_p2")]
        self.active_player_idx = 0
        self._next_song_triggered = False 
        self._build_ui()

    def _build_ui(self):
        mid_frame = tk.Frame(self, width=240)
        mid_frame.pack(side="left", fill="y", padx=5, pady=5)
        mid_frame.pack_propagate(False)
        
        tk.Label(mid_frame, text="1. 合併清單", font=("Microsoft JhengHei", 10, "bold")).pack(anchor="w")
        
        tk.Button(mid_frame, text="🧹 清除全部歌曲", command=self._clear_all, bg="#757575", fg="white").pack(side="bottom", fill="x", pady=2)
        tk.Button(mid_frame, text="🗑️ 移除選定歌曲", command=self._remove_from_merge, bg="#f44336", fg="white").pack(side="bottom", fill="x", pady=2)
        
        btn_grid = tk.Frame(mid_frame)
        btn_grid.pack(side="bottom", fill="x")
        tk.Button(btn_grid, text="🔼 上移", command=lambda: self._move_item(-1), width=10).pack(side="left", padx=2, expand=True, fill="x")
        tk.Button(btn_grid, text="🔽 下移", command=lambda: self._move_item(1), width=10).pack(side="left", padx=2, expand=True, fill="x")

        self.merge_listbox = tk.Listbox(mid_frame, font=("Microsoft JhengHei", 9))
        self.merge_listbox.pack(fill="both", expand=True, pady=5)
        
        right_frame = tk.Frame(self)
        right_frame.pack(side="left", fill="both", expand=True, padx=(5, 10), pady=5)
        
        tk.Label(right_frame, text="2. 預覽與輸出", font=("Microsoft JhengHei", 10, "bold")).pack(anchor="w")

        ctrl_frame = tk.Frame(right_frame)
        ctrl_frame.pack(fill="x", pady=5)
        tk.Button(ctrl_frame, text="⏮ -5s", command=lambda: self._seek_relative(-5000)).pack(side="left", padx=1)
        tk.Button(ctrl_frame, text="◀ -1s", command=lambda: self._seek_relative(-1000)).pack(side="left", padx=1)
        self.play_btn = tk.Button(ctrl_frame, text="▶ 播放合併效果", command=self._toggle_play, bg="#2196F3", fg="white", width=15)
        self.play_btn.pack(side="left", padx=5)
        tk.Button(ctrl_frame, text="⏹ 停止", command=self._stop).pack(side="left", padx=2)
        tk.Button(ctrl_frame, text="+1s ▶", command=lambda: self._seek_relative(1000)).pack(side="left", padx=1)
        tk.Button(ctrl_frame, text="+5s ⏭", command=lambda: self._seek_relative(5000)).pack(side="left", padx=1)

        self.time_label = tk.Label(right_frame, text="00:00 / 00:00", font=("Microsoft JhengHei", 10))
        self.time_label.pack(pady=2)

        canvas_outer = tk.Frame(right_frame, bg="#888", pady=1)
        canvas_outer.pack(fill="x", pady=5)
        self.merge_canvas = tk.Canvas(canvas_outer, height=35, bg="#eee", highlightthickness=0, cursor="hand2")
        self.merge_canvas.pack(fill="both", expand=True)
        self.merge_canvas.bind("<ButtonPress-1>", self._canvas_click)
        self.merge_canvas.bind("<Configure>", lambda e: self._draw_canvas())

        self.out_folder_row = tk.Frame(right_frame)
        self.out_folder_row.pack(fill="x", pady=5)
        tk.Label(self.out_folder_row, text="儲存資料夾：", font=("Microsoft JhengHei", 10, "bold"), width=12, anchor="w").pack(side="left")
        self.out_folder_var = tk.StringVar(value=self.download_path_var.get())
        self.out_folder_entry = tk.Entry(self.out_folder_row, textvariable=self.out_folder_var, font=("Microsoft JhengHei", 10), state="readonly")
        self.out_folder_entry.pack(side="left", fill="x", expand=True, padx=(0, 5))
        tk.Button(self.out_folder_row, text="選擇", command=self._browse_out_folder, bg="#E91E63", fg="white", font=("Microsoft JhengHei", 9)).pack(side="left")

        tk.Label(right_frame, text="合併後檔名：").pack(anchor="w", pady=(5, 0))
        self.out_entry = tk.Entry(right_frame)
        self.out_entry.pack(fill="x", pady=5)
        self.out_entry.insert(0, "merged_audio")

        fade_frame = tk.Frame(right_frame)
        fade_frame.pack(fill="x", pady=5)
        tk.Checkbutton(fade_frame, text="✨ 啟用融合效果 (Crossfade)", variable=self.fade_var, 
                       font=("Microsoft JhengHei", 10, "bold"), fg="#1976D2").pack(side="left")
        tk.Label(fade_frame, text="  融合秒數：").pack(side="left")
        tk.Spinbox(fade_frame, from_=1, to=5, textvariable=self.fade_sec, width=5).pack(side="left")
        
        self.merge_btn = tk.Button(right_frame, text="🚀 開始合併所有歌曲", command=self._do_merge, 
                                   bg="#4CAF50", fg="white", font=("Microsoft JhengHei", 12, "bold"), height=2)
        self.merge_btn.pack(fill="x", pady=10)
        
        self.status_label = tk.Label(right_frame, text="", fg="blue")
        self.status_label.pack()

    def _refresh_src_list(self):
        pass

    def _browse_out_folder(self):
        initial_dir = self.out_folder_var.get() or self.download_path_var.get()
        folder = filedialog.askdirectory(initialdir=initial_dir)
        if folder:
            is_writable = True
            test_file = os.path.join(folder, ".write_test")
            try:
                with open(test_file, "w") as f:
                    pass
                os.remove(test_file)
            except Exception:
                is_writable = False
            
            if not is_writable:
                messagebox.showerror("權限錯誤", "所選資料夾為唯讀或無寫入權限，請選擇其他儲存位置。")
            else:
                self.out_folder_var.set(folder)

    def _add_to_merge_from_path(self, fpath):
        fname = os.path.basename(fpath)
        unique_alias = f"info_{int(time.time()*1000)}"
        temp_player = MCIPlayer(alias=unique_alias)
        if temp_player.open(fpath):
            dur = temp_player.get_length()
            temp_player.close()
            self.staged_files.append(fpath)
            self.staged_durations.append(dur)
            self.merge_listbox.insert(tk.END, f"[{self._fmt_ms(dur)}] {fname}")
            self._update_total()
            self._update_out_filename()
        else:
            messagebox.showwarning("警告", "檔案無法讀取資訊。")

    def _remove_from_merge(self):
        sel = self.merge_listbox.curselection()
        if not sel: return
        idx = sel[0]
        self._stop()
        self.staged_files.pop(idx)
        self.staged_durations.pop(idx)
        self.merge_listbox.delete(idx)
        self._update_total()
        self._update_out_filename()

    def _clear_all(self):
        if not self.staged_files: return
        if messagebox.askyesno("確認", "確定要清除合併清單中的所有歌曲嗎？"):
            self._stop()
            self.staged_files = []
            self.staged_durations = []
            self.merge_listbox.delete(0, tk.END)
            self._update_total()

    def _move_item(self, direction):
        sel = self.merge_listbox.curselection()
        if not sel: return
        idx = sel[0]
        new_idx = idx + direction
        if not (0 <= new_idx < len(self.staged_files)): return
        
        self._stop()
        
        self.staged_files[idx], self.staged_files[new_idx] = self.staged_files[new_idx], self.staged_files[idx]
        self.staged_durations[idx], self.staged_durations[new_idx] = self.staged_durations[new_idx], self.staged_durations[idx]
        
        text = self.merge_listbox.get(idx)
        self.merge_listbox.delete(idx)
        self.merge_listbox.insert(new_idx, text)
        self.merge_listbox.selection_clear(0, tk.END)
        self.merge_listbox.selection_set(new_idx)
        
        self._update_total()

    def _update_total(self):
        n = len(self.staged_files)
        if n == 0:
            self.total_ms = 0
        elif self.fade_var.get() and n > 1:
            fade_ms = self.fade_sec.get() * 1000
            self.total_ms = max(0, sum(self.staged_durations) - (n - 1) * fade_ms)
        else:
            self.total_ms = sum(self.staged_durations)
        self.time_label.config(text=f"00:00 / {self._fmt_ms(self.total_ms)}")
        self._draw_canvas(0)

    def _update_out_filename(self):
        if self.staged_files:
            stem = os.path.splitext(os.path.basename(self.staged_files[0]))[0]
            self.out_entry.delete(0, tk.END)
            self.out_entry.insert(0, f"{stem}_merged")
        else:
            self.out_entry.delete(0, tk.END)
            self.out_entry.insert(0, "merged_audio")

    def _draw_canvas(self, current_ms=0):
        c = self.merge_canvas
        w = c.winfo_width()
        h = c.winfo_height()
        if w <= 1 or self.total_ms <= 0: return
        c.delete("all")
        if not self.staged_durations: return

        colors       = ["#81C784", "#64B5F6", "#FFD54F", "#BA68C8", "#FF8A65", "#4DB6AC"]
        fade_colors  = ["#43A047", "#1E88E5", "#F9A825", "#8E24AA", "#E64A19", "#00897B"]
        do_fade = self.fade_var.get() and len(self.staged_files) > 1
        fade_ms = self.fade_sec.get() * 1000 if do_fade else 0

        acc_virtual = 0
        for i, dur in enumerate(self.staged_durations):
            eff_dur = dur - fade_ms if (do_fade and i < len(self.staged_durations)-1) else dur
            x0 = int(acc_virtual / self.total_ms * w)
            x1 = int((acc_virtual + dur) / self.total_ms * w)
            x1 = min(x1, w)
            
            c.create_rectangle(x0, 0, x1, h // 2, fill=colors[i % len(colors)], outline="white", width=1)
            
            if do_fade and i > 0:
                fade_x0 = int((acc_virtual) / self.total_ms * w)
                fade_x1 = int((acc_virtual + fade_ms) / self.total_ms * w)
                step = max(1, (fade_x1 - fade_x0) // 10)
                prev_color = fade_colors[(i-1) % len(fade_colors)]
                cur_color  = fade_colors[i % len(fade_colors)]
                for s in range(fade_x0, fade_x1, step):
                    ratio = (s - fade_x0) / max(1, fade_x1 - fade_x0)
                    stripe_color = prev_color if ratio < 0.5 else cur_color
                    c.create_rectangle(s, 0, s + step, h // 2, fill=stripe_color, outline="")
                mid = (fade_x0 + fade_x1) // 2
                c.create_text(mid, h // 2, text="↔", font=("Microsoft JhengHei", 8), fill="white", anchor="center")

            if x1 - x0 > 45:
                t_str = self._fmt_ms(int(acc_virtual))
                c.create_text(x0 + 3, h - 4, text=t_str, anchor="sw", font=("Microsoft JhengHei", 8), fill="#222")

            acc_virtual += eff_dur

        xp = int(current_ms / self.total_ms * w) if self.total_ms > 0 else 0
        c.create_rectangle(xp - 2, 0, xp + 2, h, fill="#f44336", outline="")

    def _get_info_at(self, ms):
        if not self.staged_durations: return -1, 0
        fade_ms = (self.fade_sec.get() * 1000) if self.fade_var.get() else 0
        acc = 0
        for i, dur in enumerate(self.staged_durations):
            effective_dur = dur - fade_ms if i < len(self.staged_durations)-1 else dur
            if acc <= ms < acc + effective_dur + (fade_ms if i < len(self.staged_durations)-1 else 0):
                return i, ms - acc
            acc += effective_dur
        return len(self.staged_durations) - 1, self.staged_durations[-1]

    def _toggle_play(self):
        if not self.staged_files: return
        p = self.players[self.active_player_idx]
        mode = p.get_mode()
        if mode == "playing":
            for player in self.players: player.pause()
            self.play_btn.config(text="▶ 播放合併效果")
        elif mode == "paused":
            for player in self.players: player.resume()
            self.play_btn.config(text="⏸ 暫停")
            self._start_loop()
        else:
            self._play_at(0)

    def _play_at(self, total_ms):
        if not self.staged_files: return
        idx, rel_ms = self._get_info_at(total_ms)
        if idx < 0: return
        
        for p in self.players: p.stop()
        
        self.active_player_idx = 0
        self._current_song_idx = idx
        self._next_song_triggered = False
        
        p = self.players[self.active_player_idx]
        if p.open(self.staged_files[idx]):
            p.seek(rel_ms)
            p.play()
            self.play_btn.config(text="⏸ 暫停")
            self._start_loop()

    def _stop(self):
        for p in self.players: p.stop()
        self._current_song_idx = -1
        self._next_song_triggered = False
        self.play_btn.config(text="▶ 播放合併效果")
        if self._update_job:
            self.after_cancel(self._update_job)
            self._update_job = None
        self.time_label.config(text=f"00:00 / {self._fmt_ms(self.total_ms)}")
        self._draw_canvas(0)

    def _start_loop(self):
        if self._update_job: self.after_cancel(self._update_job)
        self._do_update()

    def _do_update(self):
        p_active = self.players[self.active_player_idx]
        mode = p_active.get_mode()

        if mode not in ("playing", "paused"):
            if self._next_song_triggered and self._current_song_idx + 1 < len(self.staged_files):
                self.active_player_idx = 1 - self.active_player_idx
                self._current_song_idx += 1
                self._next_song_triggered = False
                self._update_job = self.after(80, self._do_update)
            else:
                self._stop()
            return

        if mode == "playing":
            rel_pos = p_active.get_position()
            do_fade = self.fade_var.get()
            fade_ms = (self.fade_sec.get() * 1000) if do_fade else 0

            acc = 0
            for i in range(self._current_song_idx):
                eff = self.staged_durations[i] - fade_ms if (do_fade and i < len(self.staged_durations)-1) else self.staged_durations[i]
                acc += eff
            total_pos = min(acc + rel_pos, self.total_ms)

            self.time_label.config(text=f"{self._fmt_ms(total_pos)} / {self._fmt_ms(self.total_ms)}")
            self._draw_canvas(total_pos)

            dur_current = self.staged_durations[self._current_song_idx]
            time_left = dur_current - rel_pos
            has_next = (self._current_song_idx + 1 < len(self.staged_files))

            PRELOAD_MS = max(fade_ms, 3000)  
            if has_next and time_left <= PRELOAD_MS and not self._next_song_triggered:
                self._next_song_triggered = True
                next_idx = self._current_song_idx + 1
                other_p = self.players[1 - self.active_player_idx]
                if do_fade:
                    if other_p.open(self.staged_files[next_idx]):
                        other_p.set_volume(0) 
                        other_p.play()
                else:
                    if other_p.open(self.staged_files[next_idx]):
                        other_p.set_volume(1000) 

            if do_fade and self._next_song_triggered and time_left <= fade_ms:
                fade_ratio = max(0.0, min(1.0, time_left / max(fade_ms, 1)))
                try:
                    p_active.set_volume(int(fade_ratio * 1000))
                    self.players[1 - self.active_player_idx].set_volume(int((1.0 - fade_ratio) * 1000))
                except Exception: pass

            if time_left <= 120: 
                if self._next_song_triggered:
                    try:
                        self.players[1 - self.active_player_idx].set_volume(1000)
                    except Exception: pass
                    
                    if not do_fade:
                        self.players[1 - self.active_player_idx].play()
                        
                    self.active_player_idx = 1 - self.active_player_idx
                    self._current_song_idx += 1
                    self._next_song_triggered = False
                elif has_next:
                    self._play_at(total_pos + 1)
                    return
                else:
                    self._stop()
                    return

        self._update_job = self.after(80, self._do_update)

    def _canvas_click(self, event):
        if self.total_ms <= 0: return
        w = self.merge_canvas.winfo_width()
        ms = int((event.x / w) * self.total_ms)
        self._play_at(ms)

    def _seek_relative(self, delta):
        if self._current_song_idx == -1: return
        fade_ms = (self.fade_sec.get() * 1000) if self.fade_var.get() else 0
        acc = 0
        for i in range(self._current_song_idx):
            eff = self.staged_durations[i] - fade_ms if (self.fade_var.get() and i < len(self.staged_durations)-1) else self.staged_durations[i]
            acc += eff
        p_active = self.players[self.active_player_idx]
        cur_total = acc + p_active.get_position()
        new_total = max(0, min(cur_total + delta, self.total_ms))
        self._play_at(new_total)

    def _do_merge(self):
        if not self.staged_files: return
        out_name = self.out_entry.get().strip()
        if not out_name: return
        target_folder = self.out_folder_var.get() or self.download_path_var.get()
        os.makedirs(target_folder, exist_ok=True)
        out_path = os.path.join(target_folder, out_name + ".mp3")
        
        base = out_name
        counter = 1
        while os.path.exists(out_path):
            out_name = f"{base}({counter})"
            out_path = os.path.join(target_folder, out_name + ".mp3")
            counter += 1

        self._stop()
        self.merge_btn.config(state="disabled")
        self.status_label.config(text="⚙️ 音訊合併中，請稍候...", fg="blue")
        
        do_fade = self.fade_var.get()
        fade_d = self.fade_sec.get()
        threading.Thread(target=self._run_ffmpeg_merge, args=(list(self.staged_files), out_path, do_fade, fade_d), daemon=True).start()

    def _run_ffmpeg_merge(self, files, out_path, do_fade, fade_d):
        try:
            if not do_fade or len(files) == 1:
                # 簡單 Concat
                temp_txt = os.path.join(os.path.dirname(out_path), f"temp_concat_{int(time.time())}.txt")
                with open(temp_txt, "w", encoding="utf-8") as f:
                    for item in files:
                        escaped = item.replace("\\", "/")
                        f.write(f"file '{escaped}'\n")
                
                cmd = [ffmpeg_path, "-y", "-f", "concat", "-safe", "0", "-i", temp_txt, "-c", "copy", out_path]
                res = subprocess.run(cmd, capture_output=True, text=True)
                try:
                    os.remove(temp_txt)
                except Exception: pass
            else:
                # acrossfade 濾鏡融合
                cmd = [ffmpeg_path, "-y"]
                for f in files:
                    cmd.extend(["-i", f])
                
                filter_str = ""
                last_label = "[0]"
                for i in range(1, len(files)):
                    next_label = f"[a{i}]"
                    filter_str += f"{last_label}[{i}]acrossfade=d={fade_d}:c1=tri:c2=tri"
                    if i < len(files) - 1:
                        filter_str += f"{next_label};"
                        last_label = next_label
                
                cmd.extend(["-filter_complex", filter_str, "-b:a", "320k", out_path])
                res = subprocess.run(cmd, capture_output=True, text=True)

            if res.returncode == 0:
                self.after(0, lambda: self.status_label.config(text=f"✅ 合併成功：{os.path.basename(out_path)}", fg="green"))
                self.after(0, self.controller._refresh_list)
            else:
                self.after(0, lambda: self.status_label.config(text="❌ 合併失敗 (FFmpeg 錯誤)", fg="red"))
        except Exception as e:
            err_msg = str(e)
            self.after(0, lambda: self.status_label.config(text=f"❌ 錯誤: {err_msg}", fg="red"))
        finally:
            self.after(0, lambda: self.merge_btn.config(state="normal"))

    @staticmethod
    def _fmt_ms(ms):
        s = int(ms) // 1000
        return f"{s // 60:02d}:{s % 60:02d}"


# ===========================================================================
# VideoEditorTab：整合影片裁剪與合併，共享左側影片檔案列表
# ===========================================================================
class VideoEditorTab:
    def __init__(self, parent, download_path_var):
        self.parent = parent
        self.download_path_var = download_path_var
        self.current_tab = "trim"
        self._folder_path = self.download_path_var.get()
        self._build_ui()

    def _build_ui(self):
        # 左側：檔案列表區
        self.left_frame = tk.Frame(self.parent, width=210)
        self.left_frame.pack(side="left", fill="y", padx=(10, 5), pady=10)
        self.left_frame.pack_propagate(False)

        tk.Label(self.left_frame, text="影片檔案列表", font=("Microsoft JhengHei", 11, "bold")).pack(anchor="w")

        folder_frame = tk.Frame(self.left_frame)
        folder_frame.pack(fill="x", pady=3)
        self.folder_entry = tk.Entry(folder_frame, state="readonly", font=("Microsoft JhengHei", 8))
        self.folder_entry.pack(side="left", fill="x", expand=True)
        tk.Button(folder_frame, text="選擇", command=self._browse_folder, font=("Microsoft JhengHei", 8)).pack(side="left", padx=2)
        tk.Button(folder_frame, text="開啟", command=self._open_folder, font=("Microsoft JhengHei", 8)).pack(side="left", padx=2)

        self.file_listbox = tk.Listbox(self.left_frame, font=("Microsoft JhengHei", 9), selectmode="single", activestyle="dotbox")
        self.file_listbox.pack(fill="both", expand=True, pady=5)
        self.file_listbox.bind("<<ListboxSelect>>", self._on_file_select)
        self.file_listbox.bind("<Double-Button-1>", self._on_file_double_click)

        self.btn_refresh = tk.Button(self.left_frame, text="🔄 重新整理", command=self._refresh_list, font=("Microsoft JhengHei", 9))
        self.btn_refresh.pack(fill="x", pady=2)
        
        self.btn_add_merge = tk.Button(self.left_frame, text="➕ 加入合併清單", command=self._add_to_merge, bg="#4CAF50", fg="white", font=("Microsoft JhengHei", 10, "bold"))

        # 右側：控制區
        self.right_frame = tk.Frame(self.parent)
        self.right_frame.pack(side="left", fill="both", expand=True, padx=(5, 10), pady=10)

        # 頂部子分頁切換按鈕
        tab_selector = tk.Frame(self.right_frame)
        tab_selector.pack(fill="x", pady=(0, 10))

        self.btn_trim = tk.Button(tab_selector, text="✂️ 影片無損裁剪", font=("Microsoft JhengHei", 10, "bold"),
                                  command=lambda: self.switch_tab("trim"), relief="flat", cursor="hand2", width=18, height=1)
        self.btn_trim.pack(side="left", padx=2)

        self.btn_merge = tk.Button(tab_selector, text="🔗 影片多檔合併", font=("Microsoft JhengHei", 10, "bold"),
                                   command=lambda: self.switch_tab("merge"), relief="flat", cursor="hand2", width=18, height=1)
        self.btn_merge.pack(side="left", padx=2)

        # 內容容器
        self.content_frame = tk.Frame(self.right_frame)
        self.content_frame.pack(fill="both", expand=True)

        self.trimmer_sub = VideoTrimmerSubFrame(self.content_frame, self)
        self.merger_sub = VideoMergerSubFrame(self.content_frame, self)

        self.switch_tab("trim")
        self._refresh_list()

    def _browse_folder(self):
        folder = filedialog.askdirectory(initialdir=self.download_path_var.get())
        if folder:
            self._folder_path = folder
            self._update_folder_entry(folder)
            self._refresh_list()

    def _open_folder(self):
        folder = self._folder_path or self.download_path_var.get()
        if folder and os.path.exists(folder):
            os.startfile(folder)
        else:
            messagebox.showerror("錯誤", "找不到指定的資料夾路徑。")

    def _update_folder_entry(self, path):
        self.folder_entry.config(state="normal")
        self.folder_entry.delete(0, tk.END)
        self.folder_entry.insert(0, path)
        self.folder_entry.config(state="readonly")

    def _refresh_list(self):
        folder = self._folder_path or self.download_path_var.get()
        self._folder_path = folder
        self._update_folder_entry(folder)
        self.file_listbox.delete(0, tk.END)
        if not folder or not os.path.exists(folder):
            return
        video_files = sorted([f for f in os.listdir(folder) if f.lower().endswith(('.mp4', '.mkv'))])
        for f in video_files:
            self.file_listbox.insert(tk.END, f)

    def _on_file_select(self, event=None):
        sel = self.file_listbox.curselection()
        if not sel:
            return
        filename = self.file_listbox.get(sel[0])
        full_path = os.path.join(self._folder_path, filename)
        
        if self.current_tab == "trim":
            self.trimmer_sub.load_file(full_path)
            
    def _on_file_double_click(self, event=None):
        sel = self.file_listbox.curselection()
        if not sel:
            return
        filename = self.file_listbox.get(sel[0])
        full_path = os.path.join(self._folder_path, filename)
        
        if self.current_tab == "merge":
            self.merger_sub._add_video_from_path(full_path)

    def _add_to_merge(self):
        sel = self.file_listbox.curselection()
        if not sel:
            return
        for i in sel:
            filename = self.file_listbox.get(i)
            full_path = os.path.join(self._folder_path, filename)
            self.merger_sub._add_video_from_path(full_path)

    def switch_tab(self, tab):
        self.trimmer_sub._stop()
        self.current_tab = tab
        if tab == "trim":
            self.btn_trim.config(bg="#1976D2", fg="white")
            self.btn_merge.config(bg="#E0E0E0", fg="black")
            self.btn_add_merge.pack_forget()
            self.merger_sub.pack_forget()
            self.trimmer_sub.pack(fill="both", expand=True)
        else:
            self.btn_trim.config(bg="#E0E0E0", fg="black")
            self.btn_merge.config(bg="#1976D2", fg="white")
            self.btn_add_merge.pack(fill="x", pady=2)
            self.trimmer_sub.pack_forget()
            self.merger_sub.pack(fill="both", expand=True)


class VideoTrimmerSubFrame(tk.Frame):
    def __init__(self, parent, controller):
        super().__init__(parent)
        self.controller = controller
        self.download_path_var = controller.download_path_var
        self.player = MCIPlayer(alias="cyt_video_player")
        self.current_file = None
        self.total_ms = 0
        self.is_playing = False
        self.is_paused = False
        self.start_time_str = tk.StringVar(value="0:00")
        self.end_time_str = tk.StringVar(value="0:00")
        self._update_job = None
        self._seeking = False
        self._preview_mode = False
        self._loop_var = tk.BooleanVar(value=False)
        self._build_ui()

    def _build_ui(self):
        right_frame = self

        # 影片播放容器
        self.video_container = tk.Frame(right_frame, bg="black", height=180)
        self.video_container.pack(fill="x", pady=(0, 2))
        self.video_container.pack_propagate(False)
        self.video_label = tk.Label(self.video_container, text="請從左側選取影片進行預覽", fg="white", bg="black", font=("Microsoft JhengHei", 10))
        self.video_label.place(relx=0.5, rely=0.5, anchor="center")

        # 播放控制按鈕
        ctrl_frame = tk.Frame(right_frame)
        ctrl_frame.pack(anchor="w", pady=1)
        tk.Button(ctrl_frame, text="⏮ -5s", command=lambda: self._seek_relative(-5000), font=("Microsoft JhengHei", 9), width=5).pack(side="left", padx=1)
        tk.Button(ctrl_frame, text="◀ -1s", command=lambda: self._seek_relative(-1000), font=("Microsoft JhengHei", 9), width=5).pack(side="left", padx=1)
        tk.Button(ctrl_frame, text="⏪ -0.1s", command=lambda: self._seek_relative(-100), font=("Microsoft JhengHei", 8), width=6).pack(side="left", padx=1)
        
        self.play_btn = tk.Button(ctrl_frame, text="▶ 播放", command=self._toggle_play,
                                  font=("Microsoft JhengHei", 11, "bold"), bg="#2196F3", fg="white", width=8, state="disabled")
        self.play_btn.pack(side="left", padx=4)
        
        tk.Button(ctrl_frame, text="+0.1s ⏩", command=lambda: self._seek_relative(100), font=("Microsoft JhengHei", 8), width=6).pack(side="left", padx=1)
        tk.Button(ctrl_frame, text="+1s ▶", command=lambda: self._seek_relative(1000), font=("Microsoft JhengHei", 9), width=5).pack(side="left", padx=1)
        tk.Button(ctrl_frame, text="+5s ⏭", command=lambda: self._seek_relative(5000), font=("Microsoft JhengHei", 9), width=5).pack(side="left", padx=1)
        
        self.time_label = tk.Label(ctrl_frame, text="00:00 / 00:00", font=("Microsoft JhengHei", 11), fg="#333")
        self.time_label.pack(side="left", padx=10)

        # Canvas 進度條
        canvas_outer = tk.Frame(right_frame, bg="#888", pady=1)
        canvas_outer.pack(fill="x", pady=4)
        self.trim_canvas = tk.Canvas(canvas_outer, height=24, bg="#eee", highlightthickness=0, cursor="hand2")
        self.trim_canvas.pack(fill="both", expand=True)
        self.trim_canvas.bind("<ButtonPress-1>", self._canvas_click)
        self.trim_canvas.bind("<B1-Motion>", self._canvas_drag)
        self.trim_canvas.bind("<ButtonRelease-1>", self._canvas_release)
        self.trim_canvas.bind("<Configure>", lambda e: self._draw_trim_canvas())

        # 色彩圖例
        legend_frame = tk.Frame(right_frame)
        legend_frame.pack(anchor="w", pady=(1, 3))
        for color, label in [("#81C784", "裁剪範圍"), ("#1976D2", "起點"), ("#E64A19", "終點"), ("#EF5350", "播放位置")]:
            tk.Frame(legend_frame, bg=color, width=12, height=12).pack(side="left", padx=2)
            tk.Label(legend_frame, text=label, font=("Microsoft JhengHei", 8), fg="#555").pack(side="left", padx=(0, 8))

        ttk.Separator(right_frame, orient="horizontal").pack(fill="x", pady=4)

        # 裁剪設定
        trim_lf = tk.LabelFrame(right_frame, text="🎬 裁剪設定", font=("Microsoft JhengHei", 10, "bold"), padx=10, pady=4)
        trim_lf.pack(fill="x", pady=1)

        # 預覽控制列
        preview_row = tk.Frame(trim_lf)
        preview_row.pack(fill="x", pady=3)
        self.preview_btn = tk.Button(preview_row, text="▶ 播放標記區段", command=self._preview_section,
                                     font=("Microsoft JhengHei", 9, "bold"), bg="#7B1FA2", fg="white", state="disabled", width=14)
        self.preview_btn.pack(side="left", padx=(0, 5))
        
        self.preview_toggle_btn = tk.Button(preview_row, text="▶ 播放 / 暫停", command=self._preview_toggle,
                                            font=("Microsoft JhengHei", 9, "bold"), bg="#673AB7", fg="white", state="disabled", width=12)
        self.preview_toggle_btn.pack(side="left", padx=5)
        
        tk.Checkbutton(preview_row, text="🔁 循環播放", variable=self._loop_var, font=("Microsoft JhengHei", 10)).pack(side="left")
        self.duration_label = tk.Label(preview_row, text="預計長度：0秒", font=("Microsoft JhengHei", 10, "bold"), fg="#E91E63")
        self.duration_label.pack(side="left", padx=15)
        ttk.Separator(trim_lf, orient="horizontal").pack(fill="x", pady=4)

        # 起終點數值 Row 1 (起點)
        start_row = tk.Frame(trim_lf)
        start_row.pack(fill="x", pady=2)
        tk.Label(start_row, text="起點：", font=("Microsoft JhengHei", 10), width=5).pack(side="left")
        self.start_entry = tk.Entry(start_row, textvariable=self.start_time_str, width=10, font=("Microsoft JhengHei", 10))
        self.start_entry.pack(side="left", padx=4)
        tk.Button(start_row, text="◀ -0.1s", command=lambda: self._adjust('start', -0.1), font=("Microsoft JhengHei", 8), width=6).pack(side="left", padx=2)
        tk.Button(start_row, text="+0.1s ▶", command=lambda: self._adjust('start', +0.1), font=("Microsoft JhengHei", 8), width=6).pack(side="left", padx=2)
        tk.Button(start_row, text="📍 標記目前位置", command=self._mark_start, font=("Microsoft JhengHei", 9), bg="#1976D2", fg="white").pack(side="left", padx=8)

        # 起終點數值 Row 2 (終點)
        end_row = tk.Frame(trim_lf)
        end_row.pack(fill="x", pady=2)
        tk.Label(end_row, text="終點：", font=("Microsoft JhengHei", 10), width=5).pack(side="left")
        self.end_entry = tk.Entry(end_row, textvariable=self.end_time_str, width=10, font=("Microsoft JhengHei", 10))
        self.end_entry.pack(side="left", padx=4)
        tk.Button(end_row, text="◀ -0.1s", command=lambda: self._adjust('end', -0.1), font=("Microsoft JhengHei", 8), width=6).pack(side="left", padx=2)
        tk.Button(end_row, text="+0.1s ▶", command=lambda: self._adjust('end', +0.1), font=("Microsoft JhengHei", 8), width=6).pack(side="left", padx=2)
        tk.Button(end_row, text="📍 標記目前位置", command=self._mark_end, font=("Microsoft JhengHei", 9), bg="#E64A19", fg="white").pack(side="left", padx=8)

        ttk.Separator(right_frame, orient="horizontal").pack(fill="x", pady=4)

        # 輸出設定
        self.out_folder_row = tk.Frame(right_frame)
        self.out_folder_row.pack(fill="x", pady=2)
        tk.Label(self.out_folder_row, text="儲存資料夾：", font=("Microsoft JhengHei", 9, "bold"), width=12, anchor="w").pack(side="left")
        self.out_folder_var = tk.StringVar()
        self.out_folder_entry = tk.Entry(self.out_folder_row, textvariable=self.out_folder_var, font=("Microsoft JhengHei", 9), state="readonly")
        self.out_folder_entry.pack(side="left", fill="x", expand=True, padx=(0, 5))
        tk.Button(self.out_folder_row, text="選擇", command=self._browse_out_folder, bg="#E91E63", fg="white", font=("Microsoft JhengHei", 8)).pack(side="left")

        out_frame = tk.Frame(right_frame)
        out_frame.pack(fill="x", pady=2)
        tk.Label(out_frame, text="新檔名：", font=("Microsoft JhengHei", 10)).pack(side="left")
        self.out_entry = tk.Entry(out_frame, font=("Microsoft JhengHei", 9), width=30)
        self.out_entry.pack(side="left", padx=5, fill="x", expand=True)
        self.ext_label = tk.Label(out_frame, text=".mp4", font=("Microsoft JhengHei", 10))
        self.ext_label.pack(side="left")

        # 動作按鈕區
        action_btn_row = tk.Frame(right_frame)
        action_btn_row.pack(pady=2)
        self.trim_btn = tk.Button(action_btn_row, text="✂️ 無損快速裁剪", command=self._do_trim,
                                  font=("Microsoft JhengHei", 11, "bold"), bg="#E53935", fg="white", width=18, state="disabled")
        self.trim_btn.pack(side="left", padx=5)
        
        self.extract_btn = tk.Button(action_btn_row, text="🎵 提取高品質音軌", command=self._do_extract_audio,
                                     font=("Microsoft JhengHei", 11, "bold"), bg="#FF9800", fg="white", width=18, state="disabled")
        self.extract_btn.pack(side="left", padx=5)

        self.trim_status = tk.Label(right_frame, text="", font=("Microsoft JhengHei", 10), fg="green")
        self.trim_status.pack()

    def _browse_out_folder(self):
        initial_dir = self.out_folder_var.get() or self.download_path_var.get()
        folder = filedialog.askdirectory(initialdir=initial_dir)
        if folder:
            is_writable = True
            test_file = os.path.join(folder, ".write_test")
            try:
                with open(test_file, "w") as f:
                    pass
                os.remove(test_file)
            except Exception:
                is_writable = False
            
            if not is_writable:
                messagebox.showerror("權限錯誤", "所選資料夾為唯讀或無寫入權限，請選擇其他儲存位置。")
            else:
                self.out_folder_var.set(folder)

    def load_file(self, path):
        folder = os.path.dirname(path)
        is_writable = True
        test_file = os.path.join(folder, ".write_test")
        try:
            with open(test_file, "w") as f:
                pass
            os.remove(test_file)
        except Exception:
            is_writable = False
            
        if is_writable:
            self.out_folder_var.set(folder)
        else:
            self.out_folder_var.set(self.download_path_var.get())
            
        self._load_video(path)

    def _load_video(self, path):
        self._stop()
        self.current_file = path
        short_path = self.player._get_short_path(path)
        p = f'"{short_path}"' if short_path else f'"{path}"'
        
        hwnd = self.video_container.winfo_id()
        self.player._send(f'open {p} type mpegvideo alias {self.player._alias} style child parent {hwnd}')
        self.player._send(f'set {self.player._alias} time format milliseconds')
        self.player._is_open = True
        
        self.total_ms = self.player.get_length()
        self.time_label.config(text=f"00:00 / {self._fmt(self.total_ms)}")
        self.start_time_str.set("0:00.00")
        self.end_time_str.set(self._fmt_time_str(self.total_ms / 1000))
        
        w, h = self.video_container.winfo_width(), self.video_container.winfo_height()
        self.player._send(f'put {self.player._alias} window at 0 0 {w} {h}')
        
        base, ext = os.path.splitext(os.path.basename(path))
        self.out_entry.delete(0, tk.END)
        self.out_entry.insert(0, f"{base}_clip")
        self.ext_label.config(text=ext)
        self.play_btn.config(state="normal")
        self.preview_btn.config(state="normal")
        self.preview_toggle_btn.config(state="normal")
        self.trim_btn.config(state="normal")
        self.extract_btn.config(state="normal")
        self.video_label.place_forget()
        self._draw_trim_canvas()

    def _toggle_play(self):
        if not self.current_file: return
        mode = self.player.get_mode()
        if mode == "playing":
            self.player.pause()
            self.play_btn.config(text="▶ 播放")
        else:
            self.player.play()
            self.play_btn.config(text="⏸ 暫停")
            self._preview_mode = False 
            self._start_update_loop()

    def _stop(self):
        self.player.close()
        self.play_btn.config(text="▶ 播放")
        self.preview_btn.config(text="▶ 播放標記區段")
        self.preview_toggle_btn.config(text="▶ 播放 / 暫停")
        if self._update_job: self.after_cancel(self._update_job)
        self.video_label.place(relx=0.5, rely=0.5, anchor="center")

    def _start_update_loop(self):
        if self._update_job: self.after_cancel(self._update_job)
        self._do_update()

    def _do_update(self):
        if self.player._is_open:
            mode = self.player.get_mode()
            pos = self.player.get_position()
            self.time_label.config(text=f"{self._fmt(pos)} / {self._fmt(self.total_ms)}")
            self._draw_trim_canvas(pos)
            
            if self._preview_mode:
                if mode == "playing":
                    self.preview_toggle_btn.config(text="⏸ 暫停")
                else:
                    self.preview_toggle_btn.config(text="▶ 播放")
                
                e_ms = int(self._parse_time(self.end_time_str.get()) * 1000)
                if pos >= e_ms:
                    if self._loop_var.get():
                        s_ms = int(self._parse_time(self.start_time_str.get()) * 1000)
                        self.player.seek(s_ms)
                        self.player._send(f'update {self.player._alias}')
                    else:
                        self.player.pause()
                        self.play_btn.config(text="▶ 播放")
                        self.preview_btn.config(text="▶ 播放標記區段")
                        self.preview_toggle_btn.config(text="▶ 播放 / 暫停")
                        self._preview_mode = False
                        return

            if self.player.get_mode() == "playing":
                self._update_job = self.after(200, self._do_update)
            else:
                self.play_btn.config(text="▶ 播放")
                self.preview_btn.config(text="▶ 播放標記區段")
                self.preview_toggle_btn.config(text="▶ 播放 / 暫停")
                self._preview_mode = False
                self._update_job = None

    def _ms_to_x(self, ms):
        w = self.trim_canvas.winfo_width()
        if self.total_ms <= 0 or w <= 0: return 0
        return int(ms / self.total_ms * w)

    def _x_to_ms(self, x):
        w = self.trim_canvas.winfo_width()
        if self.total_ms <= 0 or w <= 0: return 0
        ms = int(x / w * self.total_ms)
        return max(0, min(ms, self.total_ms))

    def _draw_trim_canvas(self, pos_ms=None):
        c = self.trim_canvas
        w = c.winfo_width()
        h = c.winfo_height()
        if w <= 1: return
        c.delete("all")
        c.create_rectangle(0, 0, w, h, fill="#d8d8d8", outline="")
        if self.total_ms > 0:
            s_sec = self._parse_time(self.start_time_str.get())
            e_sec = self._parse_time(self.end_time_str.get())
            xs = self._ms_to_x(int(s_sec * 1000))
            xe = self._ms_to_x(int(e_sec * 1000))
            
            c.create_rectangle(xs, 0, xe, h, fill="#81C784", outline="")
            
            dur = abs(e_sec - s_sec)
            self.duration_label.config(text=f"預計長度：{self._fmt_time_str(dur)}")
            
            c.create_rectangle(xs - 2, 0, xs + 2, h, fill="#1976D2", outline="")
            c.create_oval(xs - 5, h // 2 - 5, xs + 5, h // 2 + 5, fill="#1976D2", outline="white", width=1)
            
            c.create_rectangle(xe - 2, 0, xe + 2, h, fill="#E64A19", outline="")
            c.create_oval(xe - 5, h // 2 - 5, xe + 5, h // 2 + 5, fill="#E64A19", outline="white", width=1)
            
            if pos_ms is None:
                pos_ms = self.player.get_position() if self.player._is_open else 0
            xp = self._ms_to_x(pos_ms)
            c.create_rectangle(xp - 2, 0, xp + 2, h, fill="#EF5350", outline="")
            c.create_oval(xp - 4, 1, xp + 4, h - 1, fill="#EF5350", outline="white", width=1)

    def _canvas_click(self, event):
        if not self.player._is_open: return
        self._seeking = True
        ms = self._x_to_ms(event.x)
        self.player.seek(ms)
        self.time_label.config(text=f"{self._fmt(ms)} / {self._fmt(self.total_ms)}")
        self._draw_trim_canvas(ms)
        self.player._send(f'update {self.player._alias}')

    def _canvas_drag(self, event):
        if self._seeking and self.player._is_open:
            ms = self._x_to_ms(event.x)
            self.player.seek(ms)
            self.time_label.config(text=f"{self._fmt(ms)} / {self._fmt(self.total_ms)}")
            self._draw_trim_canvas(ms)
            self.player._send(f'update {self.player._alias}')

    def _canvas_release(self, event):
        self._seeking = False

    def _seek_relative(self, delta_ms):
        if not self.player._is_open: return
        pos = self.player.get_position()
        new_pos = max(0, min(pos + delta_ms, self.total_ms))
        self.player.seek(new_pos)
        self.time_label.config(text=f"{self._fmt(new_pos)} / {self._fmt(self.total_ms)}")
        self._draw_trim_canvas(new_pos)
        self.player._send(f'update {self.player._alias}')

    def _mark_start(self):
        if not self.player._is_open: return
        pos_ms = self.player.get_position()
        self.start_time_str.set(self._fmt_time_str(pos_ms / 1000))
        self._draw_trim_canvas()

    def _mark_end(self):
        if not self.player._is_open: return
        pos_ms = self.player.get_position()
        self.end_time_str.set(self._fmt_time_str(pos_ms / 1000))
        self._draw_trim_canvas()

    def _adjust(self, target, delta):
        if target == 'start':
            cur = self._parse_time(self.start_time_str.get())
            val = max(0.0, round(cur + delta, 2))
            self.start_time_str.set(self._fmt_time_str(val))
        else:
            cur = self._parse_time(self.end_time_str.get())
            val = round(cur + delta, 2)
            self.end_time_str.set(self._fmt_time_str(val))
        self._draw_trim_canvas()

    def _preview_section(self):
        if not self.player._is_open: return
        s = self._parse_time(self.start_time_str.get())
        self.player.seek(int(s * 1000))
        self._preview_mode = True
        self.player.play()
        self.play_btn.config(text="⏸ 暫停")
        self.preview_toggle_btn.config(text="⏸ 暫停")
        self._start_update_loop()
        self.player._send(f'update {self.player._alias}')

    def _preview_toggle(self):
        if not self.player._is_open: return
        mode = self.player.get_mode()
        if mode == "playing":
            self.player.pause()
            self.play_btn.config(text="▶ 播放")
            self.preview_toggle_btn.config(text="▶ 播放")
        elif mode == "paused":
            self.player.resume()
            self.play_btn.config(text="⏸ 暫停")
            self.preview_toggle_btn.config(text="⏸ 暫停")
            self._preview_mode = True 
            self._start_update_loop()
            self.player._send(f'update {self.player._alias}')

    def _do_trim(self):
        if not self.current_file: return
        s = self._parse_time(self.start_time_str.get())
        e = self._parse_time(self.end_time_str.get())
        if s >= e:
            messagebox.showerror("錯誤", "起點必須小於終點。")
            return
        
        base_out_name = self.out_entry.get().strip()
        if not base_out_name:
            messagebox.showerror("錯誤", "請輸入輸出檔名。")
            return
        
        ext = self.ext_label.cget("text")
        out_folder = self.out_folder_var.get() or self.download_path_var.get()
        out_path = os.path.join(out_folder, base_out_name + ext)
        counter = 1
        while os.path.exists(out_path):
            out_path = os.path.join(out_folder, f"{base_out_name}({counter}){ext}")
            counter += 1
            
        self._stop()
        self.trim_btn.config(state="disabled")
        self.trim_status.config(text="影片無損裁剪中，請稍候...", fg="blue")
        threading.Thread(target=self._run_ffmpeg_trim, args=(self.current_file, out_path, s, e), daemon=True).start()

    def _run_ffmpeg_trim(self, in_path, out_path, start_sec, end_sec):
        try:
            cmd = [
                ffmpeg_path, "-y",
                "-ss", str(start_sec),
                "-to", str(end_sec),
                "-i", in_path,
                "-c", "copy",
                "-map", "0",
                out_path
            ]
            res = subprocess.run(cmd, capture_output=True, text=True, timeout=90)
            if res.returncode == 0:
                self.after(0, lambda: self.trim_status.config(text=f"✅ 裁剪成功：{os.path.basename(out_path)}", fg="green"))
                self.after(0, self.controller._refresh_list)
            else:
                self.after(0, lambda: self.trim_status.config(text="❌ 裁剪失敗", fg="red"))
        except Exception as ex:
            err_msg = str(ex)
            self.after(0, lambda: self.trim_status.config(text=f"❌ 錯誤：{err_msg}", fg="red"))
        finally:
            self.after(0, lambda: self.trim_btn.config(state="normal"))

    def _fmt(self, ms):
        s = int(ms) // 1000
        return f"{s // 60:02d}:{s % 60:02d}"

    def _fmt_time_str(self, sec):
        return f"{int(sec)//60}:{sec%60:05.2f}"

    def _parse_time(self, t_str):
        try:
            if ":" in t_str:
                p = t_str.split(":")
                return float(p[0])*60 + float(p[1])
            return float(t_str)
        except: return 0.0

    def _do_extract_audio(self):
        if not self.current_file: return
        dialog = tk.Toplevel(self)
        dialog.title("選擇音訊提取格式")
        dialog.geometry("320x150")
        dialog.resizable(False, False)
        dialog.transient(self)
        dialog.grab_set()
        
        dialog.update_idletasks()
        w = dialog.winfo_width()
        h = dialog.winfo_height()
        x = self.winfo_rootx() + (self.winfo_width() - w) // 2
        y = self.winfo_rooty() + (self.winfo_height() - h) // 2
        dialog.geometry(f"+{x}+{y}")
        
        tk.Label(dialog, text="請選擇要提取的音訊格式：", font=("Microsoft JhengHei", 10)).pack(pady=15)
        
        btn_frame = tk.Frame(dialog)
        btn_frame.pack(fill="x", padx=10)
        
        def select_format(fmt):
            dialog.destroy()
            self._start_audio_extraction(fmt)
            
        tk.Button(btn_frame, text="高品質 MP3 (320k)", bg="#4CAF50", fg="white", font=("Microsoft JhengHei", 9, "bold"),
                   command=lambda: select_format("mp3")).pack(side="left", expand=True, fill="x", padx=5)
        tk.Button(btn_frame, text="無損 WAV 音軌", bg="#2196F3", fg="white", font=("Microsoft JhengHei", 9, "bold"),
                   command=lambda: select_format("wav")).pack(side="left", expand=True, fill="x", padx=5)

    def _start_audio_extraction(self, fmt):
        base, _ = os.path.splitext(os.path.basename(self.current_file))
        target_folder = self.out_folder_var.get() or self.download_path_var.get()
        os.makedirs(target_folder, exist_ok=True)
        counter = 1
        out_filename = f"{base}.{fmt}"
        out_path = os.path.join(target_folder, out_filename)
        while os.path.exists(out_path):
            out_filename = f"{base}_{counter}.{fmt}"
            out_path = os.path.join(target_folder, out_filename)
            counter += 1
            
        self.extract_btn.config(state="disabled")
        self.trim_status.config(text=f"正在提取高品質 {fmt.upper()} 音軌...", fg="blue")
        threading.Thread(target=self._run_ffmpeg_extract, args=(self.current_file, out_path, fmt), daemon=True).start()

    def _run_ffmpeg_extract(self, in_path, out_path, fmt):
        try:
            if fmt == "mp3":
                cmd = [ffmpeg_path, "-y", "-i", in_path, "-vn", "-acodec", "libmp3lame", "-ab", "320k", out_path]
            else: 
                cmd = [ffmpeg_path, "-y", "-i", in_path, "-vn", out_path]
                
            res = subprocess.run(cmd, capture_output=True, text=True)
            if res.returncode == 0:
                self.after(0, lambda: self.trim_status.config(text=f"✅ 影音分離成功：{os.path.basename(out_path)}", fg="green"))
                self.after(0, self.controller._refresh_list)
            else:
                self.after(0, lambda: self.trim_status.config(text="❌ 提取失敗", fg="red"))
        except Exception as ex:
            err_msg = str(ex)
            self.after(0, lambda: self.trim_status.config(text=f"❌ 錯誤：{err_msg}", fg="red"))
        finally:
            self.after(0, lambda: self.extract_btn.config(state="normal"))


class VideoMergerSubFrame(tk.Frame):
    def __init__(self, parent, controller):
        super().__init__(parent)
        self.controller = controller
        self.download_path_var = controller.download_path_var
        self.staged_items = []  
        self._build_ui()

    def _build_ui(self):
        mid_frame = tk.Frame(self, width=240)
        mid_frame.pack(side="left", fill="y", padx=5, pady=5)
        mid_frame.pack_propagate(False)
        
        tk.Label(mid_frame, text="1. 合併佇列 (可微調順序)", font=("Microsoft JhengHei", 10, "bold")).pack(anchor="w")
        
        tk.Button(mid_frame, text="🧹 清除佇列", command=self._clear_all, bg="#757575", fg="white").pack(side="bottom", fill="x", pady=2)
        tk.Button(mid_frame, text="🗑️ 移除選定片段", command=self._remove_item, bg="#f44336", fg="white").pack(side="bottom", fill="x", pady=2)
        
        btn_grid = tk.Frame(mid_frame)
        btn_grid.pack(side="bottom", fill="x")
        tk.Button(btn_grid, text="🔼 上移", command=lambda: self._move_item(-1), width=10).pack(side="left", padx=2, expand=True, fill="x")
        tk.Button(btn_grid, text="🔽 下移", command=lambda: self._move_item(1), width=10).pack(side="left", padx=2, expand=True, fill="x")

        self.btn_transition = tk.Button(mid_frame, text="➕ 插入文字轉場", command=self._add_transition, bg="#FFB300", fg="white", font=("Microsoft JhengHei", 10, "bold"))
        self.btn_transition.pack(side="bottom", fill="x", pady=4)

        self.merge_listbox = tk.Listbox(mid_frame, font=("Microsoft JhengHei", 9))
        self.merge_listbox.pack(fill="both", expand=True, pady=5)

        right_frame = tk.Frame(self)
        right_frame.pack(side="left", fill="both", expand=True, padx=(5, 10), pady=5)
        
        tk.Label(right_frame, text="2. 設定與合併", font=("Microsoft JhengHei", 10, "bold")).pack(anchor="w")

        self.out_folder_row = tk.Frame(right_frame)
        self.out_folder_row.pack(fill="x", pady=5)
        tk.Label(self.out_folder_row, text="儲存資料夾：", font=("Microsoft JhengHei", 10, "bold"), width=12, anchor="w").pack(side="left")
        self.out_folder_var = tk.StringVar(value=self.download_path_var.get())
        self.out_folder_entry = tk.Entry(self.out_folder_row, textvariable=self.out_folder_var, font=("Microsoft JhengHei", 10), state="readonly")
        self.out_folder_entry.pack(side="left", fill="x", expand=True, padx=(0, 5))
        tk.Button(self.out_folder_row, text="選擇", command=self._browse_out_folder, bg="#E91E63", fg="white", font=("Microsoft JhengHei", 9)).pack(side="left")

        tk.Label(right_frame, text="合併後檔名：", font=("Microsoft JhengHei", 10)).pack(anchor="w", pady=(5, 0))
        self.out_entry = tk.Entry(right_frame, font=("Microsoft JhengHei", 10))
        self.out_entry.pack(fill="x", pady=5)
        self.out_entry.insert(0, "merged_video")

        res_frame = tk.Frame(right_frame)
        res_frame.pack(fill="x", pady=5)
        tk.Label(res_frame, text="輸出解析度：", font=("Microsoft JhengHei", 10)).pack(side="left")
        self.res_combo = ttk.Combobox(res_frame, values=["1080p (1920x1080) [推薦]", "720p (1280x720)", "保持第一部影片規格"], state="readonly", width=25)
        self.res_combo.set("1080p (1920x1080) [推薦]")
        self.res_combo.pack(side="left", padx=5)

        hint_lbl = tk.Label(right_frame, text="💡 說明：\n1. 支援不同格式/解析度影片合併。\n2. 文字轉場會生成黑底白字轉場影片片段。\n3. 合併使用重編碼引擎，確保影音流完全對齊無縫拼接。", font=("Microsoft JhengHei", 9), fg="#666", justify="left")
        hint_lbl.pack(anchor="w", pady=10)

        self.merge_btn = tk.Button(right_frame, text="🚀 開始合併影片", command=self._do_merge, 
                                   bg="#4CAF50", fg="white", font=("Microsoft JhengHei", 12, "bold"), height=2)
        self.merge_btn.pack(fill="x", pady=10)

        self.progress_bar = ttk.Progressbar(right_frame, orient="horizontal", mode="determinate")
        self.progress_bar.pack(fill="x", pady=5)
        
        self.status_label = tk.Label(right_frame, text="", fg="blue", font=("Microsoft JhengHei", 10, "bold"))
        self.status_label.pack()

    def _stop(self):
        pass

    def _browse_out_folder(self):
        initial_dir = self.out_folder_var.get() or self.download_path_var.get()
        folder = filedialog.askdirectory(initialdir=initial_dir)
        if folder:
            self.out_folder_var.set(folder)

    def _add_video_from_path(self, fpath):
        fname = os.path.basename(fpath)
        unique_alias = f"vinfo_{int(time.time()*1000)}"
        temp_player = MCIPlayer(alias=unique_alias)
        dur = 0
        if temp_player.open(fpath):
            dur = temp_player.get_length()
            temp_player.close()
            
        self.staged_items.append({"type": "video", "path": fpath, "duration": dur})
        self.merge_listbox.insert(tk.END, f"[影片] 🎬 {fname}")
        self._update_out_filename()

    def _add_transition(self):
        dialog = tk.Toplevel(self)
        dialog.title("➕ 插入文字轉場片段")
        dialog.geometry("380x250")
        dialog.resizable(False, False)
        dialog.transient(self)
        dialog.grab_set()
        
        dialog.update_idletasks()
        w = dialog.winfo_width()
        h = dialog.winfo_height()
        x = self.winfo_rootx() + (self.winfo_width() - w) // 2
        y = self.winfo_rooty() + (self.winfo_height() - h) // 2
        dialog.geometry(f"+{x}+{y}")

        tk.Label(dialog, text="轉場文字 (簡約黑底白字，支援中文及多行)：", font=("Microsoft JhengHei", 9, "bold")).pack(anchor="w", padx=15, pady=(15, 2))
        
        text_area = tk.Text(dialog, height=4, width=45, font=("Microsoft JhengHei", 10))
        text_area.pack(padx=15, pady=5)
        text_area.insert("1.0", "轉場文字")

        dur_row = tk.Frame(dialog)
        dur_row.pack(fill="x", padx=15, pady=5)
        tk.Label(dur_row, text="持續秒數 (秒)：", font=("Microsoft JhengHei", 10)).pack(side="left")
        
        dur_spin = tk.Spinbox(dur_row, from_=1, to=10, width=5)
        dur_spin.delete(0, "end")
        dur_spin.insert(0, "3")
        dur_spin.pack(side="left")

        def confirm():
            text = text_area.get("1.0", "end-1c").strip()
            if not text:
                messagebox.showerror("錯誤", "轉場文字不能為空。")
                return
            try:
                seconds = float(dur_spin.get())
            except Exception:
                seconds = 3.0
            
            self.staged_items.append({"type": "transition", "text": text, "duration": int(seconds * 1000)})
            self.merge_listbox.insert(tk.END, f"[轉場] 📝 \"{text.replace('\\n', ' ')}\" ({seconds}秒)")
            dialog.destroy()
            self._update_out_filename()

        tk.Button(dialog, text="確定插入", bg="#4CAF50", fg="white", font=("Microsoft JhengHei", 10, "bold"), command=confirm).pack(pady=10)

    def _remove_item(self):
        sel = self.merge_listbox.curselection()
        if not sel: return
        idx = sel[0]
        self.staged_items.pop(idx)
        self.merge_listbox.delete(idx)
        self._update_out_filename()

    def _clear_all(self):
        if not self.staged_items: return
        if messagebox.askyesno("確認", "確定要清空合併佇列嗎？"):
            self.staged_items = []
            self.merge_listbox.delete(0, tk.END)

    def _move_item(self, direction):
        sel = self.merge_listbox.curselection()
        if not sel: return
        idx = sel[0]
        new_idx = idx + direction
        if not (0 <= new_idx < len(self.staged_items)): return
        
        self.staged_items[idx], self.staged_items[new_idx] = self.staged_items[new_idx], self.staged_items[idx]
        
        text = self.merge_listbox.get(idx)
        self.merge_listbox.delete(idx)
        self.merge_listbox.insert(new_idx, text)
        self.merge_listbox.selection_clear(0, tk.END)
        self.merge_listbox.selection_set(new_idx)

    def _update_out_filename(self):
        for item in self.staged_items:
            if item["type"] == "video":
                stem = os.path.splitext(os.path.basename(item["path"]))[0]
                self.out_entry.delete(0, tk.END)
                self.out_entry.insert(0, f"{stem}_merged")
                return
        self.out_entry.delete(0, tk.END)
        self.out_entry.insert(0, "merged_video")

    def _do_merge(self):
        if not self.staged_items: return
        if len(self.staged_items) < 2:
            messagebox.showerror("合併失敗", "合併佇列中至少需要有 2 個影片或轉場片段。")
            return
            
        out_name = self.out_entry.get().strip()
        if not out_name:
            messagebox.showerror("錯誤", "請輸入合併後檔名。")
            return
            
        target_folder = self.out_folder_var.get() or self.download_path_var.get()
        os.makedirs(target_folder, exist_ok=True)
        
        out_ext = ".mp4"
        for item in self.staged_items:
            if item["type"] == "video":
                out_ext = os.path.splitext(item["path"])[1]
                break
                
        out_path = os.path.join(target_folder, out_name + out_ext)
        counter = 1
        base = out_name
        while os.path.exists(out_path):
            out_path = os.path.join(target_folder, f"{base}({counter}){out_ext}")
            counter += 1
            
        self.merge_btn.config(state="disabled")
        self.status_label.config(text="🎬 影音分析及多檔重編碼合併中...", fg="blue")
        self.progress_bar["value"] = 0
        
        threading.Thread(target=self._merge_thread, args=(out_path,), daemon=True).start()

    def _merge_thread(self, out_path):
        temp_files = []
        try:
            total_seconds = 0.0
            for item in self.staged_items:
                if item["type"] == "video":
                    total_seconds += float(item.get("duration", 0.0))
                else:
                    total_seconds += float(item.get("duration", 0.0)) / 1000.0
            out_folder = os.path.dirname(out_path)
            res_sel = self.res_combo.get()
            
            width, height = 1920, 1080
            if "720p" in res_sel:
                width, height = 1280, 720
            elif "保持第一部影片規格" in res_sel:
                first_vid = None
                for item in self.staged_items:
                    if item["type"] == "video":
                        first_vid = item["path"]
                        break
                if first_vid:
                    try:
                        cmd_p = [ffprobe_path, "-v", "error", "-select_streams", "v:0", "-show_entries", "stream=width,height", "-of", "json", first_vid]
                        import json, subprocess
                        res_p = subprocess.run(cmd_p, capture_output=True, text=True, encoding="utf-8")
                        p_data = json.loads(res_p.stdout)
                        s_data = p_data.get("streams", [{}])[0]
                        width = s_data.get("width", 1920)
                        height = s_data.get("height", 1080)
                    except Exception:
                        width, height = 1920, 1080

            self.after(0, lambda: self.status_label.config(text="⚙️ 第一階段：正在生成轉場片段與填補靜音軌..."))
            
            prepared_files = []
            for idx, item in enumerate(self.staged_items):
                if item["type"] == "transition":
                    trans_mp4 = os.path.join(out_folder, f"temp_trans_{int(time.time()*1000)}_{idx}.mp4")
                    trans_txt = os.path.join(out_folder, f"temp_trans_txt_{int(time.time()*1000)}_{idx}.txt")
                    
                    with open(trans_txt, "w", encoding="utf-8") as tf:
                        tf.write(item["text"])
                    temp_files.append(trans_txt)
                    
                    dur_sec = item["duration"] / 1000.0
                    font_path = "C:/Windows/Fonts/msjh.ttc"
                    
                    escaped_font = font_path.replace("\\", "/").replace(":", "\\:")
                    escaped_text = trans_txt.replace("\\", "/").replace(":", "\\:")
                    
                    cmd_g = [
                        ffmpeg_path, "-y",
                        "-f", "lavfi", "-i", f"color=c=black:s={width}x{height}:d={dur_sec}:r=30",
                        "-f", "lavfi", "-i", "anullsrc=r=48000:cl=stereo",
                        "-filter_complex", f"[0:v]drawtext=fontfile='{escaped_font}':textfile='{escaped_text}':fontcolor=white:fontsize=40:x=(w-text_w)/2:y=(h-text_h)/2[outv]",
                        "-map", "[outv]", "-map", "1:a",
                        "-c:v", "libx264", "-pix_fmt", "yuv420p",
                        "-c:a", "aac", "-shortest",
                        trans_mp4
                    ]
                    subprocess.run(cmd_g, capture_output=True)
                    prepared_files.append(trans_mp4)
                    temp_files.append(trans_mp4)
                else:
                    vid_path = item["path"]
                    cmd_probe_a = [ffprobe_path, "-v", "error", "-select_streams", "a:0", "-show_entries", "stream=index", "-of", "json", vid_path]
                    import json, subprocess
                    res_a = subprocess.run(cmd_probe_a, capture_output=True, text=True, encoding="utf-8")
                    a_data = json.loads(res_a.stdout)
                    
                    if not a_data.get("streams"):
                        silent_vid = os.path.join(out_folder, f"temp_silent_{int(time.time()*1000)}_{idx}.mp4")
                        cmd_silent = [
                            ffmpeg_path, "-y",
                            "-i", vid_path,
                            "-f", "lavfi", "-i", "anullsrc=r=48000:cl=stereo",
                            "-c:v", "copy", "-c:a", "aac", "-shortest",
                            silent_vid
                        ]
                        subprocess.run(cmd_silent, capture_output=True)
                        prepared_files.append(silent_vid)
                        temp_files.append(silent_vid)
                    else:
                        prepared_files.append(vid_path)

            self.after(0, lambda: self.status_label.config(text="⚙️ 第二階段：進行多檔畫質壓縮與對齊重編碼合併 (0%)..."))
            self.after(0, lambda: self.progress_bar.config(mode="determinate", value=0))

            N = len(prepared_files)
            filter_parts = []
            for i in range(N):
                filter_parts.append(
                    f"[{i}:v]scale={width}:{height}:force_original_aspect_ratio=decrease,pad={width}:{height}:(ow-iw)/2:(oh-ih)/2,setsar=1,fps=30[v{i}]"
                )
                filter_parts.append(
                    f"[{i}:a]aresample=48000,aformat=sample_fmts=fltp:sample_rates=48000:channel_layouts=stereo[a{i}]"
                )
            
            concat_inputs = "".join(f"[v{i}][a{i}]" for i in range(N))
            filter_parts.append(f"{concat_inputs}concat=n={N}:v=1:a=1[outv][outa]")
            filter_complex_str = ";".join(filter_parts)

            cmd_m = [ffmpeg_path, "-y"]
            for f in prepared_files:
                cmd_m.extend(["-i", f])
            cmd_m.extend([
                "-filter_complex", filter_complex_str,
                "-map", "[outv]", "-map", "[outa]",
                "-c:v", "libx264", "-pix_fmt", "yuv420p", "-preset", "medium", "-crf", "22",
                "-c:a", "aac", "-b:a", "192k",
                out_path
            ])
            
            process = subprocess.Popen(
                cmd_m,
                stdout=subprocess.PIPE,
                stderr=subprocess.STDOUT,
                text=True,
                encoding="utf-8",
                errors="ignore",
                bufsize=1,
                creationflags=subprocess.CREATE_NO_WINDOW if os.name == 'nt' else 0
            )
            
            import re
            time_pattern = re.compile(r'time=(\d+):(\d+):(\d+\.\d+)')
            
            while True:
                line = process.stdout.readline()
                if not line: break
                
                match = time_pattern.search(line)
                if match and total_seconds > 0:
                    hours = int(match.group(1))
                    minutes = int(match.group(2))
                    seconds = float(match.group(3))
                    current_seconds = hours * 3600 + minutes * 60 + seconds
                    percent = min(100, int((current_seconds / total_seconds) * 100))
                    
                    self.after(0, lambda p=percent: self.progress_bar.config(value=p))
                    self.after(0, lambda p=percent: self.status_label.config(
                        text=f"⚙️ 第二階段：進行多檔畫質壓縮與對齊重編碼合併 ({p}%)..."
                    ))
            
            process.wait()
            self.after(0, lambda: self.progress_bar.config(mode="determinate", value=100))

            if process.returncode == 0:
                self.after(0, lambda: self.status_label.config(text=f"✅ 影片合併成功！儲存至：{os.path.basename(out_path)}", fg="green"))
                self.after(0, lambda: messagebox.showinfo("成功", f"影片合併成功！儲存至：\n{os.path.basename(out_path)}"))
                self.after(0, self.controller._refresh_list)
            else:
                self.after(0, lambda: self.status_label.config(text="❌ 影片合併失敗 (FFmpeg 錯誤)", fg="red"))
                
        except Exception as e:
            err_msg = str(e)
            self.after(0, lambda: self.status_label.config(text=f"❌ 錯誤: {err_msg}", fg="red"))
        finally:
            for tf in temp_files:
                try:
                    if os.path.exists(tf):
                        os.remove(tf)
                except Exception: pass
            self.after(0, lambda: self.merge_btn.config(state="normal"))


# ===========================================================================
# VideoConverterTab：影音轉檔工具的完整 UI 類別
# ===========================================================================
class VideoConverterTab:
    def __init__(self, parent, download_path_var):
        self.parent = parent
        self.download_path_var = download_path_var
        self.current_file = None
        self._folder_path = ""
        
        self.target_format = tk.StringVar(value="MP4")
        self.scale_choice = tk.StringVar(value="保持原解析度")
        self.speed_choice = tk.StringVar(value="預設速度 (Medium)")
        
        self._build_ui()

    def _build_ui(self):
        self.parent.pack_propagate(False)
        # === 左側：檔案列表區 ===
        left_frame = tk.Frame(self.parent, width=220)
        left_frame.pack(side="left", fill="y", padx=(10, 5), pady=10)
        left_frame.pack_propagate(False)

        tk.Label(left_frame, text="待轉檔影音列表", font=("Microsoft JhengHei", 11, "bold")).pack(anchor="w")

        folder_frame = tk.Frame(left_frame)
        folder_frame.pack(fill="x", pady=3)
        self.folder_entry = tk.Entry(folder_frame, state="readonly", font=("Microsoft JhengHei", 8))
        self.folder_entry.pack(side="left", fill="x", expand=True)
        tk.Button(folder_frame, text="選擇", command=self._browse_folder, font=("Microsoft JhengHei", 8)).pack(side="left", padx=2)

        self.file_listbox = tk.Listbox(left_frame, font=("Microsoft JhengHei", 9), selectmode="single", activestyle="dotbox")
        self.file_listbox.pack(fill="both", expand=True, pady=5)
        self.file_listbox.bind("<<ListboxSelect>>", self._on_file_select)

        tk.Button(left_frame, text="🔄 重新整理", command=self._refresh_list, font=("Microsoft JhengHei", 9)).pack(fill="x")

        # === 右側：控制區 ===
        right_frame = tk.Frame(self.parent)
        right_frame.pack(side="left", fill="both", expand=True, padx=(5, 10), pady=10)

        # 狀態與進度控制區 (固定在最底部)
        self.progress_frame = tk.Frame(right_frame)
        self.progress_frame.pack(side="bottom", fill="x", pady=2)

        self.status_label = tk.Label(self.progress_frame, text="", font=("Microsoft JhengHei", 10, "bold"), fg="blue")
        self.status_label.pack(pady=2)

        self.progress_bar = ttk.Progressbar(self.progress_frame, orient="horizontal", mode="determinate")
        self.progress_bar.pack(fill="x", pady=2)
        self.progress_bar.pack_forget()

        self.progress_label = tk.Label(self.progress_frame, text="", font=("Microsoft JhengHei", 9), fg="#555")
        self.progress_label.pack(pady=2)
        self.progress_label.pack_forget()

        # 執行轉檔大按鈕 (固定在底部上方)
        self.convert_btn = tk.Button(right_frame, text="🚀 開始影音轉檔與畫質壓縮", command=self._do_convert, font=("Microsoft JhengHei", 12, "bold"), bg="#4CAF50", fg="white", height=2, state="disabled")
        self.convert_btn.pack(side="bottom", fill="x", pady=(5, 2))

        # 滾動容器 (佔滿剩餘的上方空間)
        scroll_container = ScrollableFrame(right_frame)
        scroll_container.pack(side="top", fill="both", expand=True)
        container_frame = scroll_container.scrollable_frame

        # 選取影片資訊
        self.info_lf = tk.LabelFrame(container_frame, text="🎬 已選取影音檔案", font=("Microsoft JhengHei", 10, "bold"), padx=15, pady=8)
        self.info_lf.pack(fill="x", pady=(0, 5))
        self.info_label = tk.Label(self.info_lf, text="請先從左側選擇要轉換的影片或音訊檔案", font=("Microsoft JhengHei", 10), fg="gray", justify="left", anchor="w", wraplength=480)
        self.info_label.pack(fill="x")
        
        # DVD VOB 合併勾選框 (預設隱藏，檢測到連續 VOB 時才 pack)
        self.merge_vobs_var = tk.BooleanVar(value=False)
        self.merge_vobs_chk = tk.Checkbutton(self.info_lf, text="偵測到連續的 DVD VOB 檔案，是否一鍵無縫合併轉檔？", 
                                             variable=self.merge_vobs_var, font=("Microsoft JhengHei", 9, "bold"), fg="#FF5722",
                                             anchor="w", justify="left", wraplength=450)

        # [NEW] DVD 專用多聲道與多字幕選擇區 (預設隱藏)
        self.dvd_tracks_frame = tk.LabelFrame(container_frame, text="🔊 聲道與字幕軌道選擇 (DVD 專屬)", font=("Microsoft JhengHei", 10, "bold"), fg="#FF5722", bd=2, relief="groove", padx=15, pady=8)
        self.dvd_audio_vars = {}
        self.dvd_sub_vars = {}

        # 轉檔參數設定
        self.params_lf = tk.LabelFrame(container_frame, text="⚙️ 轉檔參數與畫質壓縮設定", font=("Microsoft JhengHei", 10, "bold"), padx=15, pady=10)
        self.params_lf.pack(fill="x", pady=5)

        # 目標格式
        row1 = tk.Frame(self.params_lf)
        row1.pack(fill="x", pady=4)
        tk.Label(row1, text="目標輸出格式：", font=("Microsoft JhengHei", 10, "bold"), width=14, anchor="w").pack(side="left")
        self.format_combo = ttk.Combobox(row1, values=["MP4 (相容性最高)", "MKV (多軌道支援)", "MP3 (高品質音軌)", "WAV (無損音軌)"], state="readonly", font=("Microsoft JhengHei", 9))
        self.format_combo.set("MP4 (相容性最高)")
        self.format_combo.pack(side="left", fill="x", expand=True)
        self.format_combo.bind("<<ComboboxSelected>>", self._on_format_combo_change)

        # 儲存位置設定 Row
        self.out_folder_row = tk.Frame(self.params_lf)
        self.out_folder_row.pack(fill="x", pady=4)
        tk.Label(self.out_folder_row, text="儲存資料夾：", font=("Microsoft JhengHei", 10, "bold"), width=14, anchor="w").pack(side="left")
        self.out_folder_var = tk.StringVar()
        self.out_folder_entry = tk.Entry(self.out_folder_row, textvariable=self.out_folder_var, font=("Microsoft JhengHei", 10), state="readonly")
        self.out_folder_entry.pack(side="left", fill="x", expand=True, padx=(0, 5))
        tk.Button(self.out_folder_row, text="選擇", command=self._browse_out_folder, bg="#E91E63", fg="white", font=("Microsoft JhengHei", 9)).pack(side="left")

        # 解析度降低
        self.row2 = tk.Frame(self.params_lf)
        self.row2.pack(fill="x", pady=4)
        self.scale_label = tk.Label(self.row2, text="畫質壓縮/解析度：", font=("Microsoft JhengHei", 10, "bold"), width=14, anchor="w")
        self.scale_label.pack(side="left")
        self.scale_combo = ttk.Combobox(self.row2, values=["保持原解析度", "1080p (1920x1080)", "720p (1280x720) [推薦，體積減60%]", "480p (854x480) [快速壓縮]"], state="readonly", font=("Microsoft JhengHei", 9))
        self.scale_combo.set("保持原解析度")
        self.scale_combo.pack(side="left", fill="x", expand=True)

        # 轉檔速度 (CPU Preset)
        self.row3 = tk.Frame(self.params_lf)
        self.row3.pack(fill="x", pady=4)
        self.speed_label = tk.Label(self.row3, text="轉檔編碼速度：", font=("Microsoft JhengHei", 10, "bold"), width=14, anchor="w")
        self.speed_label.pack(side="left")
        self.speed_combo = ttk.Combobox(self.row3, values=["極速模式 (Veryfast) [速度極快，體積稍大]", "預設速度 (Medium)", "高品質模式 (Slow) [壓縮率最高，較慢]"], state="readonly", font=("Microsoft JhengHei", 9))
        self.speed_combo.set("預設速度 (Medium)")
        self.speed_combo.pack(side="left", fill="x", expand=True)

        # 外掛字幕設定
        self.sub_row = tk.Frame(self.params_lf)
        self.sub_row.pack(fill="x", pady=4)
        
        self.merge_sub_var = tk.BooleanVar(value=False)
        self.sub_chk = tk.Checkbutton(self.sub_row, text="🎬 合併外掛字幕 (.srt)：", variable=self.merge_sub_var, font=("Microsoft JhengHei", 10, "bold"), command=self._on_sub_chk_change)
        self.sub_chk.pack(side="left")
        
        self.sub_path_var = tk.StringVar()
        self.sub_entry = tk.Entry(self.sub_row, textvariable=self.sub_path_var, state="readonly", font=("Microsoft JhengHei", 9), width=25)
        self.sub_entry.pack(side="left", fill="x", expand=True, padx=5)
        
        self.sub_btn = tk.Button(self.sub_row, text="選擇 SRT", command=self._browse_srt, font=("Microsoft JhengHei", 8), state="disabled")
        self.sub_btn.pack(side="left", padx=2)

        # 外掛字幕樣式設定
        self.sub_style_row = tk.Frame(self.params_lf)
        self.sub_style_row.pack(fill="x", pady=4)
        
        self.sub_style_label = tk.Label(self.sub_style_row, text="   └ 字幕字體與樣式：", font=("Microsoft JhengHei", 9, "bold"))
        self.sub_style_label.pack(side="left")
        self.sub_style_var = tk.StringVar(value="黃字黑框")
        self.sub_style_combo = ttk.Combobox(self.sub_style_row, textvariable=self.sub_style_var, values=["黃字黑框", "白字黑框"], state="disabled", width=12, font=("Microsoft JhengHei", 9))
        self.sub_style_combo.pack(side="left", padx=5)

        # 轉檔說明提示
        hint_lbl = tk.Label(self.params_lf, text="💡 提示：降低解析度（如將 1080p 轉為 720p）能大幅縮小影片檔案體積，非常適合在手機儲存與分享傳送。", font=("Microsoft JhengHei", 9), fg="#666", justify="left", wraplength=480)
        hint_lbl.pack(fill="x", pady=(8, 0))

        self._refresh_list()

    def _browse_folder(self):
        folder = filedialog.askdirectory(initialdir=self.download_path_var.get())
        if folder:
            self._folder_path = folder
            self._update_folder_entry(folder)
            self._refresh_list()

    def _update_folder_entry(self, path):
        self.folder_entry.config(state="normal")
        self.folder_entry.delete(0, tk.END)
        self.folder_entry.insert(0, path)
        self.folder_entry.config(state="readonly")

    def _browse_out_folder(self):
        initial_dir = self.out_folder_var.get() or self.download_path_var.get()
        folder = filedialog.askdirectory(initialdir=initial_dir)
        if folder:
            is_writable = True
            test_file = os.path.join(folder, ".write_test")
            try:
                with open(test_file, "w") as f:
                    pass
                os.remove(test_file)
            except Exception:
                is_writable = False
            
            if not is_writable:
                messagebox.showerror("權限錯誤", "所選資料夾為唯讀或無寫入權限，請選擇其他儲存位置。")
            else:
                self.out_folder_var.set(folder)

    def _refresh_list(self):
        folder = (getattr(self, '_folder_path', None) or self.download_path_var.get()) or ""
        self._folder_path = folder
        self._update_folder_entry(folder)
        self.file_listbox.delete(0, tk.END)
        if not folder or not os.path.exists(folder): return
        
        valid_exts = ('.mp4', '.mkv', '.avi', '.flv', '.mov', '.webm', '.ts', '.mp3', '.wav', '.m4a', '.vob', '.dat')
        files = sorted([f for f in os.listdir(folder) if f.lower().endswith(valid_exts)])
        for f in files: self.file_listbox.insert(tk.END, f)

    def _on_file_select(self, event):
        sel = self.file_listbox.curselection()
        if not sel: return
        filename = self.file_listbox.get(sel[0])
        full_path = os.path.join(self._folder_path, filename)
        self.current_file = full_path
        
        size_bytes = os.path.getsize(full_path)
        size_mb = size_bytes / (1024 * 1024)
        
        self.info_label.config(text=f"📂 檔名：{filename}\n⚖️ 大小：{size_mb:.2f} MB\n📍 路徑：{full_path}", fg="#333", font=("Microsoft JhengHei", 9, "bold"))
        self.convert_btn.config(state="normal")

        is_writable = True
        test_file = os.path.join(self._folder_path, ".write_test")
        try:
            with open(test_file, "w") as f:
                pass
            os.remove(test_file)
        except Exception:
            is_writable = False
            
        if is_writable:
            self.out_folder_var.set(self._folder_path)
        else:
            self.out_folder_var.set(self.download_path_var.get())

        base, _ = os.path.splitext(filename)
        srt_name = f"{base}.srt"
        srt_path = os.path.join(self._folder_path, srt_name)
        if os.path.exists(srt_path):
            self.sub_path_var.set(srt_path)
            self.merge_sub_var.set(True)
            self._on_sub_chk_change()
        else:
            self.sub_path_var.set("")
            self.merge_sub_var.set(False)
            self._on_sub_chk_change()

        self.detected_vobs = []
        self.merge_vobs_var.set(False)
        self.merge_vobs_chk.pack_forget()
        
        self.dvd_tracks_frame.pack_forget()

        filename_lower = filename.lower()
        if filename_lower.endswith(".vob"):
            threading.Thread(target=self._probe_dvd_tracks, args=(full_path,), daemon=True).start()

            import re
            match = re.match(r'^(vts_\d+_)(\d+)\.vob$', filename_lower)
            if match:
                prefix = match.group(1)
                current_idx = int(match.group(2))
                if current_idx > 0:
                    vob_files = []
                    i = 1
                    while True:
                        target_name = f"{prefix}{i}.vob"
                        target_path = None
                        try:
                            for f in os.listdir(self._folder_path):
                                if f.lower() == target_name:
                                    target_path = os.path.join(self._folder_path, f)
                                    break
                        except Exception: pass
                        if target_path:
                            vob_files.append(target_path)
                            i += 1
                        else:
                            break
                            
                    if len(vob_files) > 1:
                        self.detected_vobs = vob_files
                        first_name = os.path.basename(vob_files[0])
                        last_name = os.path.basename(vob_files[-1])
                        self.merge_vobs_chk.config(text=f"✨ 偵測到連續 DVD 影片檔案 ({first_name} ~ {last_name})，是否勾選此處進行一鍵無縫合併轉檔？")
                        self.merge_vobs_chk.pack(fill="x", anchor="w", padx=5, pady=5)

    def _probe_dvd_tracks(self, path):
        try:
            a_langs, s_langs = {}, {}
            try:
                import os, re
                dir_name = os.path.dirname(path)
                file_name = os.path.basename(path)
                match = re.match(r'^(vts_(\d+))_\d+\.vob$', file_name.lower())
                if match:
                    vts_prefix = match.group(1).upper()
                    ifo_name = f"{vts_prefix}_0.IFO"
                    ifo_path = os.path.join(dir_name, ifo_name)
                    if not os.path.exists(ifo_path):
                        ifo_path = os.path.join(dir_name, ifo_name.lower())
                    if os.path.exists(ifo_path):
                        with open(ifo_path, 'rb') as f:
                            ifo_data = f.read(2048)
                        for idx in range(8):
                            offset = 0x0200 + idx * 8
                            attr = ifo_data[offset:offset+8]
                            if len(attr) >= 8 and not (attr[0] == 0 and attr[1] == 0):
                                lcode = attr[6:8].decode('ascii', errors='ignore').strip()
                                if lcode and lcode.isalnum():
                                    a_langs[idx] = lcode.strip().lower()
                        for idx in range(32):
                            offset = 0x0254 + idx * 6
                            attr = ifo_data[offset:offset+6]
                            if len(attr) >= 6 and attr != b'\x00\x00\x00\x00\x00\x00':
                                lcode = attr[4:6].decode('ascii', errors='ignore').strip()
                                if lcode and lcode.isalnum():
                                    s_langs[idx] = lcode.strip().lower()
            except Exception:
                pass

            LANG_MAP = {
                "zh": "中文 (zh)", "zho": "中文 (zh)", "chi": "中文 (zh)",
                "en": "英文 (en)", "eng": "英文 (en)",
                "ja": "日文 (ja)", "jpn": "日文 (ja)",
                "ko": "韓文 (ko)", "kor": "韓文 (ko)",
                "fr": "法文 (fr)", "fre": "法文 (fr)", "fra": "法文 (fr)",
                "de": "德文 (de)", "ger": "德文 (de)", "deu": "德文 (de)",
                "es": "西班牙文 (es)", "spa": "西班牙文 (es)",
                "it": "義大利文 (it)", "ita": "義大利文 (it)",
                "ru": "俄文 (ru)", "rus": "俄文 (ru)",
            }

            cmd = [ffprobe_path, "-v", "error", "-show_streams", "-of", "json", path]
            res = subprocess.run(cmd, capture_output=True, text=True, encoding="utf-8", errors="ignore")
            if res.returncode != 0: return
            
            import json
            data = json.loads(res.stdout)
            streams = data.get("streams", [])
            
            audios = []
            subs = []
            
            audio_counter = 0
            sub_counter = 0
            
            for s in streams:
                codec_type = s.get("codec_type")
                idx = s.get("index")
                codec_name = s.get("codec_name", "unknown")
                tags = s.get("tags", {})
                lang = tags.get("language", "und").strip().lower() if tags else "und"
                title = tags.get("title", "") if tags else ""
                
                if lang == "und" or not lang:
                    if codec_type == "audio" and audio_counter in a_langs:
                        lang = a_langs[audio_counter].strip().lower()
                    elif codec_type == "subtitle" and sub_counter in s_langs:
                        lang = s_langs[sub_counter].strip().lower()

                if codec_type == "audio":
                    audio_counter += 1
                elif codec_type == "subtitle":
                    sub_counter += 1
                
                lang_desc = lang
                if lang in LANG_MAP:
                    lang_desc = LANG_MAP[lang]
                elif lang and lang != "und":
                    lang_desc = f"{lang.upper()} ({lang})"
                
                desc = f"{codec_name}"
                if lang_desc and lang_desc != "und":
                    desc += f", {lang_desc}"
                if title:
                    desc += f" - {title}"
                    
                if codec_type == "audio":
                    audios.append((idx, desc))
                elif codec_type == "subtitle":
                    subs.append((idx, desc))
                    
            self.parent.after(0, lambda: self._update_dvd_tracks_ui(audios, subs))
        except Exception: pass

    def _update_dvd_tracks_ui(self, audios, subs):
        for widget in self.dvd_tracks_frame.winfo_children():
            widget.destroy()
            
        self.dvd_audio_vars = {}
        self.dvd_sub_vars = {}
        
        if not audios and not subs:
            self.dvd_tracks_frame.pack_forget()
            return
            
        self.dvd_tracks_frame.pack(fill="x", pady=5, before=self.params_lf if hasattr(self, 'params_lf') else None)
        
        if audios:
            tk.Label(self.dvd_tracks_frame, text="🔊 選擇要保留的音軌 (聲道)：", font=("Microsoft JhengHei", 9, "bold")).pack(anchor="w", pady=(0, 2))
            for idx, desc in audios:
                var = tk.BooleanVar(value=(len(self.dvd_audio_vars) == 0)) 
                self.dvd_audio_vars[idx] = var
                cb = tk.Checkbutton(self.dvd_tracks_frame, text=f"聲道 {idx} ({desc})", variable=var, font=("Microsoft JhengHei", 9))
                cb.pack(anchor="w", padx=10)
                
        if subs:
            tk.Label(self.dvd_tracks_frame, text="💬 選擇要保留的字幕軌：", font=("Microsoft JhengHei", 9, "bold")).pack(anchor="w", pady=(5, 2))
            for idx, desc in subs:
                var = tk.BooleanVar(value=False)
                self.dvd_sub_vars[idx] = var
                cb = tk.Checkbutton(self.dvd_tracks_frame, text=f"字幕 {idx} ({desc})", variable=var, font=("Microsoft JhengHei", 9))
                cb.pack(anchor="w", padx=10)

    def _on_format_combo_change(self, event):
        fmt = self.format_combo.get()
        if "MP3" in fmt or "WAV" in fmt:
            self.row2.pack_forget()
            self.row3.pack_forget()
            self.sub_row.pack_forget()
        else:
            self.row2.pack(fill="x", pady=5)
            self.row3.pack(fill="x", pady=5)
            self.sub_row.pack(fill="x", pady=5)

    def _on_sub_chk_change(self):
        state = "normal" if self.merge_sub_var.get() else "disabled"
        self.sub_btn.config(state=state)
        combo_state = "readonly" if self.merge_sub_var.get() else "disabled"
        if hasattr(self, 'sub_style_combo'):
            self.sub_style_combo.config(state=combo_state)
        if self.merge_sub_var.get() and not self.sub_path_var.get():
            self._browse_srt()

    def _browse_srt(self):
        initial_dir = self._folder_path or self.download_path_var.get()
        f = filedialog.askopenfilename(
            initialdir=initial_dir,
            filetypes=[("字幕檔案", "*.srt"), ("所有檔案", "*.*")]
        )
        if f:
            self.sub_path_var.set(f)
            self.merge_sub_var.set(True)
            self._on_sub_chk_change()

    def _escape_ffmpeg_path(self, path):
        p = path.replace("\\", "/")
        p = p.replace(":", "\\:")
        return p

    def _get_video_duration(self, file_path):
        try:
            cmd = [ffprobe_path, "-v", "error", "-show_entries", "format=duration", "-of", "default=noprint_wrappers=1:nokey=1", file_path]
            res = subprocess.run(cmd, capture_output=True, text=True, timeout=5)
            return float(res.stdout.strip())
        except: return 0.0

    def _do_convert(self):
        if not self.current_file: return
        
        in_path = self.current_file
        target_folder = self.out_folder_var.get() or self.download_path_var.get()
        os.makedirs(target_folder, exist_ok=True)
            
        is_merge = getattr(self, 'detected_vobs', None) and self.merge_vobs_var.get()
        
        if is_merge:
            first_vob = self.detected_vobs[0]
            last_vob = self.detected_vobs[-1]
            base = f"{os.path.splitext(os.path.basename(first_vob))[0]}_to_{os.path.splitext(os.path.basename(last_vob))[0]}"
        else:
            base, _ = os.path.splitext(os.path.basename(in_path))
        
        fmt_sel = self.format_combo.get()
        if "MP4" in fmt_sel:
            out_ext = ".mp4"
            has_dvdsub_selected = any(var.get() for var in self.dvd_sub_vars.values())
            if has_dvdsub_selected:
                if not messagebox.askyesno("相容性警告", "MP4 格式不支援 VOB 原生 DVD 點陣字幕 (dvdsub)。\n強烈建議選擇「MKV」格式以完美保留字幕。\n\n是否仍要以 MP4 格式轉檔？(字幕可能會遺失或無法播放)"):
                    return
        elif "MKV" in fmt_sel:
            out_ext = ".mkv"
        elif "MP3" in fmt_sel:
            out_ext = ".mp3"
        else:
            out_ext = ".wav"
            
        out_name = f"{base}_converted{out_ext}"
        out_path = os.path.join(target_folder, out_name)
        
        base_out = f"{base}_converted"
        counter = 1
        while os.path.exists(out_path):
            out_path = os.path.join(target_folder, f"{base_out}({counter}){out_ext}")
            counter += 1
            
        self.convert_btn.config(state="disabled")
        self.status_label.config(text="🎬 影音轉檔壓縮中，這可能需要幾分鐘，請稍候...", fg="blue")
            
        self.progress_bar['value'] = 0
        self.progress_label.config(text="正在分析影音結構，請稍候...")
        
        vobs = self.detected_vobs if is_merge else None
        threading.Thread(target=self._run_ffmpeg_convert, args=(in_path, out_path, fmt_sel, vobs), daemon=True).start()

    def _get_matching_ifo(self, path):
        try:
            import os, re
            dir_name = os.path.dirname(path)
            file_name = os.path.basename(path)
            match = re.match(r'^(vts_(\d+))_\d+\.vob$', file_name.lower())
            if match:
                vts_prefix = match.group(1).upper()
                ifo_name = f"{vts_prefix}_0.IFO"
                ifo_path = os.path.join(dir_name, ifo_name)
                if not os.path.exists(ifo_path):
                    ifo_path = os.path.join(dir_name, ifo_name.lower())
                if os.path.exists(ifo_path):
                    return ifo_path
        except Exception:
            pass
        return None

    def _extract_ifo_palette(self, ifo_path):
        try:
            import struct
            with open(ifo_path, "rb") as f:
                ifo_data = f.read()
            
            # 讀取 VTS_PGCI 磁區位移值 (Offset 0xCC)
            pgci_sector = struct.unpack(">I", ifo_data[0xCC:0xD0])[0]
            pgci_offset = pgci_sector * 2048
            
            # 讀取第一個 PGC 的相對起始位置
            pgc_relative_start = struct.unpack(">I", ifo_data[pgci_offset + 8 + 4 : pgci_offset + 8 + 8])[0]
            pgc_start = pgci_offset + pgc_relative_start
            
            # 字幕調色盤 (CLUT) 位移為 PGC 起始位置 + 0x9C
            clut_offset = pgc_start + 0x9C
            clut_data = ifo_data[clut_offset : clut_offset + 64]
            
            if len(clut_data) < 64:
                return None
                
            hex_colors = []
            for i in range(16):
                chunk = clut_data[i*4 : (i+1)*4]
                _, y, cb, cr = struct.unpack(">BBBB", chunk)
                
                # YCbCr 轉 RGB (採用 SD 影片 ITU-R BT.601 標準公式)
                r = 1.164 * (y - 16) + 1.596 * (cr - 128)
                g = 1.164 * (y - 16) - 0.813 * (cr - 128) - 0.391 * (cb - 128)
                b = 1.164 * (y - 16) + 2.018 * (cb - 128)
                
                r = max(0, min(255, int(round(r))))
                g = max(0, min(255, int(round(g))))
                b = max(0, min(255, int(round(b))))
                hex_colors.append(f"{r:02x}{g:02x}{b:02x}")
                
            return ",".join(hex_colors)
        except Exception:
            return None

    def _run_ffmpeg_convert(self, in_path, out_path, fmt_sel, vob_list=None):
        try:
            # DVD 光碟機自適應啟動防禦（預讀以強制光碟機運轉 spin-up，防範 Windows 讀取未就緒/權限拒絕錯誤）
            if in_path.lower().endswith(".vob"):
                try:
                    with open(in_path, "rb") as f:
                        f.read(1)
                except Exception:
                    pass
            if vob_list:
                for p in vob_list:
                    if p.lower().endswith(".vob"):
                        try:
                            with open(p, "rb") as f:
                                f.read(1)
                        except Exception:
                            pass
                            
            if vob_list:
                total_seconds = sum(self._get_video_duration(p) for p in vob_list)
            else:
                total_seconds = self._get_video_duration(in_path)
                
            if total_seconds > 0:
                self.parent.after(0, lambda: self.progress_bar.pack(fill="x", pady=5))
                self.parent.after(0, lambda: self.progress_label.pack(pady=2))
            
            is_vob = in_path.lower().endswith(".vob") or (vob_list and vob_list[0].lower().endswith(".vob"))
            cmd = [ffmpeg_path, "-y"]
            
            if is_vob:
                # 解決連續合併時字幕軌太遲出現，導致 FFmpeg 因預設 probesize 太小偵測不到的 Bug
                cmd += ["-probesize", "50M", "-analyzeduration", "50M"]
                
            palette_str = None
            if is_vob:
                ifo_path = self._get_matching_ifo(in_path)
                if ifo_path and os.path.exists(ifo_path):
                    palette_str = self._extract_ifo_palette(ifo_path)
                
                # 若勾選了字幕且有對應的 IFO 調色盤，必須將 -palette 置於 -i 之前才能生效
                has_sub_checked_all = any(var.get() for var in self.dvd_sub_vars.values())
                if has_sub_checked_all and palette_str:
                    cmd += ["-palette", palette_str]
            
            if vob_list:
                vob_names = [os.path.basename(p) for p in vob_list]
                concat_str = "concat:" + "|".join(vob_names)
                cmd += ["-i", concat_str]
            else:
                cmd += ["-i", in_path]
            
            if "MP3" in fmt_sel:
                cmd += ["-vn", "-acodec", "libmp3lame", "-ab", "320k", out_path]
            elif "WAV" in fmt_sel:
                cmd += ["-vn", out_path]
            else:
                scale = self.scale_combo.get()
                vf_args = []
                
                if "1080p" in scale:
                    vf_args.append("scale=-2:1080")
                elif "720p" in scale:
                    vf_args.append("scale=-2:720")
                elif "480p" in scale:
                    vf_args.append("scale=-2:480")
                
                speed = self.speed_combo.get()
                preset_val = "medium"
                if "極速" in speed:
                    preset_val = "veryfast"
                elif "高品質" in speed:
                    preset_val = "slow"
                    
                is_vob = in_path.lower().endswith(".vob") or (vob_list and vob_list[0].lower().endswith(".vob"))

                if self.merge_sub_var.get() and self.sub_path_var.get():
                    sub_path = self.sub_path_var.get()
                    if os.path.exists(sub_path):
                        escaped_sub = self._escape_ffmpeg_path(sub_path)
                        style_sel = self.sub_style_var.get()
                        if "黃" in style_sel:
                            style_str = "Fontname=Microsoft JhengHei,Fontsize=18,PrimaryColour=&H0000FFFF,OutlineColour=&H00000000,BorderStyle=1,Outline=2"
                        else:
                            style_str = "Fontname=Microsoft JhengHei,Fontsize=18,PrimaryColour=&H00FFFFFF,OutlineColour=&H00000000,BorderStyle=1,Outline=2"
                        vf_args.append(f"subtitles='{escaped_sub}':force_style='{style_str}'")

                if is_vob:
                    cmd += ["-map", "0:v:0"]
                    has_audio_map = False
                    for idx, var in self.dvd_audio_vars.items():
                        if var.get():
                            cmd += ["-map", f"0:{idx}"]
                            has_audio_map = True
                    if not has_audio_map:
                        cmd += ["-map", "0:a?"]
                    for idx, var in self.dvd_sub_vars.items():
                        if var.get():
                            cmd += ["-map", f"0:{idx}"]
                            
                    if "MKV" in fmt_sel:
                        cmd += ["-c:v", "libx264", "-preset", preset_val, "-crf", "22", "-c:a", "copy"]
                        has_sub_checked = any(var.get() for var in self.dvd_sub_vars.values())
                        if has_sub_checked:
                            # 若勾選了字幕軌，必須將 -c:s 設為 dvdsub（重新編碼）而非 copy，
                            # 這樣 FFmpeg 的 dvdsub 解碼器才會在 -palette 的加持下正確解碼並寫入 MKV 容器的 CodecPrivate 中
                            cmd += ["-c:s", "dvdsub"]
                        else:
                            cmd += ["-c:s", "copy"]
                    else: 
                        cmd += ["-c:v", "libx264", "-preset", preset_val, "-crf", "22", "-c:a", "aac", "-b:a", "192k"]
                        has_sub_checked = any(var.get() for var in self.dvd_sub_vars.values())
                        if has_sub_checked:
                            cmd += ["-c:s", "mov_text"]
                            
                    if vf_args:
                        cmd += ["-vf", ",".join(vf_args)]
                        
                    cmd.append(out_path)
                else:
                    if vf_args:
                        cmd += ["-vf", ",".join(vf_args)]
                        
                    cmd += ["-c:v", "libx264", "-preset", preset_val, "-crf", "22", "-c:a", "aac", "-b:a", "192k", out_path]
                
            process = subprocess.Popen(
                cmd,
                stdout=subprocess.PIPE,
                stderr=subprocess.STDOUT,
                text=True,
                encoding="utf-8",
                errors="ignore",
                bufsize=1,
                cwd=self._folder_path,
                creationflags=subprocess.CREATE_NO_WINDOW if os.name == 'nt' else 0
            )
            
            import re
            time_pattern = re.compile(r'time=(\d+):(\d+):(\d+\.\d+)')
            
            last_lines = []
            while True:
                line = process.stdout.readline()
                if not line: break
                
                if line.strip():
                    last_lines.append(line.strip())
                    if len(last_lines) > 15:
                        last_lines.pop(0)
                
                match = time_pattern.search(line)
                if match and total_seconds > 0:
                    hours = int(match.group(1))
                    minutes = int(match.group(2))
                    seconds = float(match.group(3))
                    current_seconds = hours * 3600 + minutes * 60 + seconds
                    percent = min(100, int((current_seconds / total_seconds) * 100))
                    
                    self.parent.after(0, lambda p=percent: self._update_progress(p))
                    
            process.wait()
            
            if process.returncode == 0:
                self.parent.after(0, lambda: self._conversion_complete(out_path))
            else:
                err_log = "\n".join(last_lines)
                self.parent.after(0, lambda: self._conversion_failed(err_log))
        except Exception as e:
            err_msg = str(e)
            self.parent.after(0, lambda: messagebox.showerror("轉檔錯誤", f"影音轉檔時發生錯誤：{err_msg}"))
            self.parent.after(0, lambda: self.status_label.config(text=f"❌ 錯誤: {err_msg}", fg="red"))
        finally:
            self.parent.after(0, lambda: self.convert_btn.config(state="normal"))

    def _update_progress(self, percent):
        self.progress_bar['value'] = percent
        self.progress_label.config(text=f"已完成：{percent}%")
        self.status_label.config(text=f"🎬 影音轉檔壓縮中，目前進度：{percent}%", fg="blue")

    def _conversion_complete(self, out_path):
        self.status_label.config(text="✅ 影音轉檔與畫質壓縮成功！", fg="green")
        self.progress_bar['value'] = 100
        self.progress_label.config(text="已完成：100%")
        messagebox.showinfo("成功", f"影音格式轉換與畫質壓縮完成！\n\n儲存於：\n{os.path.basename(out_path)}")
        self._refresh_list()

    def _conversion_failed(self, err_log=None):
        self.status_label.config(text="❌ 影音轉檔失敗，請確認編碼設定！", fg="red")
        msg = "FFmpeg 在轉檔時發生錯誤，請確認影片來源或調整解析度。"
        if err_log:
            msg += f"\n\n詳細錯誤日誌：\n{err_log}"
        messagebox.showerror("轉檔失敗", msg)


if __name__ == "__main__":
    root = tk.Tk()
    app = YouTubeDownloaderGUI(root)
    root.mainloop()
