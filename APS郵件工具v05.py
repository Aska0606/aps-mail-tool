import os
import sys
import json
import datetime
import unicodedata
import tkinter as tk
from tkinter import ttk, filedialog, messagebox, scrolledtext
from tkcalendar import DateEntry
import pandas as pd
import imaplib
import smtplib
from email.mime.text import MIMEText
from email.mime.multipart import MIMEMultipart
from email.header import decode_header
from email import message_from_bytes
from email.mime.application import MIMEApplication
import ssl
import re
import base64
import copy
import traceback
import threading
import time
import pickle

# --- PIL 圖像處理套件 ---
try:
    from PIL import Image, ImageTk
    PIL_AVAILABLE = True
except ImportError:
    PIL_AVAILABLE = False

# --- 1. Google Sheet 套件 ---
try:
    import gspread
    from oauth2client.service_account import ServiceAccountCredentials
    GSHEET_AVAILABLE = True
except ImportError:
    GSHEET_AVAILABLE = False

# --- 2. 自動更新 Driver 套件 ---
try:
    from selenium import webdriver
    from webdriver_manager.chrome import ChromeDriverManager
    from selenium.webdriver.chrome.service import Service
    from selenium.webdriver.chrome.options import Options
    from selenium.webdriver.edge.service import Service as EdgeService
    from selenium.webdriver.edge.options import Options as EdgeOptions
    from selenium.webdriver.support.ui import Select
    from selenium.webdriver.common.by import By
    from selenium.webdriver.support.ui import WebDriverWait
    from selenium.webdriver.support import expected_conditions as EC
    from selenium.common.exceptions import (
        TimeoutException, 
        NoSuchElementException,
        StaleElementReferenceException,
        NoSuchFrameException,
        SessionNotCreatedException
    )
    SELENIUM_AVAILABLE = True
    # 嘗試導入 undetected-chromedriver（更可靠的自動更新方案）
    try:
        import undetected_chromedriver as uc
        UC_AVAILABLE = True
    except ImportError:
        UC_AVAILABLE = False
    # 嘗試導入 Edge WebDriver Manager
    try:
        from webdriver_manager.microsoft import EdgeChromiumDriverManager
        EDGE_DRIVER_MANAGER_AVAILABLE = True
    except ImportError:
        EDGE_DRIVER_MANAGER_AVAILABLE = False
except ImportError:
    SELENIUM_AVAILABLE = False
    UC_AVAILABLE = False
    EDGE_DRIVER_MANAGER_AVAILABLE = False

# --- 3. Excel 處理套件 ---
try:
    import openpyxl
    from openpyxl.styles import PatternFill, Font, Border, Side, Alignment
except ImportError:
    pass
try:
    import lxml
except ImportError:
    pass
try:
    import xlrd
except ImportError:
    pass

# --- 4. 時區處理 ---
try:
    import pytz
    PYTZ_AVAILABLE = True
except ImportError:
    PYTZ_AVAILABLE = False

# --- Google API ---
try:
    from googleapiclient.discovery import build
    from googleapiclient.http import MediaFileUpload
    from google.oauth2.credentials import Credentials
    from google_auth_oauthlib.flow import InstalledAppFlow
    from google.auth.transport.requests import Request
except ImportError: pass

# ================= 配置設定 =================
GOOGLE_SHEET_ID = "1KSek_qCLUbgcBpiEnbGKCwZRXT9OFCeyMsXnC4TdNFk"
GOOGLE_JSON_FILE = "service_account.json"
CREDENTIALS_FILE = "credentials.json"
TOKEN_PICKLE = "token.pickle"
TOKEN_JSON = "token.json"

IMAP_SERVER = 'imap.gmail.com'
IMAP_PORT = 993
SMTP_SERVER = 'smtp.gmail.com'
SMTP_PORT = 465
EMAIL_DOMAIN = '@gemteks.com'

# AresPortal 憑證
ARES_USERNAME = '18003221'
ARES_PASSWORD = '123456'

# Google Chat 通知配置（Webhook URL）
# 如果不需要 Google Chat 通知，可以留空或註解掉
# Google Chat Webhook URL 格式: https://chat.googleapis.com/v1/spaces/{SPACE_ID}/messages?key={API_KEY}&token={TOKEN}
# 如何取得：請參考「聊天室通知功能使用說明.md」
CHAT_WEBHOOK_URL = "https://chat.googleapis.com/v1/spaces/AAAAmAIodvI/messages?key=AIzaSyDdI0hCZtE6vySjMm-WEfRq3CPzqKqqsHI&token=4TTy_XuJUg-1L5yLBMB4k3ZAuduQ3pnPy9WeayGEwzE"  # 請填入您的 Google Chat Webhook URL

FACTORIES = {
    'GMH': {'name': '正文廠', 'mds_prefix': 'HK'},
    'GMV': {'name': '越南廠', 'mds_prefix': 'VN'}
}

PR_FACTORIES = {
    "GMH": {"name": "正文廠", "selector": "rdoOrg_1", "selector_type": "id"},
    "GMV": {"name": "越南廠", "selector": "//*[@id='rdoOrg_4']", "selector_type": "xpath"}
}

STANDARD_HEADERS = [
    "Part", "Description", "T-Need", "P_Qty", 
    "TW Onhand Excess", "TW Intransit Excess", "VN Intransit Excess", "Price", "Total Cost", 
    "Reference", "Assembly", "Assem Description", "Model", "Subinv Locator"
]

SCOPES = [
    'https://www.googleapis.com/auth/gmail.readonly',
    'https://www.googleapis.com/auth/drive'
]

# ================= 工具函式 =================
def resource_path(relative_path):
    """查找資源文件路徑，支持打包後的環境"""
    # 打包後的環境
    if hasattr(sys, '_MEIPASS'):
        # PyInstaller 臨時解壓目錄（--onefile 模式）
        meipass_path = sys._MEIPASS
        # 可執行文件所在目錄（用戶應該將資源文件放在這裡）
        if getattr(sys, 'frozen', False):
            # 打包後的環境
            exe_dir = os.path.dirname(sys.executable)
        else:
            exe_dir = os.path.dirname(os.path.abspath(__file__))
    else:
        # 開發環境或 --onedir 模式（沒有 _MEIPASS）
        meipass_path = None
        if getattr(sys, 'frozen', False):
            # --onedir 模式：exe 和 _internal 在同一個目錄
            exe_dir = os.path.dirname(sys.executable)
        else:
            exe_dir = os.path.dirname(os.path.abspath(__file__))
    
    # 按優先順序檢查多個可能的路徑
    paths_to_check = []
    
    # 1. PyInstaller 臨時解壓目錄（--onefile 模式，打包時包含的文件）
    if meipass_path:
        paths_to_check.extend([
            os.path.join(meipass_path, relative_path),
            os.path.join(meipass_path, "Resource", relative_path),
            os.path.join(meipass_path, "resources", relative_path),
        ])
    
    # 2. --onedir 模式：優先檢查 _internal 資料夾（Resource 會被打包到這裡）
    if exe_dir:
        internal_dir = os.path.join(exe_dir, "_internal")
        # 在 --onedir 模式下，_internal 應該總是存在
        if getattr(sys, 'frozen', False) and not meipass_path:
            # --onedir 模式：優先檢查 _internal/Resource
            paths_to_check.extend([
                os.path.join(internal_dir, "Resource", relative_path),
                os.path.join(internal_dir, relative_path),
            ])
        elif os.path.exists(internal_dir):
            # 開發環境或 _internal 存在時也檢查
            paths_to_check.extend([
                os.path.join(internal_dir, "Resource", relative_path),
                os.path.join(internal_dir, relative_path),
            ])
        
        # 3. 可執行文件所在目錄（打包後，用戶應該將資源文件放在這裡）
        paths_to_check.extend([
            os.path.join(exe_dir, relative_path),
            os.path.join(exe_dir, "Resource", relative_path),
            os.path.join(exe_dir, "resources", relative_path),
        ])
    
    # 4. 當前工作目錄
    paths_to_check.extend([
        os.path.join(os.getcwd(), relative_path),
        os.path.join(os.getcwd(), "Resource", relative_path),
        os.path.join(os.getcwd(), "resources", relative_path),
    ])
    
    # 檢查每個路徑
    for p in paths_to_check:
        if os.path.exists(p):
            return p
    
    # 如果都找不到，返回第一個可能的路徑（用於創建文件）
    if meipass_path:
        return os.path.join(meipass_path, relative_path)
    elif exe_dir:
        # 優先返回 _internal/Resource 路徑（--onedir 模式）
        internal_resource = os.path.join(exe_dir, "_internal", "Resource", relative_path)
        if os.path.exists(os.path.dirname(internal_resource)):
            return internal_resource
        return os.path.join(exe_dir, relative_path)
    else:
        return os.path.join(os.path.dirname(os.path.abspath(__file__)), relative_path)

def get_settings_path():
    return os.path.join(os.path.expanduser("~"), "Desktop", "settings.json")

def get_mail_search_date(today=None):
    """
    依照 r1 版邏輯：
    - 週一、週二：抓上週四
    - 週三、週四：抓本週二
    - 週五、週六、週日：抓本週四
    """
    if today is None:
        today = datetime.date.today()
    weekday = today.weekday()  # 0=Monday, 1=Tuesday, 2=Wednesday, 3=Thursday, 4=Friday, 5=Saturday, 6=Sunday
    if weekday in [0, 1]:
        # 上週四
        search_date = today - datetime.timedelta(days=(weekday + 4))
    elif weekday in [2, 3]:
        # 本週二
        search_date = today - datetime.timedelta(days=weekday - 1)
    else:
        # 本週四
        search_date = today - datetime.timedelta(days=weekday - 3)
    return search_date.strftime("%Y-%m-%d")

# 保留原名稱，供舊代碼呼叫
def get_default_mail_date():
    return get_mail_search_date()

def safe_float(value):
    try:
        if pd.isna(value) or str(value).strip() == "": return 0.0
        val_str = str(value).replace(',', '').replace('$', '').replace('NT', '').strip()
        return float(val_str)
    except: return 0.0

def clean_key(value):
    if pd.isna(value): return ""
    return str(value).strip().upper()

def clean_password(password):
    """清理密碼，移除從 Excel 等來源可能包含的特殊字符，確保可以安全編碼為 ASCII"""
    if not isinstance(password, str):
        password = str(password)
    
    # 先嘗試解碼為 UTF-8（處理可能的編碼問題）
    try:
        if isinstance(password, bytes):
            password = password.decode('utf-8', errors='ignore')
    except:
        pass
    
    # 移除所有不可見字符和特殊空格
    # \xa0 是非斷行空格（non-breaking space），常見於從 Excel 複製的文本
    # \u200b-\u200f 是各種零寬度字符
    # \ufeff 是 BOM 標記
    # \u2028, \u2029 是行分隔符
    # \u00ad 是軟連字符
    
    # 方法1：使用 unicodedata 標準化並過濾
    # 將所有特殊空格和不可見字符替換為普通空格
    cleaned = ''
    for char in password:
        # 檢查是否為不可見字符或特殊空格
        if unicodedata.category(char) in ('Zs', 'Zl', 'Zp', 'Cf'):  # 空格、換行、段落分隔、格式字符
            # 只保留普通空格 (U+0020)
            if char == ' ':
                cleaned += char
            else:
                # 其他特殊空格替換為普通空格
                cleaned += ' '
        elif ord(char) < 32:  # ASCII 控制字符（除了空格）
            # 跳過控制字符
            continue
        elif char == '\xa0':  # 非斷行空格
            cleaned += ' '
        elif ord(char) > 127 and unicodedata.category(char) == 'Cf':  # 其他格式字符
            # 跳過格式字符
            continue
        else:
            cleaned += char
    
    # 方法2：直接替換已知的特殊字符
    special_chars_replacements = {
        '\xa0': ' ',      # 非斷行空格 → 普通空格
        '\u200b': '',     # 零寬度空格 → 移除
        '\u200c': '',     # 零寬度非斷字元 → 移除
        '\u200d': '',     # 零寬度斷字元 → 移除
        '\u200e': '',     # 左到右標記 → 移除
        '\u200f': '',     # 右到左標記 → 移除
        '\ufeff': '',     # BOM → 移除
        '\u2028': ' ',    # 行分隔符 → 空格
        '\u2029': ' ',    # 段落分隔符 → 空格
        '\u00ad': '',     # 軟連字符 → 移除
        '\r': '',         # 回車符 → 移除
        '\n': '',         # 換行符 → 移除
        '\t': ' ',        # 製表符 → 空格
    }
    
    for old_char, new_char in special_chars_replacements.items():
        cleaned = cleaned.replace(old_char, new_char)
    
    # 移除多餘空格並去除首尾空格
    cleaned = ' '.join(cleaned.split())
    
    # 最終檢查：確保可以編碼為 ASCII（如果包含非 ASCII 字符，嘗試轉換）
    try:
        # 嘗試編碼為 ASCII，如果失敗則使用 UTF-8 然後解碼
        cleaned.encode('ascii')
    except UnicodeEncodeError:
        # 如果包含非 ASCII 字符，嘗試保留但確保可以安全編碼
        # 對於密碼，通常應該只包含 ASCII 字符
        # 這裡我們嘗試將非 ASCII 字符轉換為最接近的 ASCII 字符
        try:
            # 使用 NFKD 正規化，然後移除所有非 ASCII 字符
            normalized = unicodedata.normalize('NFKD', cleaned)
            cleaned = ''.join(c for c in normalized if ord(c) < 128)
            # 再次清理空格
            cleaned = ' '.join(cleaned.split())
        except:
            # 如果還是失敗，只保留 ASCII 可打印字符
            cleaned = ''.join(c for c in cleaned if 32 <= ord(c) < 127)
    
    return cleaned

# --- Google Auth ---
def get_user_credentials():
    creds = None
    token_pickle_path = resource_path(TOKEN_PICKLE)
    token_json_path = resource_path(TOKEN_JSON)
    creds_path = resource_path(CREDENTIALS_FILE)

    if os.path.exists(token_pickle_path):
        try:
            with open(token_pickle_path, 'rb') as token:
                creds = pickle.load(token)
        except: pass

    if not creds or not creds.valid:
        if os.path.exists(token_json_path):
            try:
                creds = Credentials.from_authorized_user_file(token_json_path, SCOPES)
            except: pass

    if not creds or not creds.valid:
        if creds and creds.expired and creds.refresh_token:
            try:
                creds.refresh(Request())
            except: creds = None
        
        if not creds and os.path.exists(creds_path):
            flow = InstalledAppFlow.from_client_secrets_file(creds_path, SCOPES)
            creds = flow.run_local_server(port=0)
            with open(token_json_path, 'w') as token:
                token.write(creds.to_json())
    return creds

def get_gdrive_service():
    creds = get_user_credentials()
    if creds:
        return build('drive', 'v3', credentials=creds)
    return None

def upload_to_drive_and_share(file_path):
    service = get_gdrive_service()
    if not service: raise Exception("無法取得 Google Drive 權限")
    file_metadata = {'name': os.path.basename(file_path)}
    media = MediaFileUpload(file_path, resumable=True)
    file = service.files().create(body=file_metadata, media_body=media, fields='id').execute()
    file_id = file.get('id')
    try:
        service.permissions().create(fileId=file_id, body={'type': 'domain', 'role': 'writer', 'domain': 'gemteks.com'}).execute()
    except: pass
    return f'https://drive.google.com/file/d/{file_id}/view'

# ================= 登入視窗 =================
class LoginWindow:
    def __init__(self, root):
        self.root = root
        self.root.title("登入")
        # 自适应屏幕大小
        screen_width = self.root.winfo_screenwidth()
        screen_height = self.root.winfo_screenheight()
        window_width = min(450, int(screen_width * 0.4))
        window_height = min(250, int(screen_height * 0.3))
        x = (screen_width - window_width) // 2
        y = (screen_height - window_height) // 2
        self.root.geometry(f"{window_width}x{window_height}+{x}+{y}")
        # 背景圖片延遲載入（避免阻塞視窗顯示）
        def load_bg_image():
            try:
                if PIL_AVAILABLE:
                    bg_image_path = resource_path("ChatGPT Image 2025年7月21日 上午09_42_25.png")
                    if os.path.exists(bg_image_path):
                        bg_image = Image.open(bg_image_path)
                        bg_image = bg_image.resize((450, 250), Image.LANCZOS)
                        self.bg_photo = ImageTk.PhotoImage(bg_image)
                        self.bg_label = tk.Label(self.root, image=self.bg_photo)
                        self.bg_label.place(x=0, y=0, relwidth=1, relheight=1)
                        self.bg_label.lower()
            except: pass
        # 在視窗顯示後再載入背景圖片
        self.root.after(100, load_bg_image)
        
        tk.Label(self.root, text="請輸入 Gmail 登入資訊", font=("Arial", 14, "bold"), fg='#222', bg='#ffffff').place(x=80, y=20)
        tk.Label(self.root, text="帳號:", font=("Arial", 12), bg='#ffffff').place(x=60, y=70)
        self.email_entry = ttk.Entry(self.root, width=20)
        self.email_entry.place(x=120, y=70, width=150)
        tk.Label(self.root, text="@gemteks.com", font=("Arial", 10), bg='#ffffff').place(x=280, y=70)
        tk.Label(self.root, text="密碼:", font=("Arial", 12), bg='#ffffff').place(x=60, y=110)
        self.password_entry = ttk.Entry(self.root, width=20, show="*")
        self.password_entry.place(x=120, y=110, width=150)
        
        # 綁定粘貼事件，自動清理特殊字符
        def on_paste(event):
            try:
                # 獲取剪貼板內容
                clipboard_text = self.root.clipboard_get()
                # 清理特殊字符
                cleaned_text = clean_password(clipboard_text)
                # 清除輸入框並插入清理後的文本
                self.password_entry.delete(0, tk.END)
                self.password_entry.insert(0, cleaned_text)
                # 如果清理後的文本不同，也更新剪貼板（方便用戶知道已清理）
                if cleaned_text != clipboard_text:
                    self.root.clipboard_clear()
                    self.root.clipboard_append(cleaned_text)
                # 阻止預設的貼上行為（因為我們已經手動插入了清理後的文本）
                return "break"
            except Exception as e:
                # 如果剪貼板操作失敗，嘗試使用預設行為
                pass
        
        # 綁定 Ctrl+V 和 Shift+Insert（粘貼快捷鍵）
        self.password_entry.bind('<Control-v>', on_paste)
        self.password_entry.bind('<Shift-Insert>', on_paste)
        # 也綁定右鍵貼上
        self.password_entry.bind('<Button-3>', lambda e: self.root.after(100, lambda: on_paste(None)))
        
        self.show_pass_var = tk.BooleanVar()
        self.show_pass_cb = tk.Checkbutton(self.root, text="顯示", variable=self.show_pass_var, command=self.toggle_password, bg='#ffffff')
        self.show_pass_cb.place(x=280, y=110)
        ttk.Button(self.root, text="登入", command=self.login).place(x=180, y=160, width=80)
        self.root.bind('<Return>', lambda e: self.login())
        
    def toggle_password(self):
        if self.show_pass_var.get(): self.password_entry.config(show='')
        else: self.password_entry.config(show='*')

    def login(self):
        email_prefix = self.email_entry.get().strip()
        password = self.password_entry.get().strip()
        
        # 清理密碼中的特殊字符（特別是從 Excel 複製時可能包含的非斷行空格等）
        password = clean_password(password)
        
        if not email_prefix or not password:
            messagebox.showerror("錯誤", "請輸入帳號和密碼")
            return
        email_account = email_prefix + EMAIL_DOMAIN
        
        # 最終確保密碼可以安全編碼為 ASCII（smtplib 內部可能使用 ASCII）
        try:
            # 強制轉換為 ASCII：先清理，然後只保留 ASCII 字符
            # 這確保 smtplib.login 不會遇到編碼問題
            password_ascii = password.encode('ascii', errors='ignore').decode('ascii')
            # 如果轉換後為空，說明密碼包含太多非 ASCII 字符
            if not password_ascii:
                raise ValueError("密碼包含過多非 ASCII 字符")
            password = password_ascii
        except (UnicodeEncodeError, UnicodeDecodeError, ValueError) as e:
            messagebox.showerror("登入失敗", 
                f"密碼包含無法處理的特殊字符。\n\n"
                f"已自動清理，但密碼可能已損壞。\n"
                f"請重新輸入密碼，避免從 Excel 直接複製。\n\n"
                f"錯誤詳情：{str(e)}")
            return
        
        try:
            context = ssl.create_default_context()
            with smtplib.SMTP_SSL(SMTP_SERVER, SMTP_PORT, context=context) as server:
                # 確保密碼是純 ASCII 字符串，避免 smtplib 內部編碼錯誤
                server.login(email_account, password)
            self.root.destroy()
            main_root = tk.Tk()
            app = MainApplication(main_root, email_account, password)
            main_root.mainloop()
        except (UnicodeEncodeError, UnicodeDecodeError) as e:
            messagebox.showerror("登入失敗", 
                f"密碼編碼錯誤。\n\n"
                f"已自動清理密碼中的特殊字符，但仍有編碼問題。\n"
                f"請重新輸入密碼，避免從 Excel 直接複製。\n\n"
                f"錯誤詳情：{str(e)}")
        except Exception as e:
            error_msg = str(e)
            # 如果是編碼錯誤，提供更友好的提示
            if 'codec' in error_msg.lower() or 'encode' in error_msg.lower() or 'ascii' in error_msg.lower() or 'ordinal not in range' in error_msg.lower():
                messagebox.showerror("登入失敗", 
                    f"密碼編碼錯誤（可能包含從 Excel 複製的特殊字符）。\n\n"
                    f"解決方法：\n"
                    f"1. 請重新手動輸入密碼（不要從 Excel 複製）\n"
                    f"2. 或先將密碼貼到記事本，再複製到這裡\n"
                    f"3. 已自動清理特殊字符，請重試\n\n"
                    f"錯誤詳情：{error_msg}")
            else:
                messagebox.showerror("登入失敗", f"無法登入：{error_msg}")

# ================= 主程式 =================
class MainApplication:
    def __init__(self, root, email_account, password):
        self.root = root
        self.email_account = email_account
        # 確保密碼已清理特殊字符
        self.password = clean_password(password) if isinstance(password, str) else password
        # 從 email_account 提取用戶名（@ 之前的部分）
        self.user_name = email_account.split('@')[0] if '@' in email_account else email_account
        self.root.title("APS郵件工具")
        # 自适应屏幕大小
        screen_width = self.root.winfo_screenwidth()
        screen_height = self.root.winfo_screenheight()
        # 使用屏幕的90%大小，但不超过1600x950
        window_width = min(int(screen_width * 0.9), 1600)
        window_height = min(int(screen_height * 0.9), 950)
        # 居中显示
        x = (screen_width - window_width) // 2
        y = (screen_height - window_height) // 2
        self.root.geometry(f"{window_width}x{window_height}+{x}+{y}")
        self.root.minsize(1200, 700)  # 设置最小尺寸
        self.app_version = "Ver 2.1"  # 應用版本號
        
        # 定義企業級配色方案（參考倉儲管理系統）
        self.colors = {
            'bg_main': '#F5F5F5',           # 主背景色（淺灰）
            'bg_card': '#FFFFFF',           # 卡片背景（白色）
            'bg_primary': '#2C3E50',        # 主色（深藍灰，標題欄）
            'bg_menu': '#34495E',           # 菜單背景色（深灰藍）
            'bg_menu_hover': '#3D566E',     # 菜單懸停色
            'bg_menu_active': '#1ABC9C',    # 菜單激活色（青綠）
            'bg_success': '#27AE60',        # 成功色（綠）
            'bg_warning': '#F39C12',        # 警告色（橙）
            'bg_danger': '#E74C3C',         # 危險色（紅）
            'bg_info': '#3498DB',           # 信息色（藍）
            'bg_status': '#ECF0F1',         # 狀態欄背景（淺灰）
            'text_primary': '#2C3E50',      # 主要文字（深灰）
            'text_secondary': '#7F8C8D',     # 次要文字（中灰）
            'text_menu': '#ECF0F1',         # 菜單文字（淺色）
            'border': '#BDC3C7',            # 邊框色（灰）
            'hover': '#E8E8E8',             # 懸停色（淺灰）
            'accent': '#1ABC9C',            # 強調色（青綠）
            'shadow': '#D5D5D5'             # 陰影色
        }
        
        self.mds_numbers = {fc: '' for fc in FACTORIES}
        self.check_status = {fc: False for fc in FACTORIES}
        self.last_check_time = {fc: None for fc in FACTORIES}  # 記錄上次檢查時間
        self.check_interval = 300000  # 預設 5 分鐘（毫秒）
        self.aps_attachments = []  # 存储格式: [{'name': 'file.xlsx', 'link': 'https://...'}, ...]
        self.demand_attachments = []  # 存储格式: [{'name': 'file.xlsx', 'link': 'https://...'}, ...] 
        self.monitoring = False 
        self.cloud_sync_success = False
        self.demand_summary_running = False  # Demand Summary 執行狀態
        self.demand_pending_data = None  # 儲存待手動發送的資料

        self.settings = {
            "aps_mail": {
                "stop_work_notice": {fc: {"to_emails": "", "cc_emails": ""} for fc in FACTORIES},
                "pr_process": {fc: {"to_emails": "", "cc_emails": ""} for fc in FACTORIES},
                "mo_excess": {fc: {"to_emails": "", "cc_emails": ""} for fc in FACTORIES},
                "iso": {fc: {"to_emails": "", "cc_emails": ""} for fc in FACTORIES},
                "aps_onhand_excess": {"to_emails": "", "cc_emails": ""},
                "demand_summary": {"to_emails": "", "cc_emails": ""},
                "demand_timeout": {"to_emails": "", "cc_emails": ""}  # 超時通知郵件單獨設定
            }
        }

        # 配置 ttk 樣式（只調用一次）
        self.setup_styles()
        
        # 建立界面（先建立 UI，讓用戶看到畫面）
        self.setup_ui()
        
        # 建立狀態欄（在setup_ui之後，因為需要知道窗口大小）
        self.setup_status_bar()
        self.update_status_bar()
        
        # 啟動時間更新
        self.update_time()
        
        # 在背景執行緒載入設定（不阻塞 UI）
        def load_and_refresh():
            self.load_from_google_sheet_safe()
            # 載入完成後更新 UI（需要在主執行緒執行）
            self.root.after(0, self.refresh_ui_values)
            self.root.after(0, self.update_status_bar)
        threading.Thread(target=load_and_refresh, daemon=True).start()

    def load_from_google_sheet_safe(self):
        if not GSHEET_AVAILABLE:
            self.cloud_sync_success = False
            return
        key_path = resource_path(GOOGLE_JSON_FILE)
        if not os.path.exists(key_path):
            self.cloud_sync_success = False
            return
        try:
            scope = ['https://spreadsheets.google.com/feeds', 'https://www.googleapis.com/auth/drive']
            creds = ServiceAccountCredentials.from_json_keyfile_name(key_path, scope)
            client = gspread.authorize(creds)
            sheet = client.open_by_key(GOOGLE_SHEET_ID).get_worksheet(0)
            
            # 處理重複標題行的問題：使用 get_all_values() 手動處理
            all_values = sheet.get_all_values()
            if not all_values or len(all_values) < 2:
                self.cloud_sync_success = False
                return
            
            # 獲取標題行並處理重複
            headers = all_values[0]
            # 處理重複的標題：為重複的標題添加索引
            seen_headers = {}
            processed_headers = []
            for i, header in enumerate(headers):
                header_str = str(header).strip() if header else ""
                if not header_str:
                    header_str = f"Column_{i}"
                if header_str in seen_headers:
                    seen_headers[header_str] += 1
                    processed_headers.append(f"{header_str}_{seen_headers[header_str]}")
                else:
                    seen_headers[header_str] = 0
                    processed_headers.append(header_str)
            
            # 構建記錄列表
            records = []
            for row_values in all_values[1:]:
                if not any(row_values):  # 跳過空行
                    continue
                row_dict = {}
                for i, value in enumerate(row_values):
                    if i < len(processed_headers):
                        row_dict[processed_headers[i]] = value
                records.append(row_dict)
            
            mapping = {
                "stop_work": "stop_work_notice", "pr_process": "pr_process", "mo_excess": "mo_excess",
                "iso": "iso", "aps_excess": "aps_onhand_excess", "demand": "demand_summary",
                "demand_timeout": "demand_timeout"  # 超時通知郵件單獨設定
            }
            for row in records:
                cat = str(row.get('Category', '')).strip()
                fac = str(row.get('Factory', '')).strip()
                typ = str(row.get('Type', '')).strip().lower()
                val = str(row.get('Value', '')).strip()
                if not cat or not typ: continue
                real_cat = mapping.get(cat)
                if not real_cat: continue
                target_key = f"{typ}_emails" 
                if fac in ["ALL", ""]:
                    if isinstance(self.settings["aps_mail"][real_cat], dict) and target_key in self.settings["aps_mail"][real_cat]:
                        self.settings["aps_mail"][real_cat][target_key] = val
                elif fac in FACTORIES:
                    if fac in self.settings["aps_mail"][real_cat]:
                        self.settings["aps_mail"][real_cat][fac][target_key] = val
            self.cloud_sync_success = True
            if hasattr(self, 'last_cloud_sync_error'):
                delattr(self, 'last_cloud_sync_error')
        except Exception as e:
            self.cloud_sync_success = False
            # 保存錯誤信息供後續顯示
            self.last_cloud_sync_error = str(e)

    def manual_refresh_settings(self):
        # 檢查 service_account.json 文件是否存在
        key_path = resource_path(GOOGLE_JSON_FILE)
        if not os.path.exists(key_path):
            # 顯示詳細的錯誤信息
            exe_dir = os.path.dirname(sys.executable) if getattr(sys, 'frozen', False) else os.path.dirname(os.path.abspath(__file__))
            error_msg = f"找不到 service_account.json 文件！\n\n"
            error_msg += f"請確認文件位於以下任一位置：\n"
            
            # 在 --onedir 模式下，優先顯示 _internal\Resource 路徑
            if getattr(sys, 'frozen', False) and not hasattr(sys, '_MEIPASS'):
                error_msg += f"1. {exe_dir}\\_internal\\Resource\\service_account.json\n"
                error_msg += f"2. {exe_dir}\\Resource\\service_account.json\n"
                error_msg += f"3. {exe_dir}\\service_account.json\n"
            else:
                error_msg += f"1. {exe_dir}\\service_account.json\n"
                error_msg += f"2. {exe_dir}\\Resource\\service_account.json\n"
                if getattr(sys, 'frozen', False):
                    error_msg += f"3. {exe_dir}\\_internal\\Resource\\service_account.json\n"
            
            error_msg += f"4. {os.getcwd()}\\Resource\\service_account.json\n"
            error_msg += f"5. {os.getcwd()}\\service_account.json\n\n"
            error_msg += f"當前查找路徑：{key_path}\n\n"
            
            # 添加調試信息
            if getattr(sys, 'frozen', False):
                internal_resource = os.path.join(exe_dir, "_internal", "Resource", GOOGLE_JSON_FILE)
                error_msg += f"調試信息：\n"
                error_msg += f"- exe 目錄: {exe_dir}\n"
                error_msg += f"- _internal 存在: {os.path.exists(os.path.join(exe_dir, '_internal'))}\n"
                error_msg += f"- _internal\\Resource 存在: {os.path.exists(os.path.join(exe_dir, '_internal', 'Resource'))}\n"
                if os.path.exists(os.path.join(exe_dir, '_internal', 'Resource')):
                    resource_files = os.listdir(os.path.join(exe_dir, '_internal', 'Resource'))
                    error_msg += f"- _internal\\Resource 中的文件: {', '.join(resource_files)}\n"
            
            messagebox.showerror("錯誤", error_msg)
            self.cloud_sync_success = False
            self.update_status_bar()
            return
        
        self.load_from_google_sheet_safe()
        self.update_status_bar()
        self.refresh_ui_values()
        if self.cloud_sync_success:
            messagebox.showinfo("成功", "已從 Google Sheet 更新所有設定！")
        else:
            # 顯示更詳細的錯誤信息
            error_msg = "更新失敗，請檢查：\n\n"
            error_msg += "1. service_account.json 文件是否存在且內容正確\n"
            error_msg += "2. 網路連線是否正常\n"
            error_msg += "3. Google Sheet 權限是否正確\n"
            if hasattr(self, 'last_cloud_sync_error'):
                error_msg += f"\n錯誤詳情：{self.last_cloud_sync_error}"
            messagebox.showerror("失敗", error_msg)

    def switch_menu(self, menu_key):
        """切換菜單選項"""
        # 重置所有菜單項樣式
        for key, item in self.menu_items.items():
            if key == menu_key:
                item['frame'].config(bg=self.colors['bg_menu_active'])
                item['label'].config(bg=self.colors['bg_menu_active'], 
                                    fg='white', font=('Microsoft YaHei UI', 9, 'bold'))
            else:
                item['frame'].config(bg=self.colors['bg_menu'])
                item['label'].config(bg=self.colors['bg_menu'], 
                                    fg=self.colors['text_menu'], font=('Microsoft YaHei UI', 9))
        
        self.current_menu = menu_key
        
        # 根據菜單切換標籤頁
        for frame in [self.mail_frame, self.process_frame]:
            frame.pack_forget()
        if menu_key == "mail_send":
            self.mail_frame.pack(fill="both", expand=True)
        elif menu_key == "report_process":
            self.process_frame.pack(fill="both", expand=True)
        # 其他菜單項可以在此添加對應功能（預留）
    
    def update_time(self):
        """更新狀態欄時間"""
        current_time = datetime.datetime.now().strftime("%Y-%m-%d %H:%M")
        if hasattr(self, 'time_label'):
            self.time_label.config(text=current_time)
        self.root.after(60000, self.update_time)  # 每分鐘更新一次
    
    def update_status_bar(self):
        msg = "Status: 系統就緒" if self.cloud_sync_success else "Status: 離線模式"
        if hasattr(self, 'status_bar'):
            self.status_bar.config(text=msg)

    def refresh_ui_values(self):
        for fc, widgets in self.stop_factory_entries.items():
            self.update_text_widget(widgets['to'], self.settings["aps_mail"]["stop_work_notice"][fc]["to_emails"])
            self.update_text_widget(widgets['cc'], self.settings["aps_mail"]["stop_work_notice"][fc]["cc_emails"])
        for fc, widgets in self.pr_email_entries.items():
            self.update_text_widget(widgets['to'], self.settings["aps_mail"]["pr_process"][fc]["to_emails"])
            self.update_text_widget(widgets['cc'], self.settings["aps_mail"]["pr_process"][fc]["cc_emails"])
        for fc, widgets in self.mo_factory_entries.items():
            self.update_text_widget(widgets['to'], self.settings["aps_mail"]["mo_excess"][fc]["to_emails"])
            self.update_text_widget(widgets['cc'], self.settings["aps_mail"]["mo_excess"][fc]["cc_emails"])
        for fc, widgets in self.iso_factory_entries.items():
            self.update_text_widget(widgets['to'], self.settings["aps_mail"]["iso"][fc]["to_emails"])
            self.update_text_widget(widgets['cc'], self.settings["aps_mail"]["iso"][fc]["cc_emails"])
        self.update_text_widget(self.aps_to_entry, self.settings["aps_mail"]["aps_onhand_excess"]["to_emails"])
        self.update_text_widget(self.aps_cc_entry, self.settings["aps_mail"]["aps_onhand_excess"]["cc_emails"])
        if hasattr(self, 'demand_to_entry') and hasattr(self, 'demand_cc_entry'):
            self.update_text_widget(self.demand_to_entry, self.settings["aps_mail"]["demand_summary"]["to_emails"])
            self.update_text_widget(self.demand_cc_entry, self.settings["aps_mail"]["demand_summary"]["cc_emails"])

    def update_text_widget(self, widget, text):
        widget.config(state='normal')
        widget.delete("1.0", tk.END)
        widget.insert("1.0", text)
        widget.config(state=self.get_entry_state())

    def get_entry_state(self):
        return 'disabled' if self.cloud_sync_success else 'normal'
    
    def get_entry_bg(self):
        return '#f0f0f0' if self.cloud_sync_success else '#ffffff'

    def setup_styles(self):
        """配置企業級 ttk 樣式（參考倉儲管理系統）"""
        style = ttk.Style()
        style.theme_use('clam')
        
        # 配置 Notebook 樣式（企業級風格）
        style.configure('TNotebook', background=self.colors['bg_main'], borderwidth=1, 
                       relief='flat', bordercolor=self.colors['border'])
        style.configure('TNotebook.Tab', padding=[15, 8], font=('Microsoft YaHei UI', 9))
        style.map('TNotebook.Tab', 
                  background=[('selected', self.colors['bg_card']), ('!selected', self.colors['bg_main'])],
                  foreground=[('selected', self.colors['text_primary']), ('!selected', self.colors['text_secondary'])],
                  expand=[('selected', [1, 1, 1, 0])])
        
        # 配置 LabelFrame 樣式（企業級風格）
        style.configure('TLabelframe', background=self.colors['bg_card'], borderwidth=1, 
                      relief='solid', bordercolor=self.colors['border'])
        style.configure('TLabelframe.Label', background=self.colors['bg_card'], 
                       foreground=self.colors['text_primary'], font=('Microsoft YaHei UI', 9, 'bold'))
        
        # 配置 Entry 樣式
        style.configure('TEntry', fieldbackground='white', borderwidth=1, relief='solid',
                       bordercolor=self.colors['border'])
        style.map('TEntry', 
                 bordercolor=[('focus', self.colors['bg_info'])],
                 lightcolor=[('focus', self.colors['bg_info'])],
                 darkcolor=[('focus', self.colors['bg_info'])])
        
        # 配置 Scrollbar 樣式
        style.configure('TScrollbar', background=self.colors['border'], 
                       troughcolor=self.colors['bg_main'], borderwidth=1, 
                       arrowcolor=self.colors['text_secondary'])
        
        # 配置按鈕樣式（企業級風格）
        style.configure('Primary.TButton', background=self.colors['bg_info'], foreground='white',
                       font=('Microsoft YaHei UI', 9), padding=(12, 6), borderwidth=1, relief='raised')
        style.map('Primary.TButton', 
                 background=[('active', '#2980B9'), ('pressed', '#21618C')])
        
        style.configure('Success.TButton', background=self.colors['bg_success'], foreground='white',
                       font=('Microsoft YaHei UI', 9), padding=(12, 6), borderwidth=1, relief='raised')
        style.map('Success.TButton',
                 background=[('active', '#229954'), ('pressed', '#1E8449')])
        
        style.configure('Warning.TButton', background=self.colors['bg_warning'], foreground='white',
                       font=('Microsoft YaHei UI', 9), padding=(12, 6), borderwidth=1, relief='raised')
        style.map('Warning.TButton',
                 background=[('active', '#D68910'), ('pressed', '#B9770E')])
        
        style.configure('Danger.TButton', background=self.colors['bg_danger'], foreground='white',
                       font=('Microsoft YaHei UI', 9), padding=(12, 6), borderwidth=1, relief='raised')
        style.map('Danger.TButton',
                 background=[('active', '#C0392B'), ('pressed', '#A93226')])
        
        style.configure('Info.TButton', background=self.colors['bg_info'], foreground='white',
                       font=('Microsoft YaHei UI', 9), padding=(12, 6), borderwidth=1, relief='raised')
        style.map('Info.TButton',
                 background=[('active', '#2980B9'), ('pressed', '#21618C')])
        
        # 小按鈕樣式
        style.configure('Small.TButton', font=('Microsoft YaHei UI', 8), padding=(8, 4))
    
    def setup_ui(self):
        # ========== 1. 頂部標題欄（參考倉儲管理系統） ==========
        title_bar = tk.Frame(self.root, bg=self.colors['bg_primary'], height=35)
        title_bar.pack(side=tk.TOP, fill=tk.X)
        title_bar.pack_propagate(False)
        
        # 左側：版本號
        version_label = tk.Label(title_bar, text=self.app_version, bg=self.colors['bg_primary'], 
                                fg='white', font=('Microsoft YaHei UI', 9))
        version_label.pack(side=tk.LEFT, padx=10, pady=5)
        
        # 中間：應用名稱
        app_title = tk.Label(title_bar, text="APS郵件工具", bg=self.colors['bg_primary'], 
                            fg='white', font=('Microsoft YaHei UI', 14, 'bold'))
        app_title.pack(side=tk.LEFT, expand=True, pady=5)
        
        # 右側：工具按鈕區域
        tool_frame = tk.Frame(title_bar, bg=self.colors['bg_primary'])
        tool_frame.pack(side=tk.RIGHT, padx=10, pady=5)
        
        refresh_btn = tk.Button(tool_frame, text="重新讀取雲端設定", command=self.manual_refresh_settings, 
                               bg='#E74C3C', fg='white', font=('Microsoft YaHei UI', 16),
                               relief='flat', padx=10, pady=3, cursor='hand2',
                               activebackground='#C0392B', activeforeground='white',
                               bd=1, highlightthickness=0)
        refresh_btn.pack(side=tk.LEFT, padx=3)
        refresh_btn.bind('<Enter>', lambda e: refresh_btn.config(bg='#C0392B'))
        refresh_btn.bind('<Leave>', lambda e: refresh_btn.config(bg='#E74C3C'))
        
        # ========== 2. 主容器（左側菜單 + 右側內容） ==========
        main_container = tk.Frame(self.root, bg=self.colors['bg_main'])
        main_container.pack(fill="both", expand=True)
        
        # ========== 3. 左側導航菜單（Tools面板） ==========
        menu_frame = tk.Frame(main_container, bg=self.colors['bg_menu'], width=200)
        menu_frame.pack(side=tk.LEFT, fill=tk.Y)
        menu_frame.pack_propagate(False)
        
        # Tools標題
        tools_title = tk.Label(menu_frame, text="Tools", bg=self.colors['bg_menu'], 
                              fg=self.colors['text_menu'], font=('Microsoft YaHei UI', 11, 'bold'),
                              anchor='w', padx=15, pady=10)
        tools_title.pack(fill=tk.X)
        
        # 分隔線
        separator1 = tk.Frame(menu_frame, bg=self.colors['bg_menu_hover'], height=1)
        separator1.pack(fill=tk.X, padx=10)
        
        # 菜單項（參考倉儲管理系統的菜單結構）
        self.menu_items = {}
        menu_config = [
            ("郵件發送功能", "mail_send", "📧"),
            ("報表處理", "report_process", "📊"),
        ]
        
        self.current_menu = "mail_send"  # 預設選中郵件發送功能
        
        for menu_text, menu_key, icon in menu_config:
            menu_item = tk.Frame(menu_frame, bg=self.colors['bg_menu'], cursor='hand2')
            menu_item.pack(fill=tk.X, padx=5, pady=2)
            
            # 菜單項內容
            menu_label = tk.Label(menu_item, text=f"{icon} {menu_text}", 
                                 bg=self.colors['bg_menu'], fg=self.colors['text_menu'],
                                 font=('Microsoft YaHei UI', 9), anchor='w', padx=15, pady=8)
            menu_label.pack(fill=tk.X)
            
            # 綁定事件
            def make_handler(key):
                def handler(event):
                    self.switch_menu(key)
                return handler
            
            menu_item.bind('<Button-1>', make_handler(menu_key))
            menu_label.bind('<Button-1>', make_handler(menu_key))
            
            # 高亮效果
            def make_enter(key):
                def handler(event):
                    if self.current_menu != key:
                        event.widget.master.config(bg=self.colors['bg_menu_hover'])
                        event.widget.config(bg=self.colors['bg_menu_hover'])
                return handler
            
            def make_leave(key):
                def handler(event):
                    if self.current_menu != key:
                        event.widget.master.config(bg=self.colors['bg_menu'])
                        event.widget.config(bg=self.colors['bg_menu'])
                return handler
            
            menu_item.bind('<Enter>', make_enter(menu_key))
            menu_item.bind('<Leave>', make_leave(menu_key))
            menu_label.bind('<Enter>', make_enter(menu_key))
            menu_label.bind('<Leave>', make_leave(menu_key))
            
            self.menu_items[menu_key] = {
                'frame': menu_item,
                'label': menu_label
            }
        
        # ========== 4. 右側主內容區域（依左側選單切換） ==========
        content_frame = tk.Frame(main_container, bg=self.colors['bg_main'])
        content_frame.pack(side=tk.RIGHT, fill="both", expand=True)
        
        self.content_container = tk.Frame(content_frame, bg=self.colors['bg_main'])
        self.content_container.pack(fill="both", expand=True, padx=2, pady=2)
        
        # 兩個主要內容頁，預設只顯示郵件發送
        self.mail_frame = tk.Frame(self.content_container, bg=self.colors['bg_main'])
        self.process_frame = tk.Frame(self.content_container, bg=self.colors['bg_main'])
        
        self.setup_merged_tab(self.mail_frame)
        self.setup_process_tab(self.process_frame)
        
        # 初始化菜單高亮
        self.switch_menu("mail_send")
    
    def setup_status_bar(self):
        """建立底部狀態欄（參考倉儲管理系統）"""
        status_container = tk.Frame(self.root, bg=self.colors['bg_status'], height=30)
        status_container.pack(side=tk.BOTTOM, fill=tk.X)
        status_container.pack_propagate(False)
        
        # 中間：狀態信息
        self.status_bar = tk.Label(status_container, text="Status: 系統就緒", 
                                   bg=self.colors['bg_status'], fg=self.colors['text_primary'],
                                   font=('Microsoft YaHei UI', 9))
        self.status_bar.pack(side=tk.LEFT, expand=True, padx=10)
        
        # 右側：用戶信息和時間
        right_status = tk.Frame(status_container, bg=self.colors['bg_status'])
        right_status.pack(side=tk.RIGHT, padx=10, pady=5)
        
        # 用戶信息
        user_info = f"登入者: {self.user_name}"
        user_label = tk.Label(right_status, text=user_info, bg=self.colors['bg_status'],
                             fg=self.colors['text_primary'], font=('Microsoft YaHei UI', 8))
        user_label.pack(side=tk.LEFT, padx=5)
        
        # 時間標籤
        current_time = datetime.datetime.now().strftime("%Y-%m-%d %H:%M")
        self.time_label = tk.Label(right_status, text=current_time, bg=self.colors['bg_status'],
                                   fg=self.colors['text_primary'], font=('Microsoft YaHei UI', 8))
        self.time_label.pack(side=tk.LEFT, padx=5)

    def setup_merged_tab(self, parent):
        # 改為無卷軸的容器（直接填滿）
        container = tk.Frame(parent, bg=self.colors['bg_main'])
        container.pack(fill="both", expand=True, padx=6, pady=6)
        container.grid_columnconfigure(0, weight=1, minsize=350, uniform="col")
        container.grid_columnconfigure(1, weight=1, minsize=350, uniform="col")
        container.grid_columnconfigure(2, weight=1, minsize=350, uniform="col")
        
        # 左欄（更緊湊的間距）
        left_frame = tk.Frame(container, bg=self.colors['bg_main'])
        left_frame.grid(row=0, column=0, sticky="nsew", padx=(0, 4))
        self.setup_left_section(left_frame)
        
        # 中欄
        mid_frame = tk.Frame(container, bg=self.colors['bg_main'])
        mid_frame.grid(row=0, column=1, sticky="nsew", padx=2)
        self.setup_middle_section(mid_frame)
        
        # 右欄
        right_frame = tk.Frame(container, bg=self.colors['bg_main'])
        right_frame.grid(row=0, column=2, sticky="nsew", padx=(4, 0))
        self.setup_right_section(right_frame)
        
    def setup_left_section(self, parent):
        # 直接使用 Frame，不使用内部滚动条（只使用主窗口滚动）
        left_scrollable = tk.Frame(parent, bg=self.colors['bg_main'])
        left_scrollable.pack(fill="both", expand=True)
        
        # 停工通知（改進版 - 更緊湊、更美觀）
        stop_frame = ttk.LabelFrame(left_scrollable, text="1. 停工通知", padding=(10, 6))
        stop_frame.pack(pady=4, padx=2, fill="x")
        nb = ttk.Notebook(stop_frame)
        nb.pack(pady=3, padx=2, fill="both", expand=True)
        self.stop_factory_entries = {}
        self.stop_date_entries = {}
        self.stop_time_entries = {}
        for fc, fd in FACTORIES.items():
            tab = tk.Frame(nb, bg=self.colors['bg_card'])
            nb.add(tab, text=fd['name'])
            
            # 使用更緊湊的布局（優化高度）
            ttk.Label(tab, text="收件者 (To):", font=('Microsoft YaHei UI', 9)).grid(row=0, column=0, sticky="w", pady=(3, 1), padx=(5, 5))
            to_entry = tk.Text(tab, width=42, height=2, font=("Microsoft YaHei UI", 9), wrap="word",
                             relief='solid', borderwidth=1, bg='white')
            to_entry.grid(row=0, column=1, sticky="ew", pady=(3, 1), padx=(0, 5))
            to_entry.insert("1.0", self.settings["aps_mail"]["stop_work_notice"][fc]["to_emails"])
            to_entry.config(state=self.get_entry_state(), bg=self.get_entry_bg())
            tab.grid_columnconfigure(1, weight=1)
            
            ttk.Label(tab, text="副本 (Cc):", font=('Microsoft YaHei UI', 9)).grid(row=1, column=0, sticky="w", pady=1, padx=(5, 5))
            cc_entry = tk.Text(tab, width=42, height=1, font=("Microsoft YaHei UI", 9), wrap="word",
                             relief='solid', borderwidth=1, bg='white')
            cc_entry.grid(row=1, column=1, sticky="ew", pady=1, padx=(0, 5))
            cc_entry.insert("1.0", self.settings["aps_mail"]["stop_work_notice"][fc]["cc_emails"])
            cc_entry.config(state=self.get_entry_state(), bg=self.get_entry_bg())
            
            dt_container = tk.Frame(tab, bg=self.colors['bg_card'])
            dt_container.grid(row=2, column=1, sticky="w", pady=3, padx=(0, 5))
            ttk.Label(tab, text="時間:", font=('Microsoft YaHei UI', 9)).grid(row=2, column=0, sticky="w", pady=3, padx=(5, 5))
            date_entry = DateEntry(dt_container, width=12, date_pattern="yyyy-mm-dd")
            date_entry.pack(side=tk.LEFT, padx=(0, 8))
            time_entry = ttk.Entry(dt_container, width=8)
            time_entry.pack(side=tk.LEFT)
            time_entry.insert(0, datetime.datetime.now().strftime("%H:%M"))
            
            send_btn = ttk.Button(tab, text="📤 發送通知", command=lambda f=fc: self.send_stop_work_mail(f), 
                                 style='Success.TButton')
            send_btn.grid(row=3, column=0, columnspan=2, pady=(5, 3), padx=5, sticky="ew")
            self.stop_factory_entries[fc] = {'to': to_entry, 'cc': cc_entry}
            self.stop_date_entries[fc] = date_entry
            self.stop_time_entries[fc] = time_entry

        pr_frame = ttk.LabelFrame(left_scrollable, text="2. PR流程中未納入", padding=(10, 6))
        pr_frame.pack(pady=4, padx=2, fill="x")
        pr_nb = ttk.Notebook(pr_frame)
        pr_nb.pack(pady=3, padx=2, fill="both", expand=True)
        self.pr_email_entries = {}
        for fc, fd in FACTORIES.items():
            tab = tk.Frame(pr_nb, bg=self.colors['bg_card'])
            pr_nb.add(tab, text=fd['name'])
            
            ttk.Label(tab, text="收件者 (To):", font=('Microsoft YaHei UI', 9)).grid(row=0, column=0, sticky="w", pady=(3, 1), padx=(5, 5))
            to_entry = tk.Text(tab, width=42, height=2, font=("Microsoft YaHei UI", 9), wrap="word",
                             relief='solid', borderwidth=1, bg='white')
            to_entry.grid(row=0, column=1, sticky="ew", pady=(3, 1), padx=(0, 5))
            to_entry.insert("1.0", self.settings["aps_mail"]["pr_process"][fc]["to_emails"])
            to_entry.config(state=self.get_entry_state(), bg=self.get_entry_bg())
            tab.grid_columnconfigure(1, weight=1)
            
            ttk.Label(tab, text="副本 (Cc):", font=('Microsoft YaHei UI', 9)).grid(row=1, column=0, sticky="w", pady=1, padx=(5, 5))
            cc_entry = tk.Text(tab, width=42, height=1, font=("Microsoft YaHei UI", 9), wrap="word",
                             relief='solid', borderwidth=1, bg='white')
            cc_entry.grid(row=1, column=1, sticky="ew", pady=1, padx=(0, 5))
            cc_entry.insert("1.0", self.settings["aps_mail"]["pr_process"][fc]["cc_emails"])
            cc_entry.config(state=self.get_entry_state(), bg=self.get_entry_bg())
            
            check_btn = ttk.Button(tab, text="📤 查詢並發送", command=lambda f=fc: self.check_pr(f), 
                                  style='Success.TButton')
            check_btn.grid(row=2, column=0, columnspan=2, pady=(5, 3), padx=5, sticky="ew")
            self.pr_email_entries[fc] = {'to': to_entry, 'cc': cc_entry}

        mds_frame = ttk.LabelFrame(parent, text="3. MDS Name (復工通知)輸入YYWW-版本", padding=(10, 5))
        mds_frame.pack(pady=5, padx=5, fill="x")
        
        # 控制按鈕區域（改進版）
        control_frame = tk.Frame(mds_frame, bg=self.colors['bg_card'])
        control_frame.pack(fill="x", pady=(0, 8))
        ttk.Button(control_frame, text="🔄 全部更新", width=12, command=self.update_all_mds, 
                  style='Primary.TButton').pack(side=tk.LEFT, padx=(0, 5))
        ttk.Button(control_frame, text="⏹ 全部停止", width=12, command=self.stop_all_mds_check, 
                  style='Danger.TButton').pack(side=tk.LEFT, padx=(0, 5))
        ttk.Button(control_frame, text="▶ 立即檢查", width=12, command=self.manual_check_all, 
                  style='Info.TButton').pack(side=tk.LEFT)
        
        self.mds_entries = {}
        self.mds_status_indicators = {}  # 狀態指示器
        for fc, fd in FACTORIES.items():
            row = tk.Frame(mds_frame, bg=self.colors['bg_card'])
            row.pack(fill="x", pady=3, padx=2)
            
            # 狀態指示器（圓點）
            status_canvas = tk.Canvas(row, width=14, height=14, highlightthickness=0, bg=self.colors['bg_card'])
            status_canvas.pack(side=tk.LEFT, padx=(0, 6))
            indicator = status_canvas.create_oval(3, 3, 11, 11, fill="#CCCCCC", outline="", width=0)
            self.mds_status_indicators[fc] = {'canvas': status_canvas, 'indicator': indicator}
            
            ttk.Label(row, text=f"{fd['name']}:", font=("Microsoft YaHei UI", 9)).pack(side=tk.LEFT, padx=(0, 4))
            entry = ttk.Entry(row, width=12, font=("Microsoft YaHei UI", 9))
            entry.pack(side=tk.LEFT, padx=(0, 4))
            entry.bind('<FocusOut>', lambda e, f=fc: self.validate_mds_format(f))
            entry.bind('<Return>', lambda e, f=fc: self.update_mds(f))
            ttk.Button(row, text="更新", command=lambda f=fc: self.update_mds(f), 
                      style='Small.TButton').pack(side=tk.LEFT, padx=(0, 3))
            ttk.Button(row, text="停止", command=lambda f=fc: self.stop_mds_check(f), 
                      style='Small.TButton').pack(side=tk.LEFT)
            
            # 上次檢查時間標籤
            last_check_label = tk.Label(row, text="", font=("Microsoft YaHei UI", 8), 
                                       fg=self.colors['text_secondary'], bg=self.colors['bg_card'])
            last_check_label.pack(side=tk.RIGHT, padx=(5, 0))
            if not hasattr(self, 'mds_last_check_labels'):
                self.mds_last_check_labels = {}
            self.mds_last_check_labels[fc] = last_check_label
            
            self.mds_entries[fc] = entry
        
        # 狀態標籤（改進版 - 更緊湊）
        status_frame = tk.Frame(mds_frame, bg=self.colors['bg_card'])
        status_frame.pack(fill="x", pady=(4, 2), padx=2)
        self.mds_status_label = tk.Label(status_frame, text="MDS 搜尋狀態：待機中", 
                                        bg=self.colors['bg_card'], font=("Microsoft YaHei UI", 9), 
                                        anchor="w", justify="left", fg=self.colors['text_secondary'])
        self.mds_status_label.pack(side=tk.LEFT, fill="x", expand=True)
        
        # 檢查間隔設定（改進版）
        interval_frame = tk.Frame(mds_frame, bg=self.colors['bg_card'])
        interval_frame.pack(fill="x", pady=(2, 0), padx=2)
        ttk.Label(interval_frame, text="檢查間隔:", font=("Microsoft YaHei UI", 8)).pack(side=tk.LEFT, padx=(0, 5))
        interval_var = tk.StringVar(value="5")
        interval_spin = ttk.Spinbox(interval_frame, from_=1, to=60, width=6, textvariable=interval_var, 
                                     command=lambda: setattr(self, 'check_interval', int(interval_var.get()) * 60000),
                                     font=("Microsoft YaHei UI", 8))
        interval_spin.pack(side=tk.LEFT)
        ttk.Label(interval_frame, text="分鐘", font=("Microsoft YaHei UI", 8), 
                 foreground=self.colors['text_secondary']).pack(side=tk.LEFT, padx=(4, 0))
        self.check_interval_var = interval_var

    def setup_middle_section(self, parent):
        # 直接使用 Frame，不使用内部滚动条（只使用主窗口滚动）
        mid_scrollable = tk.Frame(parent, bg=self.colors['bg_main'])
        mid_scrollable.pack(fill="both", expand=True)
        
        mo_frame = ttk.LabelFrame(mid_scrollable, text="4. Mo Excess", padding=(10, 6))
        mo_frame.pack(fill=tk.X, pady=(0, 6))
        mo_nb = ttk.Notebook(mo_frame)
        mo_nb.pack(fill="both", expand=True, padx=2, pady=4)
        self.mo_factory_entries = {}
        self.mo_excel_texts = {}
        self.mo_date_entries = {}
        for fc, fd in FACTORIES.items():
            tab = tk.Frame(mo_nb, bg=self.colors['bg_card'])
            mo_nb.add(tab, text=fd['name'])
            
            ttk.Label(tab, text="收件者 (To):", font=('Microsoft YaHei UI', 9)).grid(row=0, column=0, sticky="w", pady=(3, 1), padx=(5, 5))
            to_entry = tk.Text(tab, width=42, height=2, font=("Microsoft YaHei UI", 9), wrap="word",
                             relief='solid', borderwidth=1, bg='white')
            to_entry.grid(row=0, column=1, sticky="ew", pady=(3, 1), padx=(0, 5))
            to_entry.insert("1.0", self.settings["aps_mail"]["mo_excess"][fc]["to_emails"])
            to_entry.config(state=self.get_entry_state(), bg=self.get_entry_bg())
            tab.grid_columnconfigure(1, weight=1)
            
            ttk.Label(tab, text="副本 (Cc):", font=('Microsoft YaHei UI', 9)).grid(row=1, column=0, sticky="w", pady=1, padx=(5, 5))
            cc_entry = tk.Text(tab, width=42, height=1, font=("Microsoft YaHei UI", 9), wrap="word",
                             relief='solid', borderwidth=1, bg='white')
            cc_entry.grid(row=1, column=1, sticky="ew", pady=1, padx=(0, 5))
            cc_entry.insert("1.0", self.settings["aps_mail"]["mo_excess"][fc]["cc_emails"])
            cc_entry.config(state=self.get_entry_state(), bg=self.get_entry_bg())
            
            ttk.Label(tab, text="搜尋日期:", font=('Microsoft YaHei UI', 9)).grid(row=2, column=0, sticky="w", pady=3, padx=(5, 5))
            date_entry = DateEntry(tab, width=12, date_pattern="yyyy-mm-dd")
            date_entry.set_date(get_mail_search_date())
            date_entry.grid(row=2, column=1, sticky="w", padx=(0, 5))
            
            ttk.Label(tab, text="Excel 貼上:", font=('Microsoft YaHei UI', 9)).grid(row=3, column=0, sticky="nw", pady=(3, 1), padx=(5, 5))
            excel_text = scrolledtext.ScrolledText(tab, height=4, width=42, font=("Microsoft YaHei UI", 9),
                                                  relief='solid', borderwidth=1, bg='white')
            excel_text.grid(row=3, column=1, sticky="ew", pady=(3, 1), padx=(0, 5))
            
            btn_frame = tk.Frame(tab, bg=self.colors['bg_card'])
            btn_frame.grid(row=4, column=0, columnspan=2, pady=(4, 3), padx=5, sticky="ew")
            btn_frame.grid_columnconfigure(0, weight=1)
            btn_frame.grid_columnconfigure(1, weight=1)
            ttk.Button(btn_frame, text="📤 發送 MO Excess", command=lambda f=fc: self.send_mo_excess_mail(f, True), 
                      style='Success.TButton').grid(row=0, column=0, padx=(0, 3), sticky="ew")
            ttk.Button(btn_frame, text="📤 無Cancelled MO", command=lambda f=fc: self.send_mo_excess_no_cancel(f), 
                      style='Info.TButton').grid(row=0, column=1, padx=(3, 0), sticky="ew")
            self.mo_factory_entries[fc] = {'to': to_entry, 'cc': cc_entry}
            self.mo_date_entries[fc] = date_entry
            self.mo_excel_texts[fc] = excel_text

        iso_frame = ttk.LabelFrame(mid_scrollable, text="5. Iso Status", padding=(10, 6))
        iso_frame.pack(fill=tk.X, pady=(0, 4))
        iso_nb = ttk.Notebook(iso_frame)
        iso_nb.pack(fill="both", expand=True, padx=2, pady=3)
        self.iso_factory_entries = {}
        self.iso_excel_texts = {}
        self.iso_date_entries = {}
        for fc, fd in FACTORIES.items():
            tab = tk.Frame(iso_nb, bg="#f0f0f0")
            iso_nb.add(tab, text=fd['name'])
            ttk.Label(tab, text="To:").grid(row=0, column=0, sticky="w")
            to_entry = tk.Text(tab, width=55, height=3)
            to_entry.grid(row=0, column=1)
            to_entry.insert("1.0", self.settings["aps_mail"]["iso"][fc]["to_emails"])
            to_entry.config(state=self.get_entry_state(), bg=self.get_entry_bg())
            ttk.Label(tab, text="Cc:").grid(row=1, column=0, sticky="w")
            cc_entry = tk.Text(tab, width=55, height=2)
            cc_entry.grid(row=1, column=1)
            cc_entry.insert("1.0", self.settings["aps_mail"]["iso"][fc]["cc_emails"])
            cc_entry.config(state=self.get_entry_state(), bg=self.get_entry_bg())
            ttk.Label(tab, text="日期:").grid(row=2, column=0)
            date_entry = DateEntry(tab, width=12, date_pattern="yyyy-mm-dd")
            date_entry.set_date(get_mail_search_date())
            date_entry.grid(row=2, column=1, sticky="w")
            ttk.Label(tab, text="Excel貼上:").grid(row=3, column=0)
            excel_text = scrolledtext.ScrolledText(tab, height=4, width=50)
            excel_text.grid(row=3, column=1)
            btn_frame = tk.Frame(tab, bg=self.colors['bg_card'])
            btn_frame.grid(row=4, column=0, columnspan=2, pady=5)
            btn_frame.grid_columnconfigure(0, weight=1)
            btn_frame.grid_columnconfigure(1, weight=1)
            ttk.Button(btn_frame, text="📤 有Cancel ISO", command=lambda f=fc: self.send_iso_status_mail(f, True),
                      style='Success.TButton').grid(row=0, column=0, padx=(0, 3), sticky="ew")
            ttk.Button(btn_frame, text="📤 無Cancelled ISO", command=lambda f=fc: self.send_iso_status_no_cancel(f),
                      style='Info.TButton').grid(row=0, column=1, padx=(3, 0), sticky="ew")
            self.iso_factory_entries[fc] = {'to': to_entry, 'cc': cc_entry}
            self.iso_date_entries[fc] = date_entry
            self.iso_excel_texts[fc] = excel_text

    def setup_right_section(self, parent):
        # 改為無卷軸的容器
        right_scrollable = tk.Frame(parent, bg=self.colors['bg_main'])
        right_scrollable.pack(fill="both", expand=True)
        
        aps_frame = ttk.LabelFrame(right_scrollable, text="6. APS ON HAND EXCESS", padding=(12, 8))
        aps_frame.pack(fill=tk.X, pady=(0, 6))
        
        ttk.Label(aps_frame, text="收件者 (To):", font=('Microsoft YaHei UI', 9)).pack(anchor="w", pady=(1, 1), padx=5)
        self.aps_to_entry = tk.Text(aps_frame, width=42, height=2, font=("Microsoft YaHei UI", 9), wrap="word",
                                   relief='solid', borderwidth=1, bg='white')
        self.aps_to_entry.pack(fill="x", padx=5, pady=(0, 3))
        self.aps_to_entry.insert("1.0", self.settings["aps_mail"]["aps_onhand_excess"]["to_emails"])
        self.aps_to_entry.config(state=self.get_entry_state(), bg=self.get_entry_bg())
        
        ttk.Label(aps_frame, text="副本 (Cc):", font=('Microsoft YaHei UI', 9)).pack(anchor="w", pady=(1, 1), padx=5)
        self.aps_cc_entry = tk.Text(aps_frame, width=42, height=1, font=("Microsoft YaHei UI", 9), wrap="word",
                                   relief='solid', borderwidth=1, bg='white')
        self.aps_cc_entry.pack(fill="x", padx=5, pady=(0, 3))
        self.aps_cc_entry.insert("1.0", self.settings["aps_mail"]["aps_onhand_excess"]["cc_emails"])
        self.aps_cc_entry.config(state=self.get_entry_state(), bg=self.get_entry_bg())
        
        ttk.Label(aps_frame, text="MDS Name (YYWW-版本):", font=('Microsoft YaHei UI', 9)).pack(anchor="w", pady=(1, 1), padx=5)
        self.aps_mds_entry = ttk.Entry(aps_frame, font=("Microsoft YaHei UI", 9))
        self.aps_mds_entry.pack(fill="x", padx=5, pady=(0, 3))
        
        ttk.Label(aps_frame, text="附件列表:", font=('Microsoft YaHei UI', 9)).pack(anchor="w", pady=(1, 1), padx=5)
        self.aps_attachment_listbox = tk.Listbox(aps_frame, height=2, font=("Microsoft YaHei UI", 9),
                                                relief='solid', borderwidth=1, bg='white')
        self.aps_attachment_listbox.pack(fill="x", padx=5, pady=(0, 3))
        
        btn_frame = tk.Frame(aps_frame, bg=self.colors['bg_card'])
        btn_frame.pack(fill="x", pady=5, padx=5)
        btn_frame.grid_columnconfigure(0, weight=1)
        btn_frame.grid_columnconfigure(1, weight=1)
        btn_frame.grid_columnconfigure(2, weight=1)
        btn_frame.grid_columnconfigure(3, weight=1)
        ttk.Button(btn_frame, text="📁 上傳", command=lambda: self.aps_upload_to_drive(self.aps_attachment_listbox, self.aps_attachments), 
                  style='Info.TButton').grid(row=0, column=0, padx=2, sticky="ew")
        ttk.Button(btn_frame, text="🗑 刪除", command=lambda: self.delete_selected_attachment(self.aps_attachment_listbox, self.aps_attachments), 
                  style='Warning.TButton').grid(row=0, column=1, padx=2, sticky="ew")
        ttk.Button(btn_frame, text="🗑 清空", command=lambda: self.clear_attachments(self.aps_attachment_listbox, self.aps_attachments), 
                  style='Warning.TButton').grid(row=0, column=2, padx=2, sticky="ew")
        ttk.Button(btn_frame, text="📤 發送", command=self.send_aps_onhand_mail, 
                  style='Success.TButton').grid(row=0, column=3, padx=2, sticky="ew")

        dem_frame = ttk.LabelFrame(right_scrollable, text="7. DEMAND SUMMARY", padding=(12, 8))
        dem_frame.pack(fill=tk.X, pady=(0, 4))
        
        ttk.Label(dem_frame, text="收件者 (To):", font=('Microsoft YaHei UI', 9)).pack(anchor="w", pady=(1, 1), padx=5)
        self.demand_to_entry = tk.Text(dem_frame, width=42, height=2, font=("Microsoft YaHei UI", 9), wrap="word",
                                       relief='solid', borderwidth=1, bg='white')
        self.demand_to_entry.pack(fill="x", padx=5, pady=(0, 3))
        self.demand_to_entry.insert("1.0", self.settings["aps_mail"]["demand_summary"]["to_emails"])
        self.demand_to_entry.config(state=self.get_entry_state(), bg=self.get_entry_bg())
        
        ttk.Label(dem_frame, text="副本 (Cc):", font=('Microsoft YaHei UI', 9)).pack(anchor="w", pady=(1, 1), padx=5)
        self.demand_cc_entry = tk.Text(dem_frame, width=42, height=1, font=("Microsoft YaHei UI", 9), wrap="word",
                                       relief='solid', borderwidth=1, bg='white')
        self.demand_cc_entry.pack(fill="x", padx=5, pady=(0, 3))
        self.demand_cc_entry.insert("1.0", self.settings["aps_mail"]["demand_summary"]["cc_emails"])
        self.demand_cc_entry.config(state=self.get_entry_state(), bg=self.get_entry_bg())
        
        # MDS Name 輸入
        mds_row = tk.Frame(dem_frame, bg=self.colors['bg_card'])
        mds_row.pack(fill="x", pady=(0, 5), padx=5)
        ttk.Label(mds_row, text="MDS Name (YYWW-版本):", font=('Microsoft YaHei UI', 9)).pack(side=tk.LEFT, padx=(0, 5))
        self.demand_mds_entry = ttk.Entry(mds_row, font=("Microsoft YaHei UI", 9), width=15)
        self.demand_mds_entry.pack(side=tk.LEFT)
        
        # 檢查間隔設定（參考 MDS 復工通知）
        interval_frame = tk.Frame(dem_frame, bg=self.colors['bg_card'])
        interval_frame.pack(fill="x", pady=(2, 5), padx=5)
        ttk.Label(interval_frame, text="檢查間隔:", font=("Microsoft YaHei UI", 8)).pack(side=tk.LEFT, padx=(0, 5))
        demand_interval_var = tk.StringVar(value="5")
        demand_interval_spin = ttk.Spinbox(interval_frame, from_=1, to=60, width=6, textvariable=demand_interval_var, 
                                          font=("Microsoft YaHei UI", 8))
        demand_interval_spin.pack(side=tk.LEFT)
        ttk.Label(interval_frame, text="分鐘", font=("Microsoft YaHei UI", 8), 
                 foreground=self.colors['text_secondary']).pack(side=tk.LEFT, padx=(4, 0))
        self.demand_check_interval_var = demand_interval_var
        
        # 狀態列（放在檢查間隔的下一行）
        status_row = tk.Frame(dem_frame, bg=self.colors['bg_card'])
        status_row.pack(fill="x", pady=(2, 5), padx=5)
        # 狀態指示器
        status_canvas = tk.Canvas(status_row, width=14, height=14, highlightthickness=0, bg=self.colors['bg_card'])
        status_canvas.pack(side=tk.LEFT, padx=(0, 5))
        self.demand_status_indicator = status_canvas.create_oval(3, 3, 11, 11, fill="#CCCCCC", outline="", width=0)
        self.demand_status_canvas = status_canvas
        
        # 狀態標籤
        self.demand_status_label = tk.Label(status_row, text="待執行", font=("Microsoft YaHei UI", 8), 
                                           fg=self.colors['text_secondary'], bg=self.colors['bg_card'])
        self.demand_status_label.pack(side=tk.LEFT)
        
        # 執行按鈕
        btn_frame2 = tk.Frame(dem_frame, bg=self.colors['bg_card'])
        btn_frame2.pack(fill="x", pady=5, padx=5)
        # 執行/停止按鈕（動態切換）
        self.demand_run_btn = ttk.Button(btn_frame2, text="▶ 執行自動化流程", 
                                         command=self.run_demand_summary_automation, 
                                         style='Success.TButton')
        self.demand_run_btn.pack(fill="x", pady=(0, 3))
        ttk.Button(btn_frame2, text="📧 手動發送郵件", command=self.manual_send_demand_summary_mail, 
                  style='Info.TButton').pack(fill="x")

    def setup_process_tab(self, parent):
        main_frame = tk.Frame(parent, bg="#f0f0f0")
        main_frame.pack(fill="both", expand=True, padx=20, pady=20)
        input_frame = ttk.LabelFrame(main_frame, text="GMH Excess As GMV Supply", padding=20)
        input_frame.pack(side="top", fill="x", pady=(0, 20))
        input_frame.grid_columnconfigure(1, weight=1)
        tk.Label(input_frame, text="1. 主檔 (GMINR030... .xls):", font=("Arial", 12)).grid(row=0, column=0, sticky="w", pady=10)
        self.path_main_entry = ttk.Entry(input_frame)
        self.path_main_entry.grid(row=0, column=1, sticky="ew", padx=10)
        ttk.Button(input_frame, text="瀏覽", command=lambda: self.browse_file(self.path_main_entry)).grid(row=0, column=2)
        tk.Label(input_frame, text="2. Excess Report (.xlsx):", font=("Arial", 12)).grid(row=1, column=0, sticky="w", pady=10)
        self.path_excess_entry = ttk.Entry(input_frame)
        self.path_excess_entry.grid(row=1, column=1, sticky="ew", padx=10)
        ttk.Button(input_frame, text="瀏覽", command=lambda: self.browse_file(self.path_excess_entry)).grid(row=1, column=2)
        tk.Label(input_frame, text="3. 庫存總表 (INV .xlsx):", font=("Arial", 12)).grid(row=2, column=0, sticky="w", pady=10)
        self.path_inv_entry = ttk.Entry(input_frame)
        self.path_inv_entry.grid(row=2, column=1, sticky="ew", padx=10)
        ttk.Button(input_frame, text="瀏覽", command=lambda: self.browse_file(self.path_inv_entry)).grid(row=2, column=2)
        tk.Label(input_frame, text="4. MDS Name (YYWW-版本):", font=("Arial", 12)).grid(row=3, column=0, sticky="w", pady=10)
        self.process_mds_entry = ttk.Entry(input_frame)
        self.process_mds_entry.grid(row=3, column=1, sticky="ew", padx=10)
        btn_area = tk.Frame(main_frame, bg="#f0f0f0")
        btn_area.pack(side="top", fill="x", pady=10)
        run_btn = tk.Button(btn_area, text="執行生成並另存新檔 (GMH Excess As GMV Supply)", command=self.process_report_final, bg="#28a745", fg="white", font=("Arial", 14, "bold"), height=2)
        run_btn.pack(fill="x", padx=50)
        log_frame = ttk.LabelFrame(main_frame, text="執行紀錄", padding=10)
        log_frame.pack(side="bottom", fill="both", expand=True)
        self.log_text = tk.Text(log_frame, height=10, bg="#f8f9fa")
        self.log_text.pack(fill="both", expand=True)

    # === Helper Methods ===
    def log(self, msg):
        self.log_text.insert(tk.END, msg + "\n")
        self.log_text.see(tk.END)
        self.root.update_idletasks()

    def browse_file(self, entry):
        f = filedialog.askopenfilename()
        if f:
            entry.delete(0, tk.END)
            entry.insert(0, f)

    # === Logic Implementation ===
    def start_mds_monitor(self):
        if self.monitoring: return
        self.monitoring = True
        self.status_bar.config(text="MDS 復工監控中... (每120秒檢查)", bg="#e6fffa")
        self.root.after(1000, self.check_mds_mail_periodic)

    def check_mds_mail_periodic(self):
        if not self.monitoring: return
        try:
            mail = imaplib.IMAP4_SSL(IMAP_SERVER, IMAP_PORT)
            mail.login(self.email_account, self.password)
            mail.select('inbox')
            date_str = datetime.date.today().strftime("%d-%b-%Y")
            typ, data = mail.search(None, f'(SINCE "{date_str}" SUBJECT "APS" UNSEEN)')
            for num in data[0].split():
                typ, msg_data = mail.fetch(num, '(RFC822)')
                msg = message_from_bytes(msg_data[0][1])
                subj = decode_header(msg["Subject"])[0][0]
                if isinstance(subj, bytes): subj = subj.decode()
                if "復工" in subj or "Resumption" in subj:
                    messagebox.showinfo("MDS 監控", f"偵測到復工通知！\n主旨: {subj}")
            mail.close()
            mail.logout()
        except: pass
        if self.monitoring: self.root.after(120000, self.check_mds_mail_periodic)

    def extract_table_from_email(self, msg_obj):
        """從郵件中提取完整內容（文字+表格），參考 v02 中 process_factory_emails 的實現方式"""
        try:
            # 參考 v02 中 process_factory_emails 的方式：直接獲取郵件正文內容
            # 優先獲取純文本內容（與 v02 一致）
            plain_body = msg_obj.get_body(preferencelist=('plain',))
            if plain_body:
                content = plain_body.get_content()
                return content.strip()
            
            # 如果沒有純文本，嘗試從 HTML 中提取文字
            html_body = msg_obj.get_body(preferencelist=('html',))
            if html_body:
                import re
                html_content = html_body.get_content()
                # 移除 HTML 標籤，保留文字
                text_content = re.sub(r'<[^>]+>', '', html_content)
                # 處理 HTML 實體
                text_content = text_content.replace('&nbsp;', ' ').replace('&amp;', '&').replace('&lt;', '<').replace('&gt;', '>').replace('&quot;', '"')
                # 清理多餘的空白，但保留換行結構
                text_content = re.sub(r'[ \t]+', ' ', text_content)  # 將多個空格/製表符合併為單個空格
                text_content = re.sub(r'\n\s*\n', '\n\n', text_content)  # 保留段落間的空行
                return text_content.strip()
        except Exception as e:
            pass
        return None

    def search_and_extract_mail_content(self, factory_code, mail_type="mo"):
        """根據日期搜索郵件，提取郵件內文（用於發送郵件），不更新文本框"""
        try:
            # 獲取選擇的日期
            if mail_type == "mo":
                selected_date = self.mo_date_entries[factory_code].get_date()
            else:  # iso
                selected_date = self.iso_date_entries[factory_code].get_date()
            
            date_str = selected_date.strftime("%d-%b-%Y")
            
            # 連接郵件服務器
            mail = imaplib.IMAP4_SSL(IMAP_SERVER, IMAP_PORT)
            mail.login(self.email_account, self.password)
            mail.select('inbox')
            
            # 搜索指定日期的郵件（包括已讀和未讀）
            # 使用更靈活的搜索條件，匹配包含工廠代碼和關鍵字的郵件
            factory_name = FACTORIES[factory_code]['name']
            
            # 先嘗試精確匹配（包含工廠名稱或工廠代碼）
            if mail_type == "mo":
                # 嘗試多種可能的格式：工廠名 MO Excess、工廠代碼 AUTO MO Excess 等
                # 優先匹配包含 "AUTO" 的格式，因為實際郵件主題是 "GMH AUTO MO Excess on 2025/12/11"
                search_patterns = [
                    f'(SINCE "{date_str}" SUBJECT "{factory_code} AUTO MO Excess")',  # GMH AUTO MO Excess, GMV AUTO MO Excess
                    f'(SINCE "{date_str}" SUBJECT "{factory_name} MO Excess")',  # 越南廠 MO Excess, 正文廠 MO Excess
                    f'(SINCE "{date_str}" SUBJECT "{factory_code} MO Excess")',  # GMH MO Excess, GMV MO Excess
                    f'(SINCE "{date_str}" SUBJECT "MO Excess")',  # 只搜索 MO Excess
                ]
            else:  # iso
                # 優先匹配包含 "AUTO" 的格式，因為實際郵件主題可能是 "GMH AUTO ISO Status on 2025/12/11"
                search_patterns = [
                    f'(SINCE "{date_str}" SUBJECT "{factory_code} AUTO ISO")',  # GMH AUTO ISO, GMV AUTO ISO
                    f'(SINCE "{date_str}" SUBJECT "{factory_name} ISO")',  # 越南廠 ISO, 正文廠 ISO
                    f'(SINCE "{date_str}" SUBJECT "{factory_code} ISO")',  # GMH ISO, GMV ISO
                    f'(SINCE "{date_str}" SUBJECT "ISO Status")',  # ISO Status
                    f'(SINCE "{date_str}" SUBJECT "ISO")',  # 只搜索 ISO
                ]
            
            # 依次嘗試每種搜索模式
            typ, data = mail.search(None, search_patterns[0])
            for pattern in search_patterns[1:]:
                if data[0] and data[0].strip():
                    break  # 如果找到郵件，停止搜索
                typ, data = mail.search(None, pattern)
            
            extracted_text = None
            if data[0]:
                # 找到郵件，讀取最新一封
                email_ids = data[0].split()
                latest_email_id = email_ids[-1]
                typ, msg_data = mail.fetch(latest_email_id, '(RFC822)')
                
                # 解析郵件內容
                from email.parser import BytesParser
                from email.policy import default
                msg_obj = BytesParser(policy=default).parsebytes(msg_data[0][1])
                
                # 提取完整郵件內容（文字+表格），參考 v02 的實現方式
                extracted_text = self.extract_table_from_email(msg_obj)
            
            mail.close()
            mail.logout()
            
            # 返回提取的郵件內容（用於發送郵件）
            return extracted_text.strip() if extracted_text else None
                
        except Exception as e:
            # 搜索失敗
            try:
                mail.close()
                mail.logout()
            except:
                pass
        return None

    def extract_body_content(self, html):
        """從 HTML 中提取 body 內容"""
        import re
        match = re.search(r'<body[^>]*>(.*?)</body>', html, re.DOTALL | re.IGNORECASE)
        if match:
            return match.group(1)
        return html

    def excel_to_html_mo(self, excel_text):
        """將 MO Excel 文本轉換為 HTML 表格，針對 Remark 欄位進行上色"""
        if not excel_text.strip():
            return ""
        lines = [ln for ln in excel_text.strip().split('\n') if ln.strip()]
        if not lines:
            return ""
        
        headers = lines[0].split('\t')
        remark_idx = None
        for idx, h in enumerate(headers):
            if "remark" in h.lower():
                remark_idx = idx
                break
        
        html_parts = []
        html_parts.append('<table border="1" cellpadding="5" cellspacing="0" style="border-collapse: collapse;">')
        
        # 標題列：黃底紅字粗體
        html_parts.append('<tr>')
        for h in headers:
            html_parts.append(f'<th style="background-color: #FFFF00; color: #FF0000; font-weight: bold;">{h.strip()}</th>')
        html_parts.append('</tr>')
        
        # 資料列
        for line in lines[1:]:
            cells = line.split('\t')
            html_parts.append('<tr>')
            for idx, cell in enumerate(cells):
                cell_val = cell.strip()
                style = ""
                if remark_idx is not None and idx == remark_idx:
                    lower_val = cell_val.lower()
                    if "cancelled" in lower_val:
                        style = ' style="color: #FF0000; font-weight: bold;"'
                    elif cell_val in ["已發料", "ASUS WO已發料", "ASUS WO保留"]:
                        style = ' style="color: #0000FF; font-weight: bold;"'
                html_parts.append(f'<td{style}>{cell_val}</td>')
            html_parts.append('</tr>')
        
        html_parts.append('</table>')
        return ''.join(html_parts)

    def excel_to_html_iso_with_remark(self, excel_text, remark_text="Cancelled"):
        """將 ISO Excel 文本轉換為 HTML 表格，確保 Remark 欄顯示 Cancelled（紅色）"""
        if not excel_text.strip():
            return ""
        lines = [ln for ln in excel_text.strip().split('\n') if ln.strip()]
        if not lines:
            return ""
        
        headers = [h.strip() for h in lines[0].split('\t') if h.strip()]
        
        # 檢查是否已經有 Remark 欄
        remark_col_idx = -1
        for idx, h in enumerate(headers):
            if "remark" in h.lower():
                remark_col_idx = idx
                break
        
        html_parts = []
        html_parts.append('<table border="1" cellpadding="5" cellspacing="0" style="border-collapse: collapse;">')
        
        # 標題列：如果沒有 Remark 欄，則在最右側添加
        html_parts.append('<tr>')
        for h in headers:
            html_parts.append(f'<th style="background-color: #FFFF00; color: #FF0000; font-weight: bold;">{h}</th>')
        if remark_col_idx == -1:
            # 如果沒有 Remark 欄，添加一個
            html_parts.append('<th style="background-color: #FFFF00; color: #FF0000; font-weight: bold;">Remark</th>')
        html_parts.append('</tr>')
        
        # 資料列
        for line in lines[1:]:
            cells = line.split('\t')
            # 確保 cells 數量與 headers 一致
            while len(cells) < len(headers):
                cells.append('')
            
            html_parts.append('<tr>')
            for idx, cell in enumerate(cells):
                cell_val = cell.strip()
                # 如果是 Remark 欄，統一顯示為 Cancelled（紅色粗體）
                if idx == remark_col_idx:
                    html_parts.append(f'<td style="color: #FF0000; font-weight: bold;">{remark_text}</td>')
                else:
                    html_parts.append(f'<td>{cell_val}</td>')
            
            # 如果沒有 Remark 欄，在最右側添加
            if remark_col_idx == -1:
                html_parts.append(f'<td style="color: #FF0000; font-weight: bold;">{remark_text}</td>')
            
            html_parts.append('</tr>')
        
        html_parts.append('</table>')
        return ''.join(html_parts)

    def search_mo_excess_email(self, factory, search_date):
        """使用 Gmail API 搜索 MO Excess 郵件（參考 r1 的實現）"""
        from googleapiclient.discovery import build
        import base64
        from email import message_from_bytes
        import datetime

        # 產生主旨關鍵字
        # 支援多種日期格式輸入：%Y-%m-%d, %Y/%m/%d, %Y%m%d
        date_str = search_date
        try:
            # 嘗試解析 %Y-%m-%d 格式
            date_obj = datetime.datetime.strptime(search_date, "%Y-%m-%d")
            date_str = date_obj.strftime("%Y/%m/%d")
        except:
            try:
                # 嘗試解析 %Y/%m/%d 格式
                date_obj = datetime.datetime.strptime(search_date, "%Y/%m/%d")
                date_str = date_obj.strftime("%Y/%m/%d")
            except:
                try:
                    # 嘗試解析 %Y%m%d 格式
                    date_obj = datetime.datetime.strptime(search_date, "%Y%m%d")
                    date_str = date_obj.strftime("%Y/%m/%d")
                except:
                    # 如果都無法解析，使用原始值
                    date_str = search_date
        subject_keyword = f"{factory} AUTO MO Excess on {date_str}"

        # 初始化 Gmail API
        creds = get_user_credentials()
        if not creds:
            return f"<i>無法取得 Gmail API 權限</i>"
        service = build('gmail', 'v1', credentials=creds)

        # 搜尋郵件：要求日期完全匹配，只接受 2026/01/15 或 2026-01-15 格式
        # 準備日期格式（兩種格式都要檢查）
        date_str_slash = date_str  # 2026/01/15
        date_str_dash = date_str.replace('/', '-')  # 2026-01-15
        
        # 準備正則表達式用於匹配主旨：必須包含 "{factory} AUTO MO Excess on {date}"
        # 允許空格差異（一個或多個空格），但格式必須正確
        pattern_slash = re.compile(
            re.escape(factory) + r'\s+AUTO\s+MO\s+Excess\s+on\s+' + re.escape(date_str_slash),
            re.IGNORECASE
        )
        pattern_dash = re.compile(
            re.escape(factory) + r'\s+AUTO\s+MO\s+Excess\s+on\s+' + re.escape(date_str_dash),
            re.IGNORECASE
        )
        
        # 也準備簡單的字串匹配（用於備用檢查）
        expected_subject_slash = f"{factory} AUTO MO Excess on {date_str_slash}"
        expected_subject_dash = f"{factory} AUTO MO Excess on {date_str_dash}"
        
        # 使用靈活的搜尋方式：關鍵字搜尋，不要求完全匹配
        # 這樣可以處理空格差異，確保 GMH 和 GMV 都能找到
        simple_queries = [
            f'subject:{factory} AUTO MO Excess on {date_str_slash}',  # 關鍵字搜尋（不含引號）
            f'subject:{factory} AUTO MO Excess on {date_str_dash}',  # 關鍵字搜尋（不含引號）
            f'subject:{factory} AUTO MO Excess {date_str_slash}',  # 不含 "on"
            f'subject:{factory} AUTO MO Excess {date_str_dash}',  # 不含 "on"
            f'{factory} AUTO MO Excess',  # 最簡單的搜尋
            f'subject:{factory} AUTO MO Excess',  # 使用 subject: 前綴
        ]
        
        all_candidates = []
        for query in simple_queries:
            try:
                results = service.users().messages().list(userId='me', q=query, maxResults=50).execute()
                found = results.get('messages', [])
                if found:
                    all_candidates.extend(found)
            except:
                continue
        
        # 如果沒有找到候選郵件，嘗試更寬鬆的搜尋
        if not all_candidates:
            try:
                results = service.users().messages().list(userId='me', q=f'subject:{factory}', maxResults=100).execute()
                all_candidates = results.get('messages', [])
            except:
                pass
        
        # 過濾出符合條件的郵件（日期必須完全匹配）
        messages = []
        debug_subjects = []  # 用於調試：記錄找到的候選郵件主旨
        
        for msg_info in all_candidates:
            try:
                msg = service.users().messages().get(userId='me', id=msg_info['id'], format='metadata', metadataHeaders=['Subject']).execute()
                headers = msg.get('payload', {}).get('headers', [])
                subject = next((h['value'] for h in headers if h['name'].lower() == 'subject'), '')
                
                if not subject:
                    continue
                
                subject_upper = subject.upper()
                
                # 必須包含工廠代碼
                if factory.upper() not in subject_upper:
                    continue
                
                # 必須包含關鍵字：AUTO、MO、Excess
                has_auto = 'AUTO' in subject_upper
                has_mo = 'MO' in subject_upper
                has_excess = 'EXCESS' in subject_upper
                
                if not (has_auto and has_mo and has_excess):
                    continue
                
                # 記錄符合關鍵字的郵件主旨（用於調試）
                debug_subjects.append(subject)
                
                # 檢查日期：必須完全匹配（只接受 2026/01/15 或 2026-01-15）
                # 簡化邏輯：直接檢查日期字串是否存在
                date_match = (
                    date_str_slash in subject or 
                    date_str_dash in subject
                )
                
                # 如果日期匹配，加入結果
                if date_match:
                    messages.append(msg_info)
            except Exception as e:
                # 如果出錯，繼續處理下一封郵件
                continue
        
        # 如果沒有找到匹配的郵件，返回調試信息
        if not messages:
            debug_info = f"搜尋條件：{factory} AUTO MO Excess，日期：{date_str_slash} 或 {date_str_dash}\n"
            debug_info += f"Gmail API 搜尋找到 {len(all_candidates)} 封候選郵件\n"
            
            if debug_subjects:
                debug_info += f"其中 {len(debug_subjects)} 封符合關鍵字（AUTO、MO、Excess），但日期不匹配。\n"
                debug_info += f"找到的郵件主旨範例：\n"
                for i, subj in enumerate(debug_subjects[:10], 1):  # 顯示前10個
                    debug_info += f"  {i}. {subj}\n"
            else:
                debug_info += f"但沒有郵件符合關鍵字（AUTO、MO、Excess）\n"
                # 顯示所有候選郵件的主旨（用於調試）
                if all_candidates:
                    debug_info += f"所有候選郵件主旨：\n"
                    for i, msg_info in enumerate(all_candidates[:10], 1):
                        try:
                            msg = service.users().messages().get(userId='me', id=msg_info['id'], format='metadata', metadataHeaders=['Subject']).execute()
                            headers = msg.get('payload', {}).get('headers', [])
                            subj = next((h['value'] for h in headers if h['name'].lower() == 'subject'), '無主旨')
                            debug_info += f"  {i}. {subj}\n"
                        except:
                            debug_info += f"  {i}. (無法讀取主旨)\n"
            
            return f"<i>未找到主旨包含 '{subject_keyword}' 的郵件\n\n{debug_info}</i>"
        
        try:
            # 取最新一封，但先驗證主旨是否完全匹配
            latest_msg_id = messages[0]['id']
            # 先獲取郵件主旨進行驗證
            msg_meta = service.users().messages().get(userId='me', id=latest_msg_id, format='metadata', metadataHeaders=['Subject']).execute()
            headers = msg_meta.get('payload', {}).get('headers', [])
            subject = next((h['value'] for h in headers if h['name'].lower() == 'subject'), '')
            
            # 驗證主旨是否完全匹配（必須包含工廠、關鍵字和正確的日期）
            subject_upper = subject.upper()
            has_factory = factory.upper() in subject_upper
            has_auto = 'AUTO' in subject_upper
            has_mo = 'MO' in subject_upper
            has_excess = 'EXCESS' in subject_upper
            has_correct_date = (date_str_slash in subject or date_str_dash in subject)
            
            # 如果主旨不完全匹配，返回錯誤信息
            if not (has_factory and has_auto and has_mo and has_excess and has_correct_date):
                debug_info = f"找到郵件但主旨不匹配\n"
                debug_info += f"搜尋條件：{factory} AUTO MO Excess，日期：{date_str_slash} 或 {date_str_dash}\n"
                debug_info += f"實際主旨：{subject}\n"
                return f"<i>未找到主旨包含 '{subject_keyword}' 的郵件\n\n{debug_info}</i>"
            
            # 主旨匹配，獲取郵件內容
            msg = service.users().messages().get(userId='me', id=latest_msg_id, format='raw').execute()
            msg_bytes = base64.urlsafe_b64decode(msg['raw'].encode('ASCII'))
            email_msg = message_from_bytes(msg_bytes)
            # 取 HTML 或純文字內容
            body = ""
            if email_msg.is_multipart():
                for part in email_msg.walk():
                    ctype = part.get_content_type()
                    if ctype == "text/html":
                        body = part.get_payload(decode=True).decode(errors='replace')
                        break
                    elif ctype == "text/plain" and not body:
                        body = part.get_payload(decode=True).decode(errors='replace')
            else:
                body = email_msg.get_payload(decode=True).decode(errors='replace')
            return body
        except Exception as e:
            return f"<i>搜尋郵件時發生錯誤：{str(e)}</i>"

    def search_iso_status_email(self, factory, search_date):
        """使用 Gmail API 搜索 ISO Status 郵件（參考 r1 的實現）"""
        from googleapiclient.discovery import build
        import base64
        from email import message_from_bytes
        import datetime

        # 產生主旨關鍵字
        # 支援多種日期格式輸入：%Y-%m-%d, %Y/%m/%d, %Y%m%d
        date_str = search_date
        try:
            # 嘗試解析 %Y-%m-%d 格式
            date_obj = datetime.datetime.strptime(search_date, "%Y-%m-%d")
            date_str = date_obj.strftime("%Y/%m/%d")
        except:
            try:
                # 嘗試解析 %Y/%m/%d 格式
                date_obj = datetime.datetime.strptime(search_date, "%Y/%m/%d")
                date_str = date_obj.strftime("%Y/%m/%d")
            except:
                try:
                    # 嘗試解析 %Y%m%d 格式
                    date_obj = datetime.datetime.strptime(search_date, "%Y%m%d")
                    date_str = date_obj.strftime("%Y/%m/%d")
                except:
                    # 如果都無法解析，使用原始值
                    date_str = search_date
        subject_keyword = f"{factory} ISO Status on {date_str}"

        # 初始化 Gmail API
        creds = get_user_credentials()
        if not creds:
            return f"<i>無法取得 Gmail API 權限</i>"
        service = build('gmail', 'v1', credentials=creds)

        # 搜尋郵件：要求日期完全匹配，只接受 2026/01/15 或 2026-01-15 格式
        # 準備日期格式（兩種格式都要檢查）
        date_str_slash = date_str  # 2026/01/15
        date_str_dash = date_str.replace('/', '-')  # 2026-01-15
        
        # 準備正則表達式用於匹配主旨：必須包含 "{factory} ISO Status on {date}"
        # 允許空格差異（一個或多個空格），但格式必須正確
        pattern_slash = re.compile(
            re.escape(factory) + r'\s+ISO\s+Status\s+on\s+' + re.escape(date_str_slash),
            re.IGNORECASE
        )
        pattern_dash = re.compile(
            re.escape(factory) + r'\s+ISO\s+Status\s+on\s+' + re.escape(date_str_dash),
            re.IGNORECASE
        )
        
        # 也準備簡單的字串匹配（用於備用檢查）
        expected_subject_slash = f"{factory} ISO Status on {date_str_slash}"
        expected_subject_dash = f"{factory} ISO Status on {date_str_dash}"
        
        # 使用靈活的搜尋方式：關鍵字搜尋，不要求完全匹配
        # 這樣可以處理空格差異，確保 GMH 和 GMV 都能找到
        simple_queries = [
            f'subject:{factory} ISO Status on {date_str_slash}',  # 關鍵字搜尋（不含引號）
            f'subject:{factory} ISO Status on {date_str_dash}',  # 關鍵字搜尋（不含引號）
            f'subject:{factory} ISO Status {date_str_slash}',  # 不含 "on"
            f'subject:{factory} ISO Status {date_str_dash}',  # 不含 "on"
            f'{factory} ISO Status',  # 最簡單的搜尋
            f'subject:{factory} ISO Status',  # 使用 subject: 前綴
        ]
        
        all_candidates = []
        for query in simple_queries:
            try:
                results = service.users().messages().list(userId='me', q=query, maxResults=50).execute()
                found = results.get('messages', [])
                if found:
                    all_candidates.extend(found)
            except:
                continue
        
        # 如果沒有找到候選郵件，嘗試更寬鬆的搜尋
        if not all_candidates:
            try:
                results = service.users().messages().list(userId='me', q=f'subject:{factory}', maxResults=100).execute()
                all_candidates = results.get('messages', [])
            except:
                pass
        
        # 過濾出符合條件的郵件（日期必須完全匹配）
        messages = []
        debug_subjects = []  # 用於調試：記錄找到的候選郵件主旨
        
        for msg_info in all_candidates:
            try:
                msg = service.users().messages().get(userId='me', id=msg_info['id'], format='metadata', metadataHeaders=['Subject']).execute()
                headers = msg.get('payload', {}).get('headers', [])
                subject = next((h['value'] for h in headers if h['name'].lower() == 'subject'), '')
                
                if not subject:
                    continue
                
                subject_upper = subject.upper()
                
                # 必須包含工廠代碼
                if factory.upper() not in subject_upper:
                    continue
                
                # 必須包含關鍵字：ISO、Status
                has_iso = 'ISO' in subject_upper
                has_status = 'STATUS' in subject_upper
                
                if not (has_iso and has_status):
                    continue
                
                # 記錄符合關鍵字的郵件主旨（用於調試）
                debug_subjects.append(subject)
                
                # 檢查日期：必須完全匹配（只接受 2026/01/15 或 2026-01-15）
                # 簡化邏輯：直接檢查日期字串是否存在
                date_match = (
                    date_str_slash in subject or 
                    date_str_dash in subject
                )
                
                # 如果日期匹配，加入結果
                if date_match:
                    messages.append(msg_info)
            except Exception as e:
                # 如果出錯，繼續處理下一封郵件
                continue
        
        # 如果沒有找到匹配的郵件，返回調試信息
        if not messages:
            debug_info = f"搜尋條件：{factory} ISO Status，日期：{date_str_slash} 或 {date_str_dash}\n"
            debug_info += f"Gmail API 搜尋找到 {len(all_candidates)} 封候選郵件\n"
            
            if debug_subjects:
                debug_info += f"其中 {len(debug_subjects)} 封符合關鍵字（ISO、Status），但日期不匹配。\n"
                debug_info += f"找到的郵件主旨範例：\n"
                for i, subj in enumerate(debug_subjects[:10], 1):  # 顯示前10個
                    debug_info += f"  {i}. {subj}\n"
            else:
                debug_info += f"但沒有郵件符合關鍵字（ISO、Status）\n"
                # 顯示所有候選郵件的主旨（用於調試）
                if all_candidates:
                    debug_info += f"所有候選郵件主旨：\n"
                    for i, msg_info in enumerate(all_candidates[:10], 1):
                        try:
                            msg = service.users().messages().get(userId='me', id=msg_info['id'], format='metadata', metadataHeaders=['Subject']).execute()
                            headers = msg.get('payload', {}).get('headers', [])
                            subj = next((h['value'] for h in headers if h['name'].lower() == 'subject'), '無主旨')
                            debug_info += f"  {i}. {subj}\n"
                        except:
                            debug_info += f"  {i}. (無法讀取主旨)\n"
            
            return f"<i>未找到主旨包含 '{subject_keyword}' 的郵件\n\n{debug_info}</i>"
        
        try:
            # 取最新一封，但先驗證主旨是否完全匹配
            latest_msg_id = messages[0]['id']
            # 先獲取郵件主旨進行驗證
            msg_meta = service.users().messages().get(userId='me', id=latest_msg_id, format='metadata', metadataHeaders=['Subject']).execute()
            headers = msg_meta.get('payload', {}).get('headers', [])
            subject = next((h['value'] for h in headers if h['name'].lower() == 'subject'), '')
            
            # 驗證主旨是否完全匹配（必須包含工廠、關鍵字和正確的日期）
            subject_upper = subject.upper()
            has_factory = factory.upper() in subject_upper
            has_iso = 'ISO' in subject_upper
            has_status = 'STATUS' in subject_upper
            has_correct_date = (date_str_slash in subject or date_str_dash in subject)
            
            # 如果主旨不完全匹配，返回錯誤信息
            if not (has_factory and has_iso and has_status and has_correct_date):
                debug_info = f"找到郵件但主旨不匹配\n"
                debug_info += f"搜尋條件：{factory} ISO Status，日期：{date_str_slash} 或 {date_str_dash}\n"
                debug_info += f"實際主旨：{subject}\n"
                return f"<i>未找到主旨包含 '{subject_keyword}' 的郵件\n\n{debug_info}</i>"
            
            # 主旨匹配，獲取郵件內容
            msg = service.users().messages().get(userId='me', id=latest_msg_id, format='raw').execute()
            msg_bytes = base64.urlsafe_b64decode(msg['raw'].encode('ASCII'))
            email_msg = message_from_bytes(msg_bytes)
            # 取 HTML 或純文字內容
            body = ""
            if email_msg.is_multipart():
                for part in email_msg.walk():
                    ctype = part.get_content_type()
                    if ctype == "text/html":
                        body = part.get_payload(decode=True).decode(errors='replace')
                        break
                    elif ctype == "text/plain" and not body:
                        body = part.get_payload(decode=True).decode(errors='replace')
            else:
                body = email_msg.get_payload(decode=True).decode(errors='replace')
            return body
        except Exception as e:
            return f"<i>搜尋郵件時發生錯誤：{str(e)}</i>"

    def generate_styled_html(self, text, mode="normal"):
        if not text: return ""
        lines = text.strip().split('\n')
        if not lines: return ""
        
        # 找到第一個包含表格標題的行
        header_line_idx = -1
        mo_table_keywords = ['Orders', 'Item', 'Description', 'Qty', 'Pegged Qty', 'Excess Qty', 'Class Code', 'Status']
        iso_table_keywords = ['Orders', 'Item', 'Description', 'Qty', 'Pegged Qty', 'Excess Qty', 'Class Code', 'Status', 'Demand']
        
        for i, line in enumerate(lines):
            if not line.strip():
                continue
            line_upper = line.upper()
            has_mo_keywords = any(keyword.upper() in line_upper for keyword in mo_table_keywords)
            has_iso_keywords = any(keyword.upper() in line_upper for keyword in iso_table_keywords)
            if has_mo_keywords or has_iso_keywords:
                header_line_idx = i
                break
        
        html_parts = []
        
        # 處理表格之前的文字內容
        if header_line_idx > 0:
            text_before_table = []
            for i in range(header_line_idx):
                line = lines[i].strip()
                if line:  # 保留非空行
                    # 轉義 HTML 特殊字符
                    line = line.replace('&', '&amp;').replace('<', '&lt;').replace('>', '&gt;')
                    text_before_table.append(line)
            if text_before_table:
                # 將文字內容轉換為 HTML，保留換行
                html_parts.append('<div style="font-family: Arial, sans-serif; font-size: 10pt; white-space: pre-line; margin-bottom: 10px;">')
                html_parts.append('<br>'.join(text_before_table))
                html_parts.append('</div>')
        
        if header_line_idx == -1:
            # 如果找不到標題行，將所有內容作為文字處理
            text_content = []
            for line in lines:
                line = line.strip()
                if line:
                    line = line.replace('&', '&amp;').replace('<', '&lt;').replace('>', '&gt;')
                    text_content.append(line)
            if text_content:
                html_parts.append('<div style="font-family: Arial, sans-serif; font-size: 10pt; white-space: pre-line;">')
                html_parts.append('<br>'.join(text_content))
                html_parts.append('</div>')
            return ''.join(html_parts) if html_parts else ""
        
        # 處理表格部分
        headers = lines[header_line_idx].split('\t')
        # 清理標題中的空白
        headers = [h.strip() for h in headers if h.strip()]
        
        if not headers:
            return ''.join(html_parts) if html_parts else ""
        
        if mode == "iso": headers.append("Remark")
        html_parts.append('<table border="1" style="border-collapse: collapse; font-family: Arial, sans-serif; font-size: 10pt;">')
        html_parts.append('<tr style="background-color: #FFFF00;">')
        for h in headers:
            html_parts.append(f'<th style="padding: 5px; border: 1px solid #000; color: #FF0000; font-weight: bold;">{h}</th>')
        html_parts.append('</tr>')
        remark_idx = -1
        if mode == "mo":
            for i, h in enumerate(headers):
                if "Remark" in h:
                    remark_idx = i
                    break
        
        # 只處理標題行之後的有效數據行
        for line in lines[header_line_idx + 1:]:
            if not line.strip():
                continue  # 跳過空行
            cells = line.split('\t')
            # 清理單元格中的空白
            cells = [c.strip() for c in cells]
            # 確保第一列不為空，且至少有3列數據
            if not cells or not cells[0] or len(cells) < 3:
                continue  # 跳過無效行
            
            # 確保單元格數量與標題列數匹配（允許最後幾列為空）
            while len(cells) < len(headers) - (1 if mode == "iso" else 0):
                cells.append('')
            
            if mode == "iso": cells.append('<b style="color: red;">Cancelled</b>')
            if mode == "mo" and remark_idx != -1 and remark_idx < len(cells):
                val = cells[remark_idx].strip()
                if "Cancelled" in val: cells[remark_idx] = f'<b style="color: red;">{val}</b>'
            html_parts.append('<tr>')
            for c in cells[:len(headers)]:  # 只處理與標題列數相同的單元格
                # 轉義 HTML 特殊字符（但保留已有的 HTML 標籤）
                if not (c.startswith('<') and c.endswith('>')):
                    c = c.replace('&', '&amp;').replace('<', '&lt;').replace('>', '&gt;')
                html_parts.append(f'<td style="padding: 5px; border: 1px solid #ddd;">{c}</td>')
            html_parts.append('</tr>')
        html_parts.append('</table>')
        return ''.join(html_parts)

    def send_mo_excess_mail(self, factory_code, validate):
        """發送 MO Excess 郵件（參考 r1 的實現，但保持檢查第一個欄位的驗證邏輯）"""
        to_email = self.mo_factory_entries[factory_code]['to'].get("1.0", "end-1c").strip()
        cc_email = self.mo_factory_entries[factory_code]['cc'].get("1.0", "end-1c").strip()
        search_date = self.mo_date_entries[factory_code].get().strip() if self.mo_date_entries[factory_code].get() else ""
        try:
            date_obj = datetime.datetime.strptime(search_date, "%Y-%m-%d")
            date_str = date_obj.strftime("%Y/%m/%d")
        except Exception:
            date_str = search_date
        excel_text = self.mo_excel_texts[factory_code].get("1.0", "end-1c")
        excel_text = excel_text if excel_text else ""
        if not to_email and not cc_email:
            messagebox.showerror("錯誤", "請至少填寫一個寄件人或副本")
            return
        if validate and not excel_text.strip():
            messagebox.showwarning("資料缺失", "請先貼上 Excel 表格內容後再發送！")
            return
        
        # 驗證邏輯（檢查 Excel 貼上的第一個欄位，維持原有的驗證邏輯）
        if validate and excel_text:
            lines = excel_text.split('\n')
            start_idx = 1 if "Orders" in lines[0] or "Item" in lines[0] else 0
            for i, line in enumerate(lines[start_idx:], start=start_idx+1):
                cols = line.split('\t')
                if not cols or not cols[0].strip(): 
                    continue
                # 檢查第一個欄位（維持原有的驗證邏輯）
                order_id = cols[0].strip().upper()
                if factory_code == 'GMH' and not (order_id.startswith('O') or order_id.startswith('T') or order_id.startswith('Z')):
                    messagebox.showerror("驗證失敗", f"行 {i} 單號錯誤: {order_id}\nGMH 需 O/T/Z 開頭")
                    return
                if factory_code == 'GMV' and not (order_id.startswith('V') or order_id.startswith('O')):
                    messagebox.showerror("驗證失敗", f"行 {i} 單號錯誤: {order_id}\nGMV 需 V/O 開頭")
                    return
        
        # 使用 Gmail API 搜索郵件（參考 r1 的實現）
        original_content = self.search_mo_excess_email(factory_code, search_date)
        # 檢查是否為錯誤信息（以 <i> 開頭或包含 "未找到"）
        if original_content and (original_content.strip().startswith("<i>") or "未找到" in original_content or "搜尋郵件時發生錯誤" in original_content):
            # 移除 HTML 標籤，保留純文本內容
            error_msg = original_content.replace("<i>", "").replace("</i>", "").strip()
            # 使用 showinfo 並顯示完整錯誤信息（包括調試信息）
            messagebox.showinfo("搜尋郵件失敗", error_msg)
            return
        # 只取 body 內容
        original_content = self.extract_body_content(original_content)
        today_str = datetime.datetime.now().strftime("%Y/%m/%d")
        subject = f"{factory_code} AUTO MO Excess on {today_str}"
        if factory_code == "GMV":
            head = "Hi  All:<br><br>此版Cancelled 工單如下(Z工單保留):<br>"
        else:
            head = "Hi  All:<br><br>此版Cancelled/保留 工單如下:<br>"
        html_table = self.excel_to_html_mo(excel_text) if excel_text.strip() else ""
        # 產生簽名檔
        account_prefix = self.email_account.split('@')[0]
        if '_' in account_prefix:
            signature_name = '_'.join([part.capitalize() for part in account_prefix.split('_')])
        else:
            signature_name = account_prefix.capitalize()
        signature = f"<br><br>Best Regards<br>{signature_name}"
        # 簽名檔加在 Excel 內容下方
        body = f"{head}{html_table}{signature}<hr>{original_content}"
        result = self.send_email(to_email, subject, body, cc_email, is_html=True)
        if result:
            messagebox.showinfo("成功", "MO Excess 郵件發送成功！")

    def send_iso_status_mail(self, factory_code, validate):
        """發送 ISO Status 郵件（參考 r1 的實現，但保持檢查第一個欄位的驗證邏輯）"""
        self.start_mds_monitor()
        
        to_email = self.iso_factory_entries[factory_code]['to'].get("1.0", "end-1c").strip()
        cc_email = self.iso_factory_entries[factory_code]['cc'].get("1.0", "end-1c").strip()
        search_date = self.iso_date_entries[factory_code].get().strip() if self.iso_date_entries[factory_code].get() else ""
        try:
            date_obj = datetime.datetime.strptime(search_date, "%Y-%m-%d")
            date_str = date_obj.strftime("%Y/%m/%d")
        except Exception:
            date_str = search_date
        excel_text = self.iso_excel_texts[factory_code].get("1.0", "end-1c")
        excel_text = excel_text if excel_text else ""
        if not to_email:
            messagebox.showerror("錯誤", "請填寫寄件人")
            return
        if validate and not excel_text.strip():
            messagebox.showwarning("資料缺失", "請先貼上 Excel 表格內容後再發送！")
            return
        
        # 驗證邏輯（檢查 Excel 貼上的第一個欄位，維持原有的驗證邏輯）
        if validate and excel_text:
            lines = excel_text.split('\n')
            demand_col_idx = 0
            start_idx = 0
            for i, line in enumerate(lines[:5]):
                if "Demand" in line:
                    headers = line.split('\t')
                    for ci, h in enumerate(headers):
                        if "Demand" in h: 
                            demand_col_idx = ci
                            break
                    start_idx = i + 1
                    break
            for i, line in enumerate(lines[start_idx:], start=start_idx+1):
                cols = line.split('\t')
                if len(cols) <= demand_col_idx: 
                    continue
                # 檢查第一個欄位（維持原有的驗證邏輯）
                did = cols[demand_col_idx].strip()
                if not did: 
                    continue
                if factory_code == 'GMH' and not did.startswith('22'):
                    messagebox.showerror("驗證失敗", f"行 {i} Demand Order 錯誤: {did}\nGMH 需 22 開頭")
                    return
                if factory_code == 'GMV' and not did.startswith('92'):
                    messagebox.showerror("驗證失敗", f"行 {i} Demand Order 錯誤: {did}\nGMV 需 92 開頭")
                    return
        
        # 使用 Gmail API 搜索郵件（參考 r1 的實現）
        original_content = self.search_iso_status_email(factory_code, search_date)
        # 檢查是否為錯誤信息（以 <i> 開頭或包含 "未找到"）
        if original_content and (original_content.strip().startswith("<i>") or "未找到" in original_content or "搜尋郵件時發生錯誤" in original_content):
            # 移除 HTML 標籤，保留純文本內容
            error_msg = original_content.replace("<i>", "").replace("</i>", "").strip()
            # 使用 showinfo 並顯示完整錯誤信息（包括調試信息）
            messagebox.showinfo("搜尋郵件失敗", error_msg)
            return
        # 只取 body 內容
        original_content = self.extract_body_content(original_content)
        today_str = datetime.datetime.now().strftime("%Y/%m/%d")
        subject = f"{factory_code} ISO Status on {today_str}"
        # 產生簽名檔
        account_prefix = self.email_account.split('@')[0]
        if '_' in account_prefix:
            signature_name = '_'.join([part.capitalize() for part in account_prefix.split('_')])
        else:
            signature_name = account_prefix.capitalize()
        signature = f"<br><br>Best Regards<br>{signature_name}"
        # 內文 head 依廠別
        if factory_code == "GMV":
            head = "Dear All:<br><br>此次Cancel ISO如下:<br>ISO bị hủy trong lần này như sau :<br>"
        else:
            head = "Dear All:<br><br>此次Cancel ISO如下:<br>"
        html_table = self.excel_to_html_iso_with_remark(excel_text, remark_text="Cancelled") if excel_text.strip() else ""
        body = f"{head}{html_table}{signature}<hr>{original_content}"
        result = self.send_email(to_email, subject, body, cc_email, is_html=True)
        if result:
            messagebox.showinfo("成功", "ISO Status 郵件發送成功！")

    def get_email_signature(self, is_html=False):
        """生成郵件簽名"""
        if is_html:
            return f"<br><br>Best Regards<br>{self.user_name}"
        else:
            return f"\n\nBest Regards\n{self.user_name}"
    
    def send_email(self, to, subj, body, cc=None, is_html=False):
        if not to: return False
        msg = MIMEMultipart()
        msg['From'] = self.email_account
        msg['To'] = to
        if cc:
            if isinstance(cc, list):
                msg['Cc'] = ", ".join(cc)
            else:
                msg['Cc'] = cc
        msg['Subject'] = subj
        msg.attach(MIMEText(body, 'html' if is_html else 'plain', 'utf-8'))
        try:
            context = ssl.create_default_context()
            with smtplib.SMTP_SSL(SMTP_SERVER, SMTP_PORT, context=context) as server:
                server.login(self.email_account, self.password)
                server.send_message(msg)
            return True
        except Exception as e:
            messagebox.showerror("發送失敗", f"{e}")
            return False

    def get_table_html(self, rows_data, factory_name):
        """生成 PR 表格的 HTML"""
        html = f"""
        <h3>{factory_name}流程中未納入APS之PR</h3>
        <table border='1' style='border-collapse: collapse;'>
            <tr style='background-color: #f2f2f2;'>
                <th></th><th>ORG</th><th>請購單號</th><th>申請日</th><th>申請者</th><th>流程狀態</th><th>目前簽核人員</th>
            </tr>"""
        for i, row_data in enumerate(rows_data, 1):
            html += "<tr>"
            html += f"<td>{i}</td>"
            for j in range(7):
                html += f"<td>{row_data[j] if j < len(row_data) else ''}</td>"
            html += "</tr>"
        html += "</table>"
        return html

    def search_factory_pr(self, driver, factory_code, start_date):
        """查詢指定工廠的PR資料"""
        factory_name = PR_FACTORIES[factory_code]['name']
        try:
            # 切換到 Main 框架
            driver.switch_to.default_content()
            WebDriverWait(driver, 30).until(EC.frame_to_be_available_and_switch_to_it("Main"))
            WebDriverWait(driver, 30).until(EC.presence_of_element_located((By.ID, "txtApplyName")))

            # 選擇工廠
            selector = PR_FACTORIES[factory_code]["selector"]
            selector_type = PR_FACTORIES[factory_code]["selector_type"]
            if selector_type == "id":
                factory_radio = WebDriverWait(driver, 30).until(
                    EC.element_to_be_clickable((By.ID, selector))
                )
            else:
                factory_radio = WebDriverWait(driver, 30).until(
                    EC.element_to_be_clickable((By.XPATH, selector))
                )
            driver.execute_script("arguments[0].click();", factory_radio)

            # 清空申請人欄位
            apply_name_field = WebDriverWait(driver, 30).until(
                EC.presence_of_element_located((By.ID, "txtApplyName"))
            )
            driver.execute_script("arguments[0].value = '';", apply_name_field)

            # 設置查詢開始日期
            date_field = WebDriverWait(driver, 30).until(
                EC.presence_of_element_located((By.ID, "bsdBdate_TextBox"))
            )
            date_str = start_date.strftime('%Y/%m/%d')
            driver.execute_script(f"arguments[0].value = '{date_str}';", date_field)

            # 點擊搜尋按鈕
            search_button = WebDriverWait(driver, 30).until(
                EC.element_to_be_clickable((By.ID, "btnSearch"))
            )
            driver.execute_script("arguments[0].click();", search_button)

            # 等待表格數據
            max_wait = 10
            rows_data = []
            try:
                table = WebDriverWait(driver, max_wait).until(
                    EC.presence_of_element_located((By.ID, "gvGMFORM"))
                )
                
                # 嘗試多次獲取數據，以處理 StaleElementReferenceException
                for attempt in range(3):
                    try:
                        rows = table.find_elements(By.TAG_NAME, "tr")
                        if rows:
                            current_rows_data = []
                            for row in rows[1:]:  # 跳過標題行
                                cols = row.find_elements(By.TAG_NAME, "td")
                                if len(cols) >= 7 and any(col.text.strip() for col in cols[:7]):
                                    row_data = [col.text.strip() for col in cols[:7]]
                                    current_rows_data.append(row_data)
                            
                            if current_rows_data:
                                return current_rows_data
                            else:
                                return []
                        else:
                            return []
                    except StaleElementReferenceException:
                        table = WebDriverWait(driver, max_wait).until(
                            EC.presence_of_element_located((By.ID, "gvGMFORM"))
                        )
                        time.sleep(1)
                        continue
                    except Exception as e:
                        return []
                
                return []
            except TimeoutException:
                return []
            except Exception as e:
                return []
        except (StaleElementReferenceException, TimeoutException, NoSuchFrameException, NoSuchElementException) as e:
            return []
        except Exception as e:
            return []

    def check_pr(self, fc, retry_count=0):
        """檢查指定工廠的PR並發送報告"""
        if not SELENIUM_AVAILABLE:
            messagebox.showerror("錯誤", "未安裝 Selenium")
            return
        
        factory_name = PR_FACTORIES.get(fc, {}).get('name', fc)
        driver = None
        try:
            # 使用硬編碼的帳號密碼
            username = ARES_USERNAME
            password = ARES_PASSWORD

            # 初始化 Chrome 瀏覽器（優先使用 undetected-chromedriver，更可靠）
            driver = None
            
            # 使用標準方法初始化 Chrome 瀏覽器（避免 undetected-chromedriver 的清理問題）
            import shutil
            import subprocess
            import urllib.request
            import json
            import zipfile
            import tempfile
            
            temp_driver = None
            
            # 顯示進度提示
            progress_window = None
            progress_label = None
            if retry_count == 0:
                progress_window = tk.Toplevel(self.root)
                progress_window.title("初始化中...")
                # 自适应弹窗大小
                screen_width = self.root.winfo_screenwidth()
                screen_height = self.root.winfo_screenheight()
                popup_width = min(400, int(screen_width * 0.3))
                popup_height = min(150, int(screen_height * 0.2))
                popup_x = (screen_width - popup_width) // 2
                popup_y = (screen_height - popup_height) // 2
                progress_window.geometry(f"{popup_width}x{popup_height}+{popup_x}+{popup_y}")
                progress_window.transient(self.root)
                progress_window.grab_set()
                progress_label = tk.Label(progress_window, text="正在初始化 ChromeDriver...", font=("Arial", 12))
                progress_label.pack(pady=20)
                self.root.update_idletasks()
            
            def get_chrome_version():
                """獲取當前 Chrome 瀏覽器完整版本號"""
                # 優先從註冊表直接讀取版本（不啟動任何視窗）
                try:
                    import winreg
                    reg_paths = [
                        r"SOFTWARE\Google\Chrome\BLBeacon",
                        r"SOFTWARE\WOW6432Node\Google\Chrome\BLBeacon",
                    ]
                    for hive in (winreg.HKEY_CURRENT_USER, winreg.HKEY_LOCAL_MACHINE):
                        for reg_path in reg_paths:
                            try:
                                key = winreg.OpenKey(hive, reg_path)
                                version, _ = winreg.QueryValueEx(key, "version")
                                winreg.CloseKey(key)
                                if version:
                                    version_match = re.search(r'(\d+)\.', str(version))
                                    if version_match:
                                        return version_match.group(1)
                            except:
                                pass
                except:
                    pass

                chrome_paths = [
                    r"C:\Program Files\Google\Chrome\Application\chrome.exe",
                    r"C:\Program Files (x86)\Google\Chrome\Application\chrome.exe",
                    os.path.join(os.path.expanduser("~"), "AppData", "Local", "Google", "Chrome", "Application", "chrome.exe"),
                    r"C:\Users\Public\Desktop\Google Chrome.lnk",  # 快捷方式
                ]
                
                # 嘗試從註冊表查找 Chrome 路徑（Windows）
                try:
                    import winreg
                    try:
                        key = winreg.OpenKey(winreg.HKEY_LOCAL_MACHINE, r"SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\chrome.exe")
                        chrome_path_from_reg = winreg.QueryValue(key, None)
                        winreg.CloseKey(key)
                        if chrome_path_from_reg and os.path.exists(chrome_path_from_reg):
                            chrome_paths.insert(0, chrome_path_from_reg)
                    except:
                        pass
                    
                    try:
                        key = winreg.OpenKey(winreg.HKEY_CURRENT_USER, r"SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\chrome.exe")
                        chrome_path_from_reg = winreg.QueryValue(key, None)
                        winreg.CloseKey(key)
                        if chrome_path_from_reg and os.path.exists(chrome_path_from_reg):
                            chrome_paths.insert(0, chrome_path_from_reg)
                    except:
                        pass
                except:
                    pass
                
                # 嘗試從環境變量查找
                try:
                    path_env = os.environ.get('PATH', '')
                    for path_dir in path_env.split(os.pathsep):
                        chrome_path = os.path.join(path_dir, 'chrome.exe')
                        if os.path.exists(chrome_path):
                            chrome_paths.insert(0, chrome_path)
                except:
                    pass
                
                # 嘗試所有路徑
                last_error = None
                for chrome_path in chrome_paths:
                    try:
                        # 如果是快捷方式，需要解析
                        if chrome_path.endswith('.lnk'):
                            try:
                                import win32com.client  # pyright: ignore[reportMissingModuleSource]
                                shell = win32com.client.Dispatch("WScript.Shell")
                                shortcut = shell.CreateShortCut(chrome_path)
                                chrome_path = shortcut.Targetpath
                            except:
                                continue
                        
                        if os.path.exists(chrome_path):
                            # 嘗試多種方法獲取版本
                            # 方法1: 使用 --version 參數
                            try:
                                result = subprocess.run(
                                    [chrome_path, "--version"],
                                    capture_output=True,
                                    text=True,
                                    timeout=10,
                                    creationflags=subprocess.CREATE_NO_WINDOW if hasattr(subprocess, 'CREATE_NO_WINDOW') else 0
                                )
                                if result.returncode == 0 and result.stdout:
                                    # 提取完整版本號，例如 143.0.7499.41
                                    version_match = re.search(r'(\d+)\.(\d+)\.(\d+)\.(\d+)', result.stdout)
                                    if version_match:
                                        return version_match.group(1)  # 返回主版本號（例如 143）
                                    # 如果沒有完整版本號，嘗試提取主版本號
                                    version_match = re.search(r'(\d+)\.', result.stdout)
                                    if version_match:
                                        return version_match.group(1)
                            except Exception as e:
                                last_error = str(e)
                            
                            # 方法2: 從文件版本信息讀取（需要 pywin32）
                            try:
                                import win32api  # pyright: ignore[reportMissingModuleSource]
                                file_info = win32api.GetFileVersionInfo(chrome_path, "\\")
                                version = f"{file_info['FileVersionMS'] >> 16}.{file_info['FileVersionMS'] & 0xFFFF}.{file_info['FileVersionLS'] >> 16}.{file_info['FileVersionLS'] & 0xFFFF}"
                                if version:
                                    version_match = re.search(r'(\d+)\.', version)
                                    if version_match:
                                        return version_match.group(1)
                            except ImportError:
                                # pywin32 未安裝，跳過
                                pass
                            except:
                                pass
                            
                            # 方法3: 從文件屬性讀取（需要 pywin32）
                            try:
                                import win32api  # pyright: ignore[reportMissingModuleSource]
                                version_info = win32api.GetFileVersion(chrome_path)
                                if version_info:
                                    version_str = ".".join(str(v) for v in version_info[:4])
                                    version_match = re.search(r'(\d+)\.', version_str)
                                    if version_match:
                                        return version_match.group(1)
                            except ImportError:
                                # pywin32 未安裝，跳過
                                pass
                            except:
                                pass
                            
                            # 方法4: 讀取安裝目錄下的 version 文件
                            try:
                                chrome_dir = os.path.dirname(chrome_path)
                                version_file = os.path.join(chrome_dir, "..", "..", "version")
                                if os.path.exists(version_file):
                                    with open(version_file, 'r') as f:
                                        version_content = f.read().strip()
                                        version_match = re.search(r'(\d+)\.', version_content)
                                        if version_match:
                                            return version_match.group(1)
                            except:
                                pass
                            
                            # 方法5: 嘗試使用 PowerShell 獲取版本
                            try:
                                ps_command = f'(Get-Item "{chrome_path}").VersionInfo.FileVersion'
                                result = subprocess.run(
                                    ['powershell', '-Command', ps_command],
                                    capture_output=True,
                                    text=True,
                                    timeout=10,
                                    creationflags=subprocess.CREATE_NO_WINDOW if hasattr(subprocess, 'CREATE_NO_WINDOW') else 0
                                )
                                if result.returncode == 0 and result.stdout:
                                    version_match = re.search(r'(\d+)\.', result.stdout)
                                    if version_match:
                                        return version_match.group(1)
                            except:
                                pass
                    except Exception as e:
                        last_error = str(e)
                        continue
                
                # 如果所有方法都失敗，嘗試使用 shutil.which
                try:
                    chrome_path = shutil.which('chrome') or shutil.which('google-chrome') or shutil.which('chromium')
                    if chrome_path and os.path.exists(chrome_path):
                        result = subprocess.run(
                            [chrome_path, "--version"],
                            capture_output=True,
                            text=True,
                            timeout=10,
                            creationflags=subprocess.CREATE_NO_WINDOW if hasattr(subprocess, 'CREATE_NO_WINDOW') else 0
                        )
                        if result.returncode == 0:
                            version_match = re.search(r'(\d+)\.(\d+)\.(\d+)\.(\d+)', result.stdout)
                            if version_match:
                                return version_match.group(1)
                            version_match = re.search(r'(\d+)\.', result.stdout)
                            if version_match:
                                return version_match.group(1)
                except:
                    pass
                
                return None
            
            def download_chromedriver_for_testing(chrome_major_version, progress_callback=None):
                """從 Chrome for Testing API 下載匹配的 ChromeDriver"""
                try:
                    if progress_callback:
                        progress_callback("正在查找匹配的 ChromeDriver 版本...")
                    
                    driver_version = None
                    
                    # 首先嘗試從 known-good-versions 查找匹配的版本
                    if chrome_major_version:
                        try:
                            if progress_callback:
                                progress_callback(f"正在查詢 Chrome {chrome_major_version} 的匹配版本...")
                            known_versions_url = "https://googlechromelabs.github.io/chrome-for-testing/known-good-versions-with-downloads.json"
                            with urllib.request.urlopen(known_versions_url, timeout=30) as kv_response:
                                kv_data = json.loads(kv_response.read().decode())
                                versions = kv_data.get('versions', [])
                                
                                # 查找匹配主版本號的最新版本（從後往前找，因為列表是升序的）
                                matching_versions = []
                                for v in reversed(versions):
                                    version_str = v.get('version', '')
                                    # 檢查主版本號是否匹配
                                    if version_str and version_str.split('.')[0] == str(chrome_major_version):
                                        # 檢查是否有 chromedriver 下載連結
                                        downloads = v.get('downloads', {})
                                        chromedriver = downloads.get('chromedriver', [])
                                        if chromedriver:
                                            # 查找 win64 版本
                                            for item in chromedriver:
                                                if item.get('platform') == 'win64':
                                                    matching_versions.append(version_str)
                                                    break
                                
                                if matching_versions:
                                    # 使用最新的匹配版本（列表已經按版本號排序，最後一個是最新的）
                                    driver_version = matching_versions[0]
                                    if progress_callback:
                                        progress_callback(f"找到匹配版本: {driver_version}")
                                else:
                                    if progress_callback:
                                        progress_callback(f"未找到 Chrome {chrome_major_version} 的匹配版本，嘗試使用最新穩定版本...")
                        except Exception as e:
                            if progress_callback:
                                progress_callback(f"查詢版本時發生錯誤: {str(e)[:50]}")
                    
                    # 如果找不到匹配版本，使用最新穩定版本
                    if not driver_version:
                        try:
                            if progress_callback:
                                progress_callback("查詢最新穩定版本...")
                            version_url = "https://googlechromelabs.github.io/chrome-for-testing/LatestVersions.json"
                            with urllib.request.urlopen(version_url, timeout=15) as response:
                                data = json.loads(response.read().decode())
                                stable_version = data.get('channels', {}).get('Stable', {}).get('version', '')
                                if stable_version:
                                    # 檢查穩定版本的主版本號是否匹配
                                    stable_major = stable_version.split('.')[0]
                                    if stable_major == str(chrome_major_version):
                                        driver_version = stable_version
                                        if progress_callback:
                                            progress_callback(f"使用穩定版本: {driver_version}")
                                    else:
                                        if progress_callback:
                                            progress_callback(f"穩定版本 {stable_version} 與 Chrome {chrome_major_version} 不匹配，繼續查找...")
                        except Exception as e:
                            if progress_callback:
                                progress_callback(f"查詢穩定版本時發生錯誤: {str(e)[:50]}")
                    
                    if not driver_version:
                        if progress_callback:
                            progress_callback("無法找到可用的 ChromeDriver 版本")
                        return None
                    
                    # 構建下載 URL
                    download_url = f"https://storage.googleapis.com/chrome-for-testing-public/{driver_version}/win64/chromedriver-win64.zip"
                    
                    if progress_callback:
                        progress_callback(f"正在下載 ChromeDriver {driver_version}...")
                    
                    # 下載並解壓
                    temp_dir = tempfile.mkdtemp()
                    zip_path = os.path.join(temp_dir, "chromedriver.zip")
                    
                    # 下載文件
                    try:
                        urllib.request.urlretrieve(download_url, zip_path)
                    except Exception as e:
                        if progress_callback:
                            progress_callback(f"下載失敗: {str(e)[:50]}")
                        return None
                    
                    if progress_callback:
                        progress_callback("正在解壓縮...")
                    
                    with zipfile.ZipFile(zip_path, 'r') as zip_ref:
                        zip_ref.extractall(temp_dir)
                    
                    # 查找 chromedriver.exe
                    driver_path = None
                    for root, dirs, files in os.walk(temp_dir):
                        if 'chromedriver.exe' in files:
                            driver_path = os.path.join(root, 'chromedriver.exe')
                            break
                    
                    if driver_path and os.path.exists(driver_path):
                        if progress_callback:
                            progress_callback("正在安裝 ChromeDriver...")
                        # 移動到永久位置（使用版本號作為目錄名）
                        wdm_dir = os.path.join(os.path.expanduser("~"), ".wdm", "drivers", "chromedriver", driver_version, "win64")
                        os.makedirs(wdm_dir, exist_ok=True)
                        final_path = os.path.join(wdm_dir, "chromedriver.exe")
                        if os.path.exists(final_path):
                            try:
                                os.remove(final_path)
                            except:
                                pass
                        shutil.move(driver_path, final_path)
                        
                        # 驗證下載的 ChromeDriver 版本
                        if progress_callback:
                            progress_callback("正在驗證 ChromeDriver 版本...")
                        try:
                            # 嘗試獲取 ChromeDriver 版本信息
                            result = subprocess.run(
                                [final_path, "--version"],
                                capture_output=True,
                                text=True,
                                timeout=5
                            )
                            if result.returncode == 0:
                                driver_version_info = result.stdout.strip()
                                if progress_callback:
                                    progress_callback(f"ChromeDriver 版本: {driver_version_info}")
                        except:
                            pass
                        
                        if progress_callback:
                            progress_callback("ChromeDriver 安裝完成！")
                        return final_path
                    
                except Exception as e:
                    if progress_callback:
                        progress_callback(f"發生錯誤: {str(e)[:50]}")
                return None
            
            # 首先清除可能存在的舊版本緩存
            if progress_window:
                progress_label.config(text="正在清除舊版本緩存...")
                self.root.update()
            
            cache_dir = os.path.join(os.path.expanduser("~"), ".wdm")
            if os.path.exists(cache_dir):
                try:
                    shutil.rmtree(cache_dir)
                except:
                    pass
            
            driver_cache = os.path.join(os.path.expanduser("~"), ".cache", "selenium")
            if os.path.exists(driver_cache):
                try:
                    shutil.rmtree(driver_cache)
                except:
                    pass
            
            # 嘗試使用 Chrome for Testing API 下載
            chrome_version = get_chrome_version()
            driver_path = None
            
            def update_progress(msg):
                if progress_window and progress_label:
                    progress_label.config(text=msg)
                    self.root.update()
            
            # 必須下載匹配的 ChromeDriver，不使用 webdriver-manager
            if not chrome_version:
                # 提供更詳細的錯誤信息
                checked_paths = [
                    r"C:\Program Files\Google\Chrome\Application\chrome.exe",
                    r"C:\Program Files (x86)\Google\Chrome\Application\chrome.exe",
                    os.path.join(os.path.expanduser("~"), "AppData", "Local", "Google", "Chrome", "Application", "chrome.exe"),
                ]
                found_paths = [p for p in checked_paths if os.path.exists(p)]
                error_msg = "無法檢測 Chrome 瀏覽器版本。\n\n"
                error_msg += "已檢查的路徑：\n"
                for p in checked_paths:
                    status = "✓ 存在" if os.path.exists(p) else "✗ 不存在"
                    error_msg += f"  {status}: {p}\n"
                
                if found_paths:
                    # 如果找到了 Chrome，但無法獲取版本，嘗試手動執行命令
                    chrome_path = found_paths[0]
                    error_msg += f"\n找到 Chrome 但無法讀取版本信息。\n"
                    error_msg += f"Chrome 路徑: {chrome_path}\n\n"
                    error_msg += "請嘗試：\n"
                    error_msg += "1. 手動執行以下命令查看版本：\n"
                    error_msg += f'   "{chrome_path}" --version\n'
                    error_msg += "2. 確認 Chrome 可以正常啟動\n"
                    error_msg += "3. 檢查是否有權限問題\n"
                    error_msg += "4. 嘗試重新安裝 Chrome 瀏覽器"
                else:
                    error_msg += "\n請確認：\n"
                    error_msg += "1. Chrome 已正確安裝\n"
                    error_msg += "2. Chrome 安裝在標準位置\n"
                    error_msg += "3. 嘗試重新安裝 Chrome 瀏覽器"
                raise Exception(error_msg)
            
            if progress_window:
                progress_label.config(text=f"檢測到 Chrome 版本: {chrome_version}")
                self.root.update()
            
            # 下載匹配的 ChromeDriver
            driver_path = download_chromedriver_for_testing(chrome_version, update_progress)
            
            if not driver_path or not os.path.exists(driver_path):
                raise Exception(f"無法下載匹配 Chrome {chrome_version} 的 ChromeDriver")
            
            if progress_window:
                progress_label.config(text="正在啟動 Chrome...")
                self.root.update()
            
            init_url = "http://10.5.1.172/AresPortal/login.aspx"
            temp_profile_dir = tempfile.mkdtemp(prefix="aps_chrome_profile_")
            chrome_root_pid = None
            existing_chrome_pids = set()
            spawned_chrome_pids = set()
            debug_port = str(11000 + int(time.time()) % 1000)  # 固定本次使用的 remote debug port
            try:
                import psutil  # type: ignore
                for p in psutil.process_iter(['pid', 'name']):
                    if p.info.get('name') and 'chrome.exe' in p.info['name'].lower():
                        existing_chrome_pids.add(p.info['pid'])
            except Exception:
                existing_chrome_pids = set()
            options = Options()
            # 啟動時將窗口移到屏幕外，避免顯示初始空白頁
            options.add_argument("--window-position=-2000,-2000")
            options.add_argument("--window-size=1920,1080")
            options.add_argument("--start-maximized")
            options.add_argument(f"--user-data-dir={temp_profile_dir}")
            options.add_argument("--profile-directory=Default")
            options.add_argument("--no-first-run")
            options.add_argument("--no-default-browser-check")
            options.add_argument("--new-window")
            # 直接以 app 模式開啟目標網址，避免預設空白分頁
            options.add_argument(f"--app={init_url}")
            options.add_argument(f"--remote-debugging-port={debug_port}")
            options.add_argument("--no-sandbox")
            options.add_argument("--disable-dev-shm-usage")
            options.add_argument("--disable-blink-features=AutomationControlled")
            options.add_experimental_option("excludeSwitches", ["enable-automation"])
            options.add_experimental_option('useAutomationExtension', False)
            
            # 使用下載的 ChromeDriver（窗口在屏幕外）
            try:
                service = Service(driver_path)
                temp_driver = webdriver.Chrome(service=service, options=options)
                try:
                    if hasattr(service, "process") and service.process:
                        chrome_root_pid = service.process.pid
                except:
                    chrome_root_pid = None
                driver = temp_driver
                temp_driver = None
            except Exception as e:
                # 如果失敗，確保清理
                if temp_driver:
                    try:
                        temp_driver.quit()
                    except:
                        pass
                    temp_driver = None
                # 清除失敗的驅動
                try:
                    if os.path.exists(driver_path):
                        os.remove(driver_path)
                except:
                    pass
                # 重新拋出異常，不嘗試 webdriver-manager
                raise Exception(f"無法啟動 ChromeDriver: {str(e)}")

            # 關閉進度窗口
            if progress_window:
                progress_window.destroy()
                progress_window = None
            
            # 啟動後立即只保留單一視窗並導航到目標頁
            try:
                for h in driver.window_handles[:]:
                    driver.switch_to.window(h)
                    # 如果已有目標網址就保留第一個，其他關閉
                    if driver.current_url and init_url.split("://")[1].split("/")[0] in driver.current_url:
                        main_handle = h
                        break
                else:
                    main_handle = driver.current_window_handle
                for h in driver.window_handles[:]:
                    if h != main_handle:
                        try: driver.switch_to.window(h); driver.close()
                        except: pass
                driver.switch_to.window(main_handle)
                # 若還是空白，直接導向目標
                try:
                    if not driver.current_url or driver.current_url in ("", "about:blank", "data:,"):
                        driver.get(init_url)
                except: 
                    try: driver.get(init_url)
                    except: pass
            except Exception:
                pass
            
            # 記錄本次啟動新增的 Chrome PID
            try:
                import psutil  # type: ignore
                current_pids = set()
                for p in psutil.process_iter(['pid', 'name']):
                    if p.info.get('name') and 'chrome.exe' in p.info['name'].lower():
                        current_pids.add(p.info['pid'])
                spawned_chrome_pids = current_pids - existing_chrome_pids
            except Exception:
                spawned_chrome_pids = set()
            
            # 開始執行 PR 流程操作前，將窗口移回屏幕內並最大化
            try:
                # 先將窗口移回屏幕內（位置 0,0）
                driver.set_window_position(0, 0)
                # 然後最大化窗口，讓用戶可以看到操作過程
                driver.maximize_window()
            except:
                try:
                    # 如果最大化失敗，設置窗口位置和大小
                    driver.set_window_position(0, 0)
                    driver.set_window_size(1920, 1080)
                except:
                    pass
            
            def cleanup_windows(target_url):
                try:
                    host_key = target_url.split("://")[1].split("/")[0]
                    keep = None
                    for h in driver.window_handles[:]:
                        driver.switch_to.window(h)
                        url_now = ""
                        try:
                            url_now = driver.current_url
                        except:
                            url_now = ""
                        is_target = (host_key in url_now)
                        if is_target and not keep:
                            keep = h
                        else:
                            try:
                                driver.close()
                            except:
                                pass
                    if not driver.window_handles:
                        driver.switch_to.new_window('tab')
                        driver.get(target_url)
                    else:
                        driver.switch_to.window(driver.window_handles[0])
                except Exception:
                    pass

            # 啟動後清理非目標站台視窗一次
            cleanup_windows(init_url)
            
            # 登入 AresPortal
            try:
                # app 模式有時啟動即在目標頁，若不是則導向
                if not driver.current_url.startswith(init_url):
                    driver.get(init_url)
            except Exception:
                try:
                    driver.get(init_url)
                except Exception:
                    pass
            # 導向後再清理一次，確保僅留目標頁
            cleanup_windows(init_url)
            WebDriverWait(driver, 30).until(lambda d: d.execute_script("return document.readyState") == "complete")
            driver.execute_script(f"document.getElementById('txtLogonName').value = '{username}';")
            driver.execute_script(f"document.getElementById('txtPassword').value = '{password}';")
            WebDriverWait(driver, 30).until(EC.element_to_be_clickable((By.ID, "btnLogon"))).click()
            WebDriverWait(driver, 30).until(EC.url_to_be("http://10.5.1.172/AresPortal/index.aspx"))

            # 導航至生產性PR頁面
            driver.switch_to.frame("Link")
            WebDriverWait(driver, 30).until(EC.element_to_be_clickable((By.ID, "ImageButton5"))).click()
            WebDriverWait(driver, 30).until(EC.element_to_be_clickable((
                By.XPATH, "//td[@valign='middle']/a[contains(@href, \"javascript:__doPostBack('TreeView5','onexpand,0')\")]/img[@class='icon']"
            ))).click()
            WebDriverWait(driver, 30).until(EC.element_to_be_clickable((
                By.XPATH, "//*[@id='TreeView5']/table/tbody/tr/td[contains(., 'ERP類')]/a[1]/img"
            ))).click()
            WebDriverWait(driver, 30).until(EC.presence_of_element_located((
                By.XPATH, "//*[@id='TreeView5']/table/tbody/tr[5]/td/a/font[contains(text(), '生產性PR')]"
            )))
            driver.execute_script(
                "document.evaluate(\"//*[@id='TreeView5']/table/tbody/tr[5]/td/a[1]/img[@class='icon']\", "
                "document, null, XPathResult.FIRST_ORDERED_NODE_TYPE, null).singleNodeValue.click();"
            )
            driver.switch_to.default_content()
            WebDriverWait(driver, 30).until(EC.frame_to_be_available_and_switch_to_it("Main"))

            # 設置查詢日期（過去六個月）
            six_months_ago = datetime.datetime.now() - datetime.timedelta(days=180)
            gmv_rows = []
            gmh_rows = []

            # 查詢 PR 數據
            if fc == "GMV":
                gmv_rows = self.search_factory_pr(driver, "GMV", six_months_ago)
                gmh_rows = self.search_factory_pr(driver, "GMH", six_months_ago)
            else:
                gmv_rows = self.search_factory_pr(driver, fc, six_months_ago)

            # 獲取收件者和副本地址
            to_emails = self.pr_email_entries[fc]['to'].get("1.0", "end-1c").strip()
            cc_emails = self.pr_email_entries[fc]['cc'].get("1.0", "end-1c").strip()
            
            if not to_emails:
                raise ValueError(f"{factory_name} 未設置寄件者（To）")
            cc_emails_list = [email.strip() for email in cc_emails.split(",") if email.strip()] if cc_emails else None

            # 設置郵件內容（GMV 需同時包含越文與中文主旨）
            today_str = datetime.datetime.now().strftime('%Y/%m/%d')
            if fc == "GMV":
                subject = f"{today_str} GMV APS Chưa Đưa vào Tính Toán PR {today_str} GMV APS 未納入計算PR"
            else:
                subject = f"{today_str} {factory_name} APS 未納入計算 PR"
            date_range = f"<p>查詢日期範圍：從 {six_months_ago.strftime('%Y-%m-%d')} 至 {datetime.datetime.now().strftime('%Y-%m-%d')}</p>"

            # 根據查詢結果生成郵件正文
            if fc == "GMV":
                if not gmv_rows and not gmh_rows:
                    body = f"{date_range}<p>此次無流程中之 PR</p>"
                else:
                    body = date_range
                    if gmv_rows:
                        body += self.get_table_html(gmv_rows, PR_FACTORIES['GMV']['name'])
                    if gmh_rows:
                        body += self.get_table_html(gmh_rows, PR_FACTORIES['GMH']['name'])
                    # 如果只有其中一個有數據，提示另一個無數據
                    if gmv_rows and not gmh_rows:
                        body += f"<p>{PR_FACTORIES['GMH']['name']}無流程中之PR，請確認</p>"
                    elif gmh_rows and not gmv_rows:
                        body += f"<p>{PR_FACTORIES['GMV']['name']}無流程中之PR，請確認</p>"
            else:
                if not gmv_rows:
                    body = f"{date_range}<p>此次無流程中之 PR</p>"
                else:
                    body = date_range + self.get_table_html(gmv_rows, factory_name)

            # 添加簽名
            body += self.get_email_signature(is_html=True)

            # 發送郵件
            if self.send_email(to_emails, subject, body, cc_emails_list, is_html=True):
                messagebox.showinfo("成功", f"{factory_name} PR 報告已發送")
                # 郵件發送完成後，關閉爬蟲視窗
                try:
                    # 透過 CDP 直接關閉整個瀏覽器，比 quit 更可靠
                    try:
                        driver.execute_cdp_cmd("Browser.close", {})
                    except:
                        pass
                    driver.quit()
                except:
                    try:
                        driver.close()
                    except:
                        pass
                # 精準清理本次啟動的 Chrome 進程
                try:
                    import psutil  # type: ignore
                    import subprocess
                    if 'chrome_root_pid' in locals() and chrome_root_pid:
                        try:
                            # 直接以 PID 結束整個進程樹，避免殘留視窗
                            subprocess.run(['taskkill', '/F', '/T', '/PID', str(chrome_root_pid)], capture_output=True, timeout=2, stderr=subprocess.DEVNULL)
                        except:
                            pass
                        try:
                            parent = psutil.Process(chrome_root_pid)
                            for child in parent.children(recursive=True):
                                try: child.kill()
                                except: pass
                            try: parent.kill()
                            except: pass
                        except: pass
                    # 關閉本次 remote-debugging-port 啟動的 chrome.exe
                    try:
                        for p in psutil.process_iter(['pid', 'name', 'cmdline']):
                            if p.info.get('name') and 'chrome.exe' in p.info['name'].lower():
                                cmd = " ".join(p.info.get('cmdline') or [])
                                if f"--remote-debugging-port={debug_port}" in cmd:
                                    try:
                                        for c in p.children(recursive=True):
                                            try: c.kill()
                                            except: pass
                                        p.kill()
                                    except: pass
                    except: pass
                    # 關閉本次新增的所有 chrome.exe PID（不影響既有 Chrome）
                    if 'spawned_chrome_pids' in locals():
                        for pid in list(spawned_chrome_pids):
                            try:
                                p = psutil.Process(pid)
                                for child in p.children(recursive=True):
                                    try: child.kill()
                                    except: pass
                                try: p.kill()
                                except: pass
                            except: pass
                    # 多輪嘗試關閉目標 profile 或 debug port 的 chrome（避免殘留空白分頁）
                    try:
                        import time as _t
                        for _ in range(3):
                            for p in psutil.process_iter(['pid', 'name', 'cmdline']):
                                if p.info.get('name') and 'chrome.exe' in p.info['name'].lower():
                                    cmd = " ".join(p.info.get('cmdline') or [])
                                    in_profile = temp_profile_dir.replace("\\", "/") in cmd.replace("\\", "/")
                                    in_port = f"--remote-debugging-port={debug_port}" in cmd
                                    in_spawned = 'spawned_chrome_pids' in locals() and p.info.get('pid') in spawned_chrome_pids
                                    if in_profile or in_port or in_spawned:
                                        try:
                                            for c in p.children(recursive=True):
                                                try: c.kill()
                                                except: pass
                                            p.kill()
                                        except: pass
                            _t.sleep(0.4)
                    except: pass
                except: pass
                # 限定本次臨時 profile 的進程再做一層清理，避免關掉使用者手動開啟的 Chrome
                try:
                    import psutil  # type: ignore
                    for p in psutil.process_iter(['pid', 'name', 'cmdline']):
                        if p.info.get('name') and 'chrome.exe' in p.info['name'].lower():
                            cmd = " ".join(p.info.get('cmdline') or [])
                            if temp_profile_dir.replace("\\", "/") in cmd.replace("\\", "/"):
                                try: p.kill()
                                except: pass
                except: pass
                # 保底：關閉本次 chromedriver
                try:
                    import subprocess
                    subprocess.run(['taskkill', '/F', '/IM', 'chromedriver.exe'], capture_output=True, timeout=2, stderr=subprocess.DEVNULL)
                except:
                    pass
                # 最後保險：連續嘗試強制關閉所有 chrome.exe（可能會關掉手動開啟的 Chrome）
                try:
                    import subprocess
                    for _ in range(2):
                        subprocess.run(['taskkill', '/F', '/IM', 'chrome.exe'], capture_output=True, timeout=2, stderr=subprocess.DEVNULL)
                except:
                    pass
                try:
                    import shutil
                    shutil.rmtree(temp_profile_dir, ignore_errors=True)
                except:
                    pass
                driver = None
                return

        except Exception as e:
            # 關閉進度窗口
            if progress_window:
                try:
                    progress_window.destroy()
                except:
                    pass
            
            err_msg = str(e)
            is_version_mismatch = (
                'ChromeDriver 版本不匹配' in err_msg or
                'This version of ChromeDriver only supports Chrome version' in err_msg or
                'SessionNotCreatedException' in err_msg or
                'session not created' in err_msg.lower() or
                'cannot find Chrome binary' in err_msg or
                'chrome not reachable' in err_msg
            )
            
            if is_version_mismatch:
                # 提取 Chrome 版本信息（如果有的話）
                chrome_version_match = re.search(r'Current browser version is ([\d.]+)', err_msg)
                chrome_version_str = chrome_version_match.group(1) if chrome_version_match else "未知"
                
                # 自動重試（最多重試2次）
                if retry_count < 2:
                    try:
                        import shutil
                        # 強制清除所有緩存
                        cache_dir = os.path.join(os.path.expanduser("~"), ".wdm")
                        if os.path.exists(cache_dir):
                            try:
                                shutil.rmtree(cache_dir)
                            except:
                                pass
                        
                        driver_cache = os.path.join(os.path.expanduser("~"), ".cache", "selenium")
                        if os.path.exists(driver_cache):
                            try:
                                shutil.rmtree(driver_cache)
                            except:
                                pass
                        
                        # 自動重試
                        messagebox.showinfo(
                            "ChromeDriver 版本不符 - 自動修復中",
                            f"檢測到 ChromeDriver 版本與 Chrome 瀏覽器不符。\n\n"
                            f"當前 Chrome 版本：{chrome_version_str}\n\n"
                            f"正在自動清除緩存並重新下載匹配的 ChromeDriver...\n\n"
                            f"請稍候..."
                        )
                        
                        # 遞歸調用，自動重試
                        self.check_pr(fc, retry_count + 1)
                        return
                    except Exception as retry_error:
                        pass
                
                # 如果自動重試失敗，顯示錯誤訊息
                messagebox.showerror(
                    "ChromeDriver 版本不符",
                    f"ChromeDriver 版本與本機 Chrome 瀏覽器不符。\n\n"
                    f"當前 Chrome 版本：{chrome_version_str}\n\n"
                    f"已嘗試自動修復但失敗。\n\n"
                    f"錯誤訊息：{err_msg[:500]}\n\n"
                    f"解決方案：\n"
                    f"1. 確認已安裝最新版本的 webdriver-manager：\n"
                    f"   pip install --upgrade webdriver-manager\n"
                    f"2. 或手動下載對應版本的 ChromeDriver：\n"
                    f"   https://googlechromelabs.github.io/chrome-for-testing/\n\n"
                    f"3. 清除緩存後重新運行程序"
                )
            else:
                messagebox.showerror("錯誤", f"PR 查詢失敗：{e}")
        finally:
            # 確保關閉進度窗口
            try:
                if progress_window:
                    progress_window.destroy()
            except:
                pass
            
            # 確保關閉所有瀏覽器實例
            try:
                if driver:
                    try:
                        # 先嘗試正常關閉
                        driver.quit()
                    except Exception as quit_error:
                        try:
                            # 如果 quit 失敗，嘗試 close
                            driver.close()
                        except:
                            pass
                        # 如果是 undetected-chromedriver，可能需要特殊處理
                        if UC_AVAILABLE and hasattr(driver, '_service'):
                            try:
                                # 強制終止服務
                                if hasattr(driver, 'service') and driver.service:
                                    driver.service.process.terminate()
                            except:
                                pass
            except:
                pass
            
            # 清理可能殘留的 Chrome 進程（僅在 Windows 上）
            try:
                import platform
                if platform.system() == 'Windows':
                    import subprocess
                    try:
                        # 查找並關閉 chromedriver 進程
                        subprocess.run(['taskkill', '/F', '/IM', 'chromedriver.exe'], 
                                      capture_output=True, timeout=2, stderr=subprocess.DEVNULL)
                    except:
                        pass
            except:
                pass

            # 精準清理本次啟動的 Chrome 進程（使用 root pid）
            try:
                import psutil  # type: ignore
                if 'chrome_root_pid' in locals() and chrome_root_pid:
                    try:
                        parent = psutil.Process(chrome_root_pid)
                        for child in parent.children(recursive=True):
                            try: child.kill()
                            except: pass
                        try: parent.kill()
                        except: pass
                    except: pass
            except:
                pass

            # 針對本次臨時 profile 的 chrome.exe 進程做清理（避免影響使用者手動開的 Chrome）
            try:
                import psutil  # type: ignore
                for p in psutil.process_iter(['pid', 'name', 'cmdline']):
                    if p.info.get('name') and 'chrome.exe' in p.info['name'].lower():
                        cmd = " ".join(p.info.get('cmdline') or [])
                        if temp_profile_dir.replace("\\", "/") in cmd.replace("\\", "/") or f"--remote-debugging-port={debug_port}" in cmd:
                            try: p.kill()
                            except: pass
                # 關閉本次新增的 chrome.exe PID
                if 'spawned_chrome_pids' in locals():
                    for pid in list(spawned_chrome_pids):
                        try:
                            proc = psutil.Process(pid)
                            for child in proc.children(recursive=True):
                                try: child.kill()
                                except: pass
                            try: proc.kill()
                            except: pass
                        except: pass
                # 多輪嘗試關閉目標 profile 或 debug port 的 chrome（避免殘留空白分頁）
                try:
                    import time as _t
                    for _ in range(3):
                        for p in psutil.process_iter(['pid', 'name', 'cmdline']):
                            if p.info.get('name') and 'chrome.exe' in p.info['name'].lower():
                                cmd = " ".join(p.info.get('cmdline') or [])
                                in_profile = temp_profile_dir.replace("\\", "/") in cmd.replace("\\", "/")
                                in_port = f"--remote-debugging-port={debug_port}" in cmd
                                in_spawned = 'spawned_chrome_pids' in locals() and p.info.get('pid') in spawned_chrome_pids
                                if in_profile or in_port or in_spawned:
                                    try:
                                        for c in p.children(recursive=True):
                                            try: c.kill()
                                            except: pass
                                        p.kill()
                                    except: pass
                        _t.sleep(0.4)
                except: pass
            except:
                pass

            # 最後保險：連續嘗試強制關閉所有 chrome.exe（可能會關掉手動開啟的 Chrome）
            try:
                import platform, subprocess
                if platform.system() == 'Windows':
                    for _ in range(2):
                        subprocess.run(['taskkill', '/F', '/IM', 'chrome.exe'], capture_output=True, timeout=2, stderr=subprocess.DEVNULL)
            except:
                pass

            # 清理臨時 user-data-dir，避免殘留導致背景視窗
            try:
                import shutil
                if 'temp_profile_dir' in locals() and temp_profile_dir:
                    shutil.rmtree(temp_profile_dir, ignore_errors=True)
            except:
                pass

    def send_stop_work_mail(self, fc):
        to_emails = self.stop_factory_entries[fc]['to'].get("1.0", "end-1c").strip()
        cc_emails = self.stop_factory_entries[fc]['cc'].get("1.0", "end-1c").strip()
        date_str = self.stop_date_entries[fc].get().strip()
        time_str = self.stop_time_entries[fc].get().strip()
        if not to_emails:
            messagebox.showerror("錯誤", f"{FACTORIES[fc]['name']} 未設置收件者（To）")
            return
        if not date_str or not time_str:
            messagebox.showerror("錯誤", "請輸入正確的停工日期與時間！")
            return
        try:
            selected_datetime = datetime.datetime.strptime(f"{date_str} {time_str}", "%Y-%m-%d %H:%M")
        except ValueError:
            messagebox.showerror("錯誤", "請輸入正確的日期（YYYY-MM-DD）或時間（HH:MM）格式")
            return
        month_day = selected_datetime.strftime('%m/%d')
        time_display = selected_datetime.strftime('%H:%M')
        factory_data = FACTORIES[fc]
        if fc == "GMV":
            if not PYTZ_AVAILABLE:
                messagebox.showerror("錯誤", "需要 pytz 套件來處理時區轉換")
                return
            subject = f"Thông Báo Thời Gian Thực Hiện Tác Nghiệp {selected_datetime.strftime('%Y/%m/%d')} ORG:GMV APS 作業執行時間通知"
            tw_tz = pytz.timezone('Asia/Taipei')
            vn_tz = pytz.timezone('Asia/Ho_Chi_Minh')
            tw_time_local = tw_tz.localize(selected_datetime)
            vn_time_converted = tw_time_local.astimezone(vn_tz)
            vn_time_str = vn_time_converted.strftime("%H:%M")
            content = f"""Kính gửi các thành viên: Giờ chạy hệ thống ngày hôm nay: Giờ Đài Loan 「{time_display}」 Giờ Việt Nam「{vn_time_str}」.\nVui lòng dừng các thao tác trước giờ chạy hệ thống.\nThời gian hoàn thành việc chạy hệ thống將由EMAIL通知，請特別注意。\nXIN CẢM ƠN!\n\nDear Warehouse Partners:\n執行日期今日 {month_day} 正文時間「{time_display}」、越南時間「{vn_time_str}」. 請於起始時間前停止帳務作業，復工時間待MAIL通知，請帳務組特別注意，謝謝!!{self.get_email_signature(is_html=False)}"""
        else:
            subject = f"{factory_data['name']} {selected_datetime.strftime('%Y/%m/%d')} APS 作業執行時間通知"
            content = f"""Dear Warehouse Partners:\n執行日期今日 {month_day} 時間「{time_display}」. 請於起始時間前停止帳務作業，復工時間待MAIL通知，請帳務組特別注意，謝謝!!{self.get_email_signature(is_html=False)}"""
        cc_emails_list = [email.strip() for email in cc_emails.split(",") if email.strip()] if cc_emails else None
        try:
            if self.send_email(to_emails, subject, content, cc_emails_list):
                messagebox.showinfo("成功", f"{factory_data['name']} 停工通知已發送")
        except Exception as e:
            messagebox.showerror("錯誤", f"{factory_data['name']} 停工通知發送失敗：{e}")

    def aps_upload_to_drive(self, listbox, attachments):
        files = filedialog.askopenfilenames(filetypes=[("Excel files", "*.xls *.xlsx")])
        if files:
            mds_name = self.aps_mds_entry.get().strip()
            if not mds_name:
                messagebox.showwarning("缺少 MDS", "請先輸入 MDS Name (YYWW-版本) 再上傳。")
                return
            mds_week = mds_name[2:] if len(mds_name) >= 5 else ""
            week_versions = set()
            for file_path in files:
                file_name = os.path.basename(file_path)
                name_lower = file_name.lower()
                if "excess" not in name_lower:
                    messagebox.showerror("檔名不符合", f"檔案 {file_name} 必須包含 'Excess'")
                    return
                m = re.search(r'WW(\d{2}-\d)', file_name, re.IGNORECASE)
                if not m:
                    messagebox.showerror("檔名不符合", f"檔案 {file_name} 必須包含 'WWxx-x' 周別")
                    return
                week_version = m.group(1)
                week_versions.add(week_version)
                if mds_week and not mds_week.endswith(week_version):
                    messagebox.showerror("檔名不符合", f"檔案 {file_name} 周別 {week_version} 與 MDS Name 不符")
                    return
            if len(week_versions) > 1:
                messagebox.showerror("檔名不符合", "所有上傳檔案的周別必須一致")
                return
            # 通過檔名檢查後，逐一上傳
            for file_path in files:
                file_name = os.path.basename(file_path)
                try:
                    link = upload_to_drive_and_share(file_path)
                    file_info = {'name': file_name, 'link': link}
                    attachments.append(file_info)
                    listbox.insert('end', f"{file_name}  (已上傳)")
                except Exception as e:
                    messagebox.showerror("上傳失敗", f"檔案 {file_name} 上傳失敗：{e}")
    def delete_selected_attachment(self, listbox, attachments):
        sel = listbox.curselection()
        if sel:
            for i in reversed(sel):
                listbox.delete(i)
                if i < len(attachments):
                    attachments.pop(i)
    def clear_attachments(self, listbox, attachments):
        listbox.delete(0, tk.END)
        attachments.clear()
    def send_aps_onhand_mail(self):
        to = self.aps_to_entry.get("1.0", "end-1c").strip()
        cc = self.aps_cc_entry.get("1.0", "end-1c").strip()
        mds = self.aps_mds_entry.get().strip()
        if not to:
            messagebox.showerror("錯誤", "收件人為空")
            return
        
        # 取得日期資訊
        today = datetime.datetime.now()
        current_year_full = today.strftime('%Y')
        current_year_short = today.strftime('%y')
        current_month_day = today.strftime('%m%d')
        
        # 處理 MDS 名稱格式
        mds_format_pattern = re.compile(r'^(\d{2})(\d{2})-([1-5])$')
        match = mds_format_pattern.match(mds)
        if match:
            week = match.group(2)
            sub = match.group(3)
            file_name_mds_part = f"WW{week}-{sub}"
        else:
            file_name_mds_part = ''
        
        file_name = f"{file_name_mds_part} APS Excess Report {current_year_short}-{current_month_day}".strip()
        folder_name = f"APS Excess {current_year_full}年度"
        file_path = rf"\\10.5.1.184\coo-資材處\GPMC\Excess report\{folder_name}\{file_name}"
        
        # 郵件內文
        body = (
            "Dear All:<br><br>"
            "Onhand & PR & MO Excess Report資料如附件，請參閱。<br>"
            f"{file_path}<br><br>"
        )
        
        # Google Drive 連結區塊
        if self.aps_attachments:
            body += "Google Drive 連結：<br>"
            for file_info in self.aps_attachments:
                body += f'<a href="{file_info["link"]}">{file_info["name"]}</a><br>'
        
        body += self.get_email_signature(is_html=True)
        
        # 使用日期作為主旨
        selected_date_display = today.strftime("%Y/%m/%d")
        subject = f"{selected_date_display} APS Onhand & PR & MO Excess Report"
        
        if self.send_email(to, subject, body, cc, is_html=True):
            self.aps_attachments = []
            self.aps_attachment_listbox.delete(0, tk.END)
            messagebox.showinfo("成功", "郵件已發送")

    def update_demand_status(self, status, text=""):
        """更新 Demand Summary 狀態指示器"""
        colors = {
            "idle": "#CCCCCC",      # 灰色 - 待機
            "running": "#FFA500",   # 橙色 - 執行中
            "success": "#00FF00",   # 綠色 - 成功
            "error": "#FF0000"      # 紅色 - 錯誤
        }
        color = colors.get(status, "#CCCCCC")
        self.demand_status_canvas.itemconfig(self.demand_status_indicator, fill=color)
        if text:
            self.demand_status_label.config(text=text)
        self.root.update_idletasks()
    
    def get_edge_version(self):
        """獲取 Edge 瀏覽器版本號"""
        try:
            import winreg
            import subprocess
            reg_paths = [
                r"SOFTWARE\Microsoft\Edge\BLBeacon",
                r"SOFTWARE\WOW6432Node\Microsoft\Edge\BLBeacon",
            ]
            for hive in (winreg.HKEY_CURRENT_USER, winreg.HKEY_LOCAL_MACHINE):
                for reg_path in reg_paths:
                    try:
                        key = winreg.OpenKey(hive, reg_path)
                        version, _ = winreg.QueryValueEx(key, "version")
                        winreg.CloseKey(key)
                        if version:
                            version_match = re.search(r'(\d+)\.', str(version))
                            if version_match:
                                return version_match.group(1)
                    except:
                        pass
            
            # 嘗試從註冊表查找 Edge 路徑
            try:
                key = winreg.OpenKey(winreg.HKEY_LOCAL_MACHINE, 
                                   r"SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\msedge.exe")
                edge_path = winreg.QueryValue(key, None)
                winreg.CloseKey(key)
                if edge_path and os.path.exists(edge_path):
                    result = subprocess.run([edge_path, "--version"], capture_output=True, text=True, timeout=10)
                    if result.returncode == 0:
                        version_match = re.search(r'(\d+)\.', result.stdout)
                        if version_match:
                            return version_match.group(1)
            except:
                pass
        except:
            pass
        return None
    
    def download_edgedriver_for_testing(self, edge_major_version, progress_callback=None):
        """從 Microsoft EdgeDriver 官方下載匹配的 EdgeDriver"""
        try:
            import urllib.request
            import json
            import zipfile
            import tempfile
            import shutil
            
            if progress_callback:
                progress_callback("正在查找匹配的 EdgeDriver 版本...")
            
            # 優先使用 webdriver-manager（最可靠的方法）
            if EDGE_DRIVER_MANAGER_AVAILABLE:
                try:
                    if progress_callback:
                        progress_callback("使用 webdriver-manager 自動下載 EdgeDriver...")
                    driver_path = EdgeChromiumDriverManager().install()
                    if driver_path and os.path.exists(driver_path):
                        if progress_callback:
                            progress_callback("EdgeDriver 下載完成！")
                        return driver_path
                except Exception as e:
                    if progress_callback:
                        progress_callback(f"webdriver-manager 失敗，嘗試備用方法: {str(e)[:50]}")
            
            # 備用方法 1：從 Microsoft EdgeDriver API 下載
            if edge_major_version:
                try:
                    if progress_callback:
                        progress_callback(f"正在查詢 Edge {edge_major_version} 的匹配版本...")
                    
                    driver_version = None
                    # 嘗試多種方式獲取版本號
                    version_urls = [
                        f"https://msedgedriver.azureedge.net/LATEST_STABLE_{edge_major_version}",
                        "https://msedgedriver.azureedge.net/LATEST_STABLE",
                    ]
                    
                    for version_url in version_urls:
                        try:
                            with urllib.request.urlopen(version_url, timeout=15) as response:
                                driver_version = response.read().decode().strip()
                                if driver_version:
                                    break
                        except:
                            continue
                    
                    if not driver_version:
                        # 如果 API 失敗，嘗試使用已知的版本格式
                        # Edge 143 對應的 EdgeDriver 版本通常是 143.x.x.x
                        driver_version = f"{edge_major_version}.0.0.0"
                    
                    if progress_callback:
                        progress_callback(f"找到版本: {driver_version}")
                    
                    # 構建下載 URL（嘗試多種格式）
                    download_urls = [
                        f"https://msedgedriver.azureedge.net/{driver_version}/edgedriver_win64.zip",
                        f"https://msedgedriver.azureedge.net/{driver_version}/edgedriver_win32.zip",
                    ]
                    
                    downloaded = False
                    for download_url in download_urls:
                        try:
                            if progress_callback:
                                progress_callback(f"正在下載 EdgeDriver {driver_version}...")
                            
                            # 下載並解壓
                            temp_dir = tempfile.mkdtemp()
                            zip_path = os.path.join(temp_dir, "edgedriver.zip")
                            
                            urllib.request.urlretrieve(download_url, zip_path)
                            
                            if progress_callback:
                                progress_callback("正在解壓縮...")
                            
                            with zipfile.ZipFile(zip_path, 'r') as zip_ref:
                                zip_ref.extractall(temp_dir)
                            
                            # 查找 msedgedriver.exe
                            driver_path = None
                            for root, dirs, files in os.walk(temp_dir):
                                if 'msedgedriver.exe' in files:
                                    driver_path = os.path.join(root, 'msedgedriver.exe')
                                    break
                            
                            if driver_path and os.path.exists(driver_path):
                                if progress_callback:
                                    progress_callback("正在安裝 EdgeDriver...")
                                # 移動到永久位置
                                wdm_dir = os.path.join(os.path.expanduser("~"), ".wdm", "drivers", "edgedriver", driver_version, "win64")
                                os.makedirs(wdm_dir, exist_ok=True)
                                final_path = os.path.join(wdm_dir, "msedgedriver.exe")
                                if os.path.exists(final_path):
                                    try:
                                        os.remove(final_path)
                                    except:
                                        pass
                                shutil.move(driver_path, final_path)
                                
                                if progress_callback:
                                    progress_callback("EdgeDriver 安裝完成！")
                                downloaded = True
                                return final_path
                        except Exception as e:
                            if progress_callback:
                                progress_callback(f"下載 URL {download_url} 失敗: {str(e)[:30]}")
                            continue
                    
                    if not downloaded:
                        if progress_callback:
                            progress_callback("所有下載方法都失敗")
                except Exception as e:
                    if progress_callback:
                        progress_callback(f"下載過程發生錯誤: {str(e)[:50]}")
            
            return None
        except Exception as e:
            if progress_callback:
                progress_callback(f"發生錯誤: {str(e)[:50]}")
        return None
    
    def initialize_edge_driver(self):
        """初始化 Edge WebDriver（自動更新版本）"""
        if not SELENIUM_AVAILABLE:
            raise Exception("未安裝 Selenium")
        
        import tempfile
        import shutil
        
        # 獲取 Edge 版本
        edge_version = self.get_edge_version()
        if not edge_version:
            # 嘗試使用 webdriver-manager
            if EDGE_DRIVER_MANAGER_AVAILABLE:
                try:
                    service = EdgeService(EdgeChromiumDriverManager().install())
                    edge_options = EdgeOptions()
                    desktop_path = os.path.join(os.path.expanduser("~"), "Desktop")
                    download_dir = os.path.join(desktop_path, "APS_Demand_Summary_Temp")
                    if not os.path.exists(download_dir):
                        os.makedirs(download_dir)
                    prefs = {
                        "download.default_directory": download_dir,
                        "download.prompt_for_download": False,
                        "download.directory_upgrade": True,
                        "safebrowsing.enabled": False,
                    }
                    edge_options.add_experimental_option("prefs", prefs)
                    driver = webdriver.Edge(service=service, options=edge_options)
                    return driver, download_dir
                except Exception as e:
                    raise Exception(f"無法初始化 Edge WebDriver: {e}")
            else:
                raise Exception("無法檢測 Edge 版本，且未安裝 webdriver-manager")
        
        # 清除緩存
        cache_dir = os.path.join(os.path.expanduser("~"), ".wdm")
        if os.path.exists(cache_dir):
            try:
                shutil.rmtree(cache_dir)
            except:
                pass
        
        # 下載匹配的 EdgeDriver
        def update_progress(msg):
            self.update_demand_status("running", msg)
        
        driver_path = self.download_edgedriver_for_testing(edge_version, update_progress)
        
        # 如果下載失敗，嘗試多種備用方案
        if not driver_path or not os.path.exists(driver_path):
            # 備用方案 1：直接使用 webdriver-manager（不指定版本）
            if EDGE_DRIVER_MANAGER_AVAILABLE:
                try:
                    update_progress("使用 webdriver-manager 作為備用方案...")
                    driver_path = EdgeChromiumDriverManager().install()
                    if driver_path and os.path.exists(driver_path):
                        service = EdgeService(driver_path)
                    else:
                        raise Exception("webdriver-manager 下載失敗")
                except Exception as e:
                    # 備用方案 2：嘗試使用系統 PATH 中的 msedgedriver
                    try:
                        update_progress("嘗試使用系統 PATH 中的 EdgeDriver...")
                        service = EdgeService()  # 不指定路徑，讓 Selenium 自動尋找
                    except:
                        raise Exception(f"無法下載或找到匹配 Edge {edge_version} 的 EdgeDriver。\n請確認：\n1. 已安裝 webdriver-manager: pip install webdriver-manager\n2. 或手動下載 EdgeDriver 並放在系統 PATH 中")
            else:
                # 如果沒有 webdriver-manager，嘗試使用系統 PATH
                try:
                    update_progress("嘗試使用系統 PATH 中的 EdgeDriver...")
                    service = EdgeService()
                except:
                    raise Exception(f"無法下載匹配 Edge {edge_version} 的 EdgeDriver。\n請安裝 webdriver-manager: pip install webdriver-manager\n或手動下載 EdgeDriver 並放在系統 PATH 中")
        else:
            service = EdgeService(driver_path)
        
        # 設定下載目錄（改為桌面臨時目錄）
        desktop_path = os.path.join(os.path.expanduser("~"), "Desktop")
        download_dir = os.path.join(desktop_path, "APS_Demand_Summary_Temp")
        if not os.path.exists(download_dir):
            os.makedirs(download_dir)
        
        edge_options = EdgeOptions()
        edge_options.add_argument("--start-maximized")
        edge_options.add_argument("--disable-cache")
        edge_options.add_argument("--no-sandbox")
        edge_options.add_argument("--disable-dev-shm-usage")
        prefs = {
            "download.default_directory": download_dir,
            "download.prompt_for_download": False,
            "download.directory_upgrade": True,
            "safebrowsing.enabled": False,
            "plugins.always_open_pdf_externally": True,
        }
        edge_options.add_experimental_option("prefs", prefs)
        
        driver = webdriver.Edge(service=service, options=edge_options)
        
        # 確保主窗口在瀏覽器打開後仍然可見
        try:
            self.root.after(0, lambda: self._ensure_window_visible())
        except:
            pass
        
        return driver, download_dir
    
    def _ensure_window_visible(self):
        """確保主窗口保持可見並在前台"""
        try:
            self.root.deiconify()  # 如果窗口被最小化，恢復顯示
            self.root.lift()  # 將窗口提升到前台
            self.root.update_idletasks()  # 更新窗口狀態
        except:
            pass
    
    def search_demand_summary_email(self, search_date):
        """搜索指定日期的 Demand Summary 郵件（僅檢查是否存在，不提取內容）"""
        try:
            date_obj = datetime.datetime.strptime(search_date, "%Y-%m-%d")
            date_str = date_obj.strftime("%d-%b-%Y")
        except:
            date_str = search_date
        
        try:
            mail = imaplib.IMAP4_SSL(IMAP_SERVER, IMAP_PORT)
            mail.login(self.email_account, self.password)
            mail.select('inbox')
            
            # 搜索今天的郵件，主旨：APS Demand Summary - Alert Mail（不限制寄件者）
            search_criteria = f'(SINCE "{date_str}" SUBJECT "APS Demand Summary - Alert Mail")'
            typ, data = mail.search(None, search_criteria)
            
            mail.close()
            mail.logout()
            
            # 只返回是否存在郵件（不提取內容）
            if data[0] and data[0].strip():
                return True
            else:
                return False
        except Exception as e:
            try:
                mail.close()
                mail.logout()
            except:
                pass
            return False
    
    def verify_mds_name_from_tools(self, input_mds, uploaded_links, renamed_files, driver=None):
        """驗證工具網站上的 MDS Name 是否與輸入的 MDS Name 一致"""
        should_close_driver = False
        try:
            self.update_demand_status("running", "正在重新登入工具網站驗證 MDS...")
            
            # 如果沒有提供 driver，重新初始化 Edge WebDriver
            if driver is None:
                driver, _ = self.initialize_edge_driver()
                should_close_driver = True
            
            try:
                # 如果 driver 已經在目標頁面，不需要重新登入
                current_url = driver.current_url
                if "mainpage.aspx" not in current_url:
                    # 訪問登入頁面
                    driver.get("http://tools.gemteks.com/login.aspx?ReturnUrl=%2F")
                    time.sleep(1)
                    
                    # 處理進入按鈕
                    try:
                        proceed_button = WebDriverWait(driver, 5).until(
                            EC.element_to_be_clickable((By.XPATH, '//*[@id="proceed-button"]')))
                        proceed_button.click()
                        time.sleep(1)
                    except:
                        pass
                    
                    # 登入
                    wait = WebDriverWait(driver, 60)
                    employee_no_field = wait.until(EC.element_to_be_clickable((By.XPATH, '//*[@id="userLogin_UserName"]')))
                    employee_no_field.clear()
                    employee_no_field.send_keys("18003221")
                    
                    password_field = wait.until(EC.element_to_be_clickable((By.XPATH, '//*[@id="userLogin_Password"]')))
                    password_field.clear()
                    password_field.send_keys("123456")
                    
                    sign_in_button = wait.until(EC.element_to_be_clickable((By.XPATH, '//*[@id="userLogin_LoginButton"]')))
                    sign_in_button.click()
                    
                    wait.until(EC.url_contains("mainpage.aspx"))
                    time.sleep(2)
                
                # 點擊指定連結
                wait = WebDriverWait(driver, 60)
                link_element = wait.until(EC.element_to_be_clickable(
                    (By.XPATH, '/html/body/form/div[3]/div[2]/table[2]/tbody/tr/td[8]/div/a')))
                link_element.click()
                time.sleep(3)
                
                # 檢查兩個元素的 MDS Name
                try:
                    mds_element_1 = wait.until(EC.presence_of_element_located(
                        (By.XPATH, '/html/body/form/div[5]/table/tbody/tr/td[3]/div[2]/div/table/tbody/tr[2]/td[3]/span')))
                    mds_value_1 = mds_element_1.text.strip()
                except:
                    mds_value_1 = None
                
                try:
                    mds_element_2 = wait.until(EC.presence_of_element_located(
                        (By.XPATH, '/html/body/form/div[5]/table/tbody/tr/td[3]/div[2]/div/table/tbody/tr[3]/td[3]/span')))
                    mds_value_2 = mds_element_2.text.strip()
                except:
                    mds_value_2 = None
                
                if should_close_driver:
                    driver.quit()
                
                # 驗證 MDS Name 是否一致
                # 規則：輸入的 MDS 必須是 2553-1 格式（無前綴）
                # 工具網站顯示的 MDS 必須是 HK2553-1 或 VN2553-1 格式（有 HK 或 VN 前綴）
                # 只接受以下匹配：
                #   輸入: 2553-1 → 工具網站: HK2553-1 ✅
                #   輸入: 2553-1 → 工具網站: VN2553-1 ✅
                
                def extract_mds_core(mds_str):
                    """提取 MDS 的核心部分（YYWW-版本），移除 HK/VN/WK 前綴"""
                    if not mds_str:
                        return None
                    # 移除空格，轉為大寫
                    mds_clean = mds_str.strip().upper().replace(" ", "")
                    # 移除 HK、VN、WK 前綴
                    prefixes = ["HK", "VN", "WK"]
                    for prefix in prefixes:
                        if mds_clean.startswith(prefix):
                            mds_clean = mds_clean[len(prefix):]
                            break
                    return mds_clean
                
                def has_valid_prefix(mds_str):
                    """檢查是否有有效的 HK 或 VN 前綴"""
                    if not mds_str:
                        return False
                    mds_clean = mds_str.strip().upper().replace(" ", "")
                    return mds_clean.startswith("HK") or mds_clean.startswith("VN")
                
                # 提取輸入的 MDS 核心部分（必須是 2553-1 格式，無前綴）
                input_mds_clean = input_mds.strip().upper().replace(" ", "")
                input_mds_core = extract_mds_core(input_mds)
                
                # 驗證輸入格式：必須是 YYWW-版本 格式，不能有 HK/VN 前綴
                if not input_mds_core or input_mds_clean != input_mds_core:
                    # 輸入的 MDS 有前綴，不符合要求
                    return False
                
                # 檢查工具網站的兩個值是否都匹配
                # 規則：必須同時有 HK 和 VN 兩個值，且兩個值都必須匹配輸入的 MDS Name
                # 例如：輸入 2603-1，工具網站上必須同時有 HK2603-1 和 VN2603-1
                
                # 檢查 HK 和 VN 是否都匹配
                hk_matched = False
                vn_matched = False
                
                if mds_value_1:
                    mds_1_clean = mds_value_1.strip().upper().replace(" ", "")
                    mds_1_core = extract_mds_core(mds_value_1)
                    if mds_1_clean.startswith("HK") and mds_1_core and mds_1_core == input_mds_core:
                        hk_matched = True
                    elif mds_1_clean.startswith("VN") and mds_1_core and mds_1_core == input_mds_core:
                        vn_matched = True
                
                if mds_value_2:
                    mds_2_clean = mds_value_2.strip().upper().replace(" ", "")
                    mds_2_core = extract_mds_core(mds_value_2)
                    if mds_2_clean.startswith("HK") and mds_2_core and mds_2_core == input_mds_core:
                        hk_matched = True
                    elif mds_2_clean.startswith("VN") and mds_2_core and mds_2_core == input_mds_core:
                        vn_matched = True
                
                # 必須 HK 和 VN 都匹配才能返回 True
                if hk_matched and vn_matched:
                    return True
                else:
                    # 驗證失敗，返回 False（不自動發送）
                    return False
                    
            except Exception as e:
                if should_close_driver:
                    try:
                        driver.quit()
                    except:
                        pass
                # 驗證過程出錯，返回 False（不自動發送）
                return False
                
        except Exception as e:
            if should_close_driver and driver:
                try:
                    driver.quit()
                except:
                    pass
            # 初始化失敗或其他錯誤，返回 False
            return False
    
    def check_version_2_conditions(self, driver):
        """檢查版本 -2 的條件（檢查特定 XPath 元素）
        
        流程：
        1. 先點選 /html/body/form/div[3]/div[2]/table[2]/tbody/tr/td[4]/div/a
        2. 再點選 /html/body/form/div[5]/table/tbody/tr/td[1]/div/div/div/div[2]/table[1]/tbody/tr[2]/td[2]/a
        3. 檢查狀態是否為 COMPLETE
        4. 檢查多個欄位是否有值
        5. 檢查兩個欄位是否為空白
        """
        try:
            wait = WebDriverWait(driver, 60)
            
            # 確保在 mainpage.aspx
            if "mainpage.aspx" not in driver.current_url:
                driver.get("http://tools.gemteks.com/mainpage.aspx")
                time.sleep(2)
            
            # 步驟 1：點選第一個連結
            try:
                first_link = wait.until(EC.element_to_be_clickable(
                    (By.XPATH, '/html/body/form/div[3]/div[2]/table[2]/tbody/tr/td[4]/div/a')))
                first_link.click()
                time.sleep(2)
            except Exception as e:
                return False
            
            # 步驟 2：點選第二個連結
            try:
                second_link = wait.until(EC.element_to_be_clickable(
                    (By.XPATH, '/html/body/form/div[5]/table/tbody/tr/td[1]/div/div/div/div[2]/table[1]/tbody/tr[2]/td[2]/a')))
                second_link.click()
                time.sleep(3)
            except Exception as e:
                return False
            
            # 步驟 3：檢查狀態是否為 COMPLETE
            try:
                status_element = wait.until(EC.presence_of_element_located(
                    (By.XPATH, '/html/body/form/div[5]/table/tbody/tr/td[3]/div[3]/div/table/tbody/tr[2]/td[2]')))
                status_text = status_element.text.strip().upper()
                if status_text != "COMPLETE":
                    return False
            except:
                return False
            
            # 步驟 4：檢查需要有值的欄位
            required_fields = [
                '/html/body/form/div[5]/table/tbody/tr/td[3]/div[3]/div/table/tbody/tr[2]/td[3]',
                '/html/body/form/div[5]/table/tbody/tr/td[3]/div[3]/div/table/tbody/tr[2]/td[4]',
                '/html/body/form/div[5]/table/tbody/tr/td[3]/div[3]/div/table/tbody/tr[2]/td[5]',
                '/html/body/form/div[5]/table/tbody/tr/td[3]/div[3]/div/table/tbody/tr[2]/td[6]',
                '/html/body/form/div[5]/table/tbody/tr/td[3]/div[3]/div/table/tbody/tr[2]/td[7]',
                '/html/body/form/div[5]/table/tbody/tr/td[3]/div[3]/div/table/tbody/tr[2]/td[8]',
                '/html/body/form/div[5]/table/tbody/tr/td[3]/div[3]/div/table/tbody/tr[2]/td[9]',
                '/html/body/form/div[5]/table/tbody/tr/td[3]/div[3]/div/table/tbody/tr[2]/td[10]',
                '/html/body/form/div[5]/table/tbody/tr/td[3]/div[3]/div/table/tbody/tr[2]/td[11]',
                '/html/body/form/div[5]/table/tbody/tr/td[3]/div[3]/div/table/tbody/tr[2]/td[13]',
                '/html/body/form/div[5]/table/tbody/tr/td[3]/div[3]/div/table/tbody/tr[2]/td[14]',
                '/html/body/form/div[5]/table/tbody/tr/td[3]/div[3]/div/table/tbody/tr[2]/td[15]',
                '/html/body/form/div[5]/table/tbody/tr/td[3]/div[3]/div/table/tbody/tr[2]/td[17]',
            ]
            
            for xpath in required_fields:
                try:
                    element = wait.until(EC.presence_of_element_located((By.XPATH, xpath)))
                    value = element.text.strip()
                    if not value:
                        return False
                except:
                    return False
            
            # 步驟 5：檢查需要為空白的欄位
            empty_fields = [
                '/html/body/form/div[5]/table/tbody/tr/td[3]/div[3]/div/table/tbody/tr[2]/td[12]',
                '/html/body/form/div[5]/table/tbody/tr/td[3]/div[3]/div/table/tbody/tr[2]/td[16]',
            ]
            
            for xpath in empty_fields:
                try:
                    element = wait.until(EC.presence_of_element_located((By.XPATH, xpath)))
                    value = element.text.strip()
                    if value:
                        return False
                except:
                    pass  # 如果找不到元素，視為空白
            
            return True
        except Exception as e:
            return False
    
    def send_chat_notification(self, title, message, webhook_url=None):
        """發送 Google Chat 通知"""
        try:
            # 使用配置中的 Webhook URL（如果未提供參數）
            webhook_url = webhook_url or CHAT_WEBHOOK_URL
            
            # 如果沒有配置 Webhook URL，跳過
            if not webhook_url or not webhook_url.strip():
                return False
            
            webhook_url = webhook_url.strip()
            
            # 準備要發送的訊息內容（Google Chat 格式）
            import urllib.request
            import urllib.parse
            import json
            
            # Google Chat 支援多種格式，這裡使用最簡單的文本格式
            # 如果訊息中已經包含「請IT人員協助處理」，則不再添加額外的時間和狀態
            if "請IT人員協助處理" in message or "請IT人員協助" in message:
                formatted_message = f"*{title}*\n\n{message}"
            else:
                formatted_message = f"*{title}*\n\n{message}\n\n"
                formatted_message += f"⏰ 時間: {datetime.datetime.now().strftime('%Y/%m/%d %H:%M:%S')}\n"
                formatted_message += f"📊 狀態: 需要 IT 人員協助處理"
            
            payload = {
                "text": formatted_message
            }
            
            # 發送 HTTP POST 請求
            data = json.dumps(payload).encode('utf-8')
            req = urllib.request.Request(
                webhook_url,
                data=data,
                headers={'Content-Type': 'application/json; charset=UTF-8'}
            )
            
            response = urllib.request.urlopen(req, timeout=10)
            if response.status == 200:
                return True
            else:
                return False
                
        except Exception as e:
            # 靜默處理錯誤，避免影響主要流程
            return False
    
    def send_timeout_notification(self, mds):
        """超過 1.5 小時後發送通知（郵件和 Google Chat）
        
        郵件收件人：從 Google Sheet 配置中讀取（Category=demand, Type=to_emails/cc_emails）
        Google Chat：使用配置中的 CHAT_WEBHOOK_URL
        """
        try:
            # 嘗試獲取工具網站上的 MDS Name
            tools_mds = None
            driver = None
            try:
                driver, _ = self.initialize_edge_driver()
                wait = WebDriverWait(driver, 60)
                driver.get("http://tools.gemteks.com/login.aspx?ReturnUrl=%2F")
                time.sleep(1)
                
                # 處理進入按鈕
                try:
                    proceed_button = WebDriverWait(driver, 5).until(
                        EC.element_to_be_clickable((By.XPATH, '//*[@id="proceed-button"]')))
                    proceed_button.click()
                    time.sleep(1)
                except:
                    pass
                
                # 登入
                employee_no_field = wait.until(EC.element_to_be_clickable((By.XPATH, '//*[@id="userLogin_UserName"]')))
                employee_no_field.clear()
                employee_no_field.send_keys("18003221")
                
                password_field = wait.until(EC.element_to_be_clickable((By.XPATH, '//*[@id="userLogin_Password"]')))
                password_field.clear()
                password_field.send_keys("123456")
                
                sign_in_button = wait.until(EC.element_to_be_clickable((By.XPATH, '//*[@id="userLogin_LoginButton"]')))
                sign_in_button.click()
                
                wait.until(EC.url_contains("mainpage.aspx"))
                time.sleep(2)
                
                # 點擊指定連結
                link_element = wait.until(EC.element_to_be_clickable(
                    (By.XPATH, '/html/body/form/div[3]/div[2]/table[2]/tbody/tr/td[8]/div/a')))
                link_element.click()
                time.sleep(3)
                
                # 檢查兩個元素的 MDS Name
                try:
                    mds_element_1 = wait.until(EC.presence_of_element_located(
                        (By.XPATH, '/html/body/form/div[5]/table/tbody/tr/td[3]/div[2]/div/table/tbody/tr[2]/td[3]/span')))
                    tools_mds = mds_element_1.text.strip()
                except:
                    try:
                        mds_element_2 = wait.until(EC.presence_of_element_located(
                            (By.XPATH, '/html/body/form/div[5]/table/tbody/tr/td[3]/div[2]/div/table/tbody/tr[3]/td[3]/span')))
                        tools_mds = mds_element_2.text.strip()
                    except:
                        pass
            except:
                # 如果獲取工具網站 MDS Name 失敗，繼續發送通知但不包含工具網站的值
                pass
            finally:
                # 確保 driver 正確關閉
                if driver:
                    try:
                        driver.quit()
                    except:
                        pass
            
            # 發送郵件通知（收件人從 Google Sheet 配置中讀取）
            # 超時通知郵件優先使用專屬設定（demand_timeout），如果沒有則使用 Demand Summary 設定
            timeout_to_emails = self.settings["aps_mail"]["demand_timeout"]["to_emails"]
            timeout_cc_emails = self.settings["aps_mail"]["demand_timeout"]["cc_emails"]
            
            # 如果有設定超時通知專屬收件人，使用專屬設定；否則使用 Demand Summary 設定
            if timeout_to_emails or timeout_cc_emails:
                to_emails = timeout_to_emails
                cc_emails = timeout_cc_emails
            else:
                # 如果沒有設定超時通知專屬收件人，則使用 Demand Summary 設定
                if hasattr(self, 'demand_to_entry') and hasattr(self, 'demand_cc_entry'):
                    to_emails = self.demand_to_entry.get("1.0", "end-1c").strip()
                    cc_emails = self.demand_cc_entry.get("1.0", "end-1c").strip()
                else:
                    # 從 Google Sheet 配置中讀取（self.settings 已從 Google Sheet 載入）
                    to_emails = self.settings["aps_mail"]["demand_summary"]["to_emails"]
                    cc_emails = self.settings["aps_mail"]["demand_summary"]["cc_emails"]
            
            if to_emails:
                today = datetime.datetime.now()
                mmdd = today.strftime('%m%d')
                subject = f"⚠️ Demand Summary 自動化流程超時通知 - MDS: {mds}"
                
                # 根據是否獲取到工具網站 MDS Name 生成不同的訊息
                if tools_mds:
                    body = (
                        f"Dear All:<br><br>"
                        f"錯誤訊息：MDS Name 為 {mds} 好用工具SRM MDS Name 為 {tools_mds} 不符<br><br>"
                        f"請IT人員協助處理<br><br>"
                        f"執行時間：{today.strftime('%Y/%m/%d %H:%M:%S')}<br><br>"
                    )
                else:
                    body = (
                        f"Dear All:<br><br>"
                        f"Demand Summary 自動化流程已執行超過 1.5 小時，MDS Name: {mds}<br>"
                        f"系統可能出現異常，請 IT 人員協助檢查並確認工具網站上的 MDS Name 是否與輸入版本一致。<br>"
                        f"確認後請使用「手動發送郵件」按鈕發送。<br><br>"
                        f"執行時間：{today.strftime('%Y/%m/%d %H:%M:%S')}<br><br>"
                    )
                
                body += self.get_email_signature(is_html=True)
                
                cc_list = [email.strip() for email in cc_emails.split(",") if email.strip()] if cc_emails else None
                self.send_email(to_emails, subject, body, cc_list, is_html=True)
            
            # 發送 Google Chat 通知
            chat_title = f"⚠️ Demand Summary 自動化流程超時通知 - MDS: {mds}"
            
            # 根據是否獲取到工具網站 MDS Name 生成不同的訊息
            if tools_mds:
                chat_message = f"錯誤訊息：MDS Name 為 {mds} 好用工具SRM MDS Name 為 {tools_mds} 不符\n\n請IT人員協助處理"
            else:
                chat_message = (
                    f"Demand Summary 自動化流程已執行超過 1.5 小時\n"
                    f"MDS Name: {mds}\n"
                    f"系統可能出現異常，請 IT 人員協助檢查並確認工具網站上的 MDS Name 是否與輸入版本一致。\n"
                    f"確認後請使用「手動發送郵件」按鈕發送。"
                )
            
            self.send_chat_notification(chat_title, chat_message)
            
        except Exception as e:
            pass
    
    def check_uploaded_files_mds_name(self, uploaded_links, input_mds):
        """檢查已上傳的 Google Drive 檔案名稱中的 MDS Name 是否與輸入的 MDS Name 一致"""
        if not uploaded_links:
            return False
        
        # 從輸入的 MDS Name 提取核心部分（例如：2553-1）
        input_mds_clean = input_mds.strip().upper().replace(" ", "")
        
        # 從檔案名稱中提取 MDS Name
        # 檔案名稱格式：GMH 25-1231 WK2553-2 Forecast Demand Summary Report.xlsx
        # 或：25-1231 WK2553-2 Forecast All Org Demand & Supply Summary List.xlsx
        # 需要提取 WK 後面的部分（例如：WK2553-2 → 2553-2）
        
        matched_count = 0
        for file_info in uploaded_links:
            file_name = file_info.get('name', '')
            if not file_name:
                continue
            
            # 使用正則表達式提取 MDS Name（WK後面的部分）
            # 匹配 WK 後面跟著數字和版本號的模式
            mds_pattern = r'WK(\d{4}-\d+)'
            match = re.search(mds_pattern, file_name, re.IGNORECASE)
            
            if match:
                file_mds = match.group(1)  # 提取 2553-2 部分
                file_mds_clean = file_mds.strip().upper().replace(" ", "")
                
                # 比較核心部分
                if file_mds_clean == input_mds_clean:
                    matched_count += 1
                else:
                    # 如果找到不一致的檔案，立即返回 False
                    return False
        
        # 如果所有檔案都匹配，返回 True
        # 至少需要有一個檔案匹配
        return matched_count > 0
    
    def manual_send_demand_summary_mail(self):
        """手動發送 Demand Summary 郵件（版本 -1 專用）
        
        使用場景：
        - 版本 -1 執行自動化流程時，MDS Name 驗證超過 1.5 小時仍不一致
        - 系統已發送 Chat 和郵件通知給 IT 人員
        - IT 人員已確保工具網站上的 MDS Name 與輸入版本一致
        - 使用者點擊此按鈕，系統會再次爬蟲檢查 MDS Name 是否一致
        - 如果一致，直接發送郵件
        """
        if not self.demand_pending_data:
            messagebox.showwarning("無待發送資料", 
                "沒有待發送的郵件資料。\n\n"
                "此功能僅適用於版本 -1 的情況：\n"
                "當 MDS Name 驗證超過 1.5 小時仍不一致時，\n"
                "系統會保存資料供 IT 人員處理後使用。\n\n"
                "請先執行「執行自動化流程」。")
            return
        
        # 檢查是否是版本 -1（只適用於版本 -1）
        data = self.demand_pending_data
        original_mds = data.get('mds', '')
        if not original_mds:
            messagebox.showerror("錯誤", "待發送資料中的 MDS Name 無效")
            return
        
        # 檢查版本號
        mds_parts = original_mds.split('-')
        if len(mds_parts) != 2:
            messagebox.showerror("錯誤", "待發送資料中的 MDS Name 格式錯誤")
            return
        
        original_version = int(mds_parts[1])
        if original_version != 1:
            messagebox.showwarning("不適用", 
                f"手動發送郵件功能僅適用於版本 -1。\n\n"
                f"當前資料的版本為：{original_version}\n\n"
                f"版本 -2 不需要 MDS Name 驗證，會在條件檢查通過後直接發送郵件。")
            return
        
        # 從UI輸入框讀取最新的 MDS Name（用戶可能已更新，IT 人員處理後可能已修正）
        current_mds = self.demand_mds_entry.get().strip()
        if not current_mds:
            messagebox.showerror("錯誤", "請輸入 MDS Name (YYWW-版本)")
            return
        
        if not re.match(r'^\d{4}-\d+$', current_mds):
            messagebox.showerror("錯誤", "MDS Name 格式錯誤，應為 YYWW-版本 (例如: 2553-1)")
            return
        
        # 檢查版本號是否為 -1
        current_mds_parts = current_mds.split('-')
        if len(current_mds_parts) != 2:
            messagebox.showerror("錯誤", "MDS Name 格式錯誤")
            return
        
        current_version = int(current_mds_parts[1])
        if current_version != 1:
            messagebox.showerror("錯誤", 
                f"手動發送郵件功能僅適用於版本 -1。\n\n"
                f"您輸入的 MDS Name 版本為：{current_version}\n"
                f"請輸入版本 -1 的 MDS Name（例如：{current_mds_parts[0]}-1）")
            return
        
        # 確認是否要發送（明確說明是 IT 人員處理後的驗證）
        result = messagebox.askyesno("確認發送", 
            f"確定要手動發送 Demand Summary 郵件嗎？\n\n"
            f"當前 MDS Name: {current_mds}\n"
            f"原始 MDS Name: {original_mds}\n\n"
            "【重要】此功能用於版本 -1 的情況：\n"
            "- 已超過 1.5 小時 MDS Name 驗證不一致\n"
            "- IT 人員已確保工具網站上的 MDS Name 與輸入版本一致\n\n"
            "系統將再次爬蟲檢查工具網站上的 MDS Name 是否一致。\n"
            "如果一致，將直接發送郵件。")
        
        if not result:
            return
        
        try:
            data = self.demand_pending_data
            uploaded_links = data['uploaded_links']
            renamed_files = data.get('renamed_files', [])
            
            # 檢查已上傳的 Google Drive 檔案名稱是否與輸入的 MDS Name 一致
            self.update_demand_status("running", "正在檢查檔案名稱...")
            file_mds_matched = self.check_uploaded_files_mds_name(uploaded_links, current_mds)
            
            if not file_mds_matched:
                self.update_demand_status("error", "檔案名稱不一致")
                messagebox.showerror("檔案名稱不一致", 
                    f"已上傳的 Google Drive 檔案名稱中的 MDS Name 與輸入的 MDS Name ({current_mds}) 不一致！\n\n"
                    "請檢查：\n"
                    "1. 輸入的 MDS Name 是否正確\n"
                    "2. 下載的檔案是否正確\n"
                    "3. 或請重新執行自動化流程")
                return
            
            # 使用UI輸入框的最新 MDS Name 進行驗證
            self.update_demand_status("running", "正在驗證 MDS Name...")
            mds_verified = self.verify_mds_name_from_tools(current_mds, uploaded_links, renamed_files)
            
            if not mds_verified:
                self.update_demand_status("error", "MDS 驗證失敗")
                messagebox.showerror("MDS 驗證失敗", 
                    f"工具網站上的 MDS Name 與輸入的 MDS Name ({current_mds}) 仍然不一致！\n\n"
                    "【版本 -1 手動發送流程】\n"
                    "系統已再次爬蟲檢查，但 MDS Name 仍不一致。\n\n"
                    "請確認：\n"
                    "1. IT 人員是否已處理並確保工具網站上的 MDS Name 正確\n"
                    "2. 輸入的 MDS Name 是否正確\n"
                    "3. 工具網站上的 MDS Name 是否已更新為正確版本\n\n"
                    "確認後請再次點擊「手動發送郵件」按鈕。")
                return
            
            # MDS 驗證通過，繼續發送郵件
            self.update_demand_status("running", "正在發送郵件...")
            
            # 使用最新的 MDS Name 重新生成路徑信息（如果MDS已更新）
            today = datetime.datetime.now()
            date_str = today.strftime("%y-%m%d")
            year_full = today.year
            
            # 生成 MDS 字串（用於路徑）
            mds_parts = current_mds.split('-')
            if len(mds_parts) == 2:
                ww = mds_parts[0][-2:]  # 取後兩位
                version = mds_parts[1]
                folder_mds = f"WK{ww}-{version}"
            else:
                folder_mds = f"WK{current_mds}"
            
            # 從UI輸入框讀取收件人和副本
            if hasattr(self, 'demand_to_entry') and hasattr(self, 'demand_cc_entry'):
                to_emails = self.demand_to_entry.get("1.0", "end-1c").strip()
                cc_emails = self.demand_cc_entry.get("1.0", "end-1c").strip()
            else:
                to_emails = self.settings["aps_mail"]["demand_summary"]["to_emails"]
                cc_emails = self.settings["aps_mail"]["demand_summary"]["cc_emails"]
            
            mmdd = today.strftime('%m%d')
            subject = f"GMV/GMH/ALL== APS Demand summary=={mmdd}"
            
            # 生成固定路徑（使用最新的 MDS Name）
            year_text = f"{year_full}年度"
            file_path = rf"\\10.5.1.184\coo-資材處\GPMC\APS Demand Summary\APS Demand Summary {year_text}\{date_str} {folder_mds} Forecast Demand Summary Report"
            
            body = (
                "Dear All:<br><br>"
                "APS Demand summary資料如附件，請參閱.<br>"
                "Forecast All Org Demand & Supply Summary資料如附件，請參閱.<br>"
                f"{file_path}<br><br>"
            )
            
            if uploaded_links:
                body += "Google Drive 連結：<br>"
                for file_info in uploaded_links:
                    body += f'<a href="{file_info["link"]}">{file_info["name"]}</a><br>'
            
            body += self.get_email_signature(is_html=True)
            
            if to_emails:
                cc_list = [email.strip() for email in cc_emails.split(",") if email.strip()] if cc_emails else None
                if self.send_email(to_emails, subject, body, cc_list, is_html=True):
                    self.update_demand_status("success", "執行成功")
                    self.demand_pending_data = None  # 清除待發送資料
                    messagebox.showinfo("成功", "Demand Summary 郵件已手動發送成功！")
                else:
                    self.update_demand_status("error", "發送失敗")
                    messagebox.showerror("失敗", "郵件發送失敗")
            else:
                self.update_demand_status("error", "無收件人")
                messagebox.showerror("錯誤", "未設定收件人，無法發送郵件")
                
        except Exception as e:
            self.update_demand_status("error", f"錯誤: {str(e)[:30]}")
            messagebox.showerror("錯誤", f"發送失敗：{e}")
    
    def wait_for_download_complete(self, directory, timeout=180):
        """等待下載完成"""
        import glob
        start_time = time.time()
        initial_files = set(os.listdir(directory))
        
        while time.time() - start_time < timeout:
            current_files = set(os.listdir(directory))
            downloading_files = [f for f in current_files if f.endswith(('.crdownload', '.tmp', '.part'))]
            
            if not downloading_files:
                new_files = list(current_files - initial_files)
                if new_files:
                    latest_file = max([os.path.join(directory, f) for f in new_files 
                                     if not f.endswith(('.crdownload', '.tmp', '.part'))], 
                                    key=os.path.getctime, default=None)
                    if latest_file and os.path.getsize(latest_file) > 0:
                        size1 = os.path.getsize(latest_file)
                        time.sleep(1)
                        size2 = os.path.getsize(latest_file)
                        if size1 == size2:
                            return latest_file
            time.sleep(1)
        return None
    
    def stop_demand_summary_automation(self):
        """停止 Demand Summary 自動化流程"""
        if not self.demand_summary_running:
            return
        
        result = messagebox.askyesno("確認停止", "確定要停止 Demand Summary 自動化流程嗎？\n\n停止後將不再自動重試搜尋郵件。")
        if result:
            self.demand_summary_running = False
            self.update_demand_status("idle", "已停止")
            # 恢復按鈕狀態
            if hasattr(self, 'demand_run_btn'):
                self.demand_run_btn.config(text="▶ 執行自動化流程", command=self.run_demand_summary_automation, 
                                          style='Success.TButton')
    
    def run_demand_summary_automation(self):
        """執行 Demand Summary 自動化流程（根據版本號 -1 或 -2 執行不同邏輯）"""
        if self.demand_summary_running:
            # 如果正在執行，顯示停止選項
            self.stop_demand_summary_automation()
            return
        
        mds = self.demand_mds_entry.get().strip()
        if not mds:
            messagebox.showerror("錯誤", "請輸入 MDS Name (YYWW-版本)")
            return
        
        if not re.match(r'^\d{4}-\d+$', mds):
            messagebox.showerror("錯誤", "MDS Name 格式錯誤，應為 YYWW-版本 (例如: 2550-2)")
            return
        
        # 提取版本號
        mds_parts = mds.split('-')
        if len(mds_parts) != 2:
            messagebox.showerror("錯誤", "MDS Name 格式錯誤")
            return
        
        version = int(mds_parts[1])
        
        # 確保主窗口保持可見並在前台
        try:
            self.root.deiconify()  # 如果窗口被最小化，恢復顯示
            self.root.lift()  # 將窗口提升到前台
            self.root.focus_force()  # 強制聚焦到窗口
            self.root.update_idletasks()  # 更新窗口狀態
        except:
            pass
        
        self.demand_summary_running = True
        self.update_demand_status("running", "執行中...")
        
        # 更新按鈕文字為「停止執行」
        if hasattr(self, 'demand_run_btn'):
            self.demand_run_btn.config(text="⏹ 停止執行", command=self.stop_demand_summary_automation, 
                                      style='Danger.TButton')
        
        # 在背景執行
        def run_in_thread():
            try:
                # 確保主窗口在搜索過程中保持可見
                self.root.after(0, lambda: self._ensure_window_visible())
                
                # 1. 搜索今天的郵件
                today_str = datetime.datetime.now().strftime("%Y-%m-%d")
                email_found = False
                
                # 先檢查一次郵件
                self.update_demand_status("running", "正在搜索郵件...")
                # 確保窗口在搜索時保持可見
                self.root.after(0, lambda: self._ensure_window_visible())
                email_found = self.search_demand_summary_email(today_str)
                # 搜索完成後再次確保窗口可見
                self.root.after(0, lambda: self._ensure_window_visible())
                
                # 如果版本 -2 且郵件未找到，會在 _check_version_2_with_retry 中處理
                # 如果版本 -1 且郵件未找到，需要持續重試
                if version == 1 and not email_found:
                    retry_count = 0
                    while not email_found and self.demand_summary_running:
                        retry_count += 1
                        self.update_demand_status("running", f"未找到郵件（第 {retry_count} 次重試），5 分鐘後將再次搜尋...")
                        
                        # 第一次未找到時顯示提示訊息
                        if retry_count == 1:
                            self.root.after(0, lambda: self._ensure_window_visible())
                            self.root.after(0, lambda: messagebox.showinfo(
                                "未找到郵件",
                                f"未找到今天 ({today_str}) 主旨為 'APS Demand Summary - Alert Mail' 的郵件。\n\n"
                                "系統將每隔 5 分鐘自動重試搜尋，直到找到郵件為止。\n\n"
                                "您可以繼續使用程式，系統會在背景持續搜尋。"
                            ))
                        
                        # 每隔 5 分鐘（300 秒）重試一次
                        wait_seconds = 300
                        for remaining in range(wait_seconds, 0, -1):
                            if not self.demand_summary_running:
                                self.update_demand_status("idle", "已停止")
                                return
                            
                            # 每隔一段時間確保窗口可見
                            if remaining % 60 == 0:  # 每分鐘檢查一次
                                self.root.after(0, lambda: self._ensure_window_visible())
                            
                            if remaining % 10 == 0 or remaining == wait_seconds:
                                minutes = remaining // 60
                                seconds = remaining % 60
                                self.update_demand_status("running", 
                                    f"等待中... {minutes} 分 {seconds} 秒後將再次搜尋（第 {retry_count} 次重試）")
                            
                            time.sleep(1)
                        
                        # 再次檢查郵件
                        self.root.after(0, lambda: self._ensure_window_visible())
                        email_found = self.search_demand_summary_email(today_str)
                
                # 如果因為停止執行而退出循環
                if not self.demand_summary_running:
                    return
                
                # 版本 -1 必須找到郵件才能繼續
                if version == 1 and not email_found:
                    messagebox.showwarning("未找到郵件", f"未找到今天 ({today_str}) 主旨為 'APS Demand Summary - Alert Mail' 的郵件")
                    self.update_demand_status("error", "未找到郵件")
                    self.demand_summary_running = False
                    return
                
                # 2. 根據版本號執行不同邏輯
                if version == 1:
                    # 版本 -1：直接執行下載（郵件已找到）
                    self.update_demand_status("running", "版本 -1：開始下載檔案...")
                    driver, download_dir = self._download_demand_summary_files()
                elif version == 2:
                    # 版本 -2：檢查工具網站條件後執行下載
                    # 如果郵件已找到，直接檢查條件；如果未找到，每5分鐘檢查一次條件
                    driver, download_dir = self._check_version_2_with_retry(mds, email_found)
                    if driver is None:
                        # 如果返回 None，可能是用戶停止執行或發生錯誤
                        if self.demand_summary_running:
                            # 如果還在運行中但返回 None，可能是條件檢查失敗
                            pass  # 繼續等待或重試
                        self.demand_summary_running = False
                        return
                else:
                    messagebox.showerror("錯誤", f"不支援的版本號: {version}，僅支援 -1 或 -2")
                    self.update_demand_status("error", "版本號錯誤")
                    self.demand_summary_running = False
                    return
                
                if driver is None or download_dir is None:
                    self.demand_summary_running = False
                    return
                
                # 3. 下載並處理檔案
                # 版本 -2 已經在正確的頁面，不需要重新導航
                is_version_2 = (version == 2)
                downloaded_files, file_org_mapping = self._download_files_from_tools(driver, download_dir, is_version_2=is_version_2)
                
                if not downloaded_files:
                    messagebox.showerror("錯誤", "下載檔案失敗")
                    self.update_demand_status("error", "下載失敗")
                    self.demand_summary_running = False
                    return
                
                driver.quit()
                
                # 4. 重命名檔案並上傳
                renamed_files, uploaded_links = self._process_and_upload_files(downloaded_files, file_org_mapping, mds)
                
                # 5. 根據版本號決定是否驗證 MDS Name
                if version == 1:
                    # 版本 -1：需要驗證 MDS Name 並發送郵件（帶重試機制，每 5 分鐘檢查一次，最多 1.5 小時，超過將發送 Chat 和郵件通知）
                    # 規則：必須確保工具網站上的 HK 和 VN 兩個值都匹配輸入的 MDS Name 才能發送
                    self._verify_and_send_with_retry(mds, uploaded_links, renamed_files)
                elif version == 2:
                    # 版本 -2：條件已檢查通過（狀態為 COMPLETE），直接發送郵件（不需要驗證 MDS Name）
                    self._send_demand_summary_email(mds, uploaded_links, renamed_files)
                
            except Exception as e:
                self.update_demand_status("error", f"錯誤: {str(e)[:30]}")
                messagebox.showerror("錯誤", f"執行失敗：{e}")
                self.demand_summary_running = False
            finally:
                # 清理臨時下載目錄
                self._cleanup_temp_directory()
                self.demand_summary_running = False
                # 恢復按鈕狀態
                if hasattr(self, 'demand_run_btn'):
                    self.root.after(0, lambda: self.demand_run_btn.config(
                        text="▶ 執行自動化流程", 
                        command=self.run_demand_summary_automation, 
                        style='Success.TButton'
                    ))
        
        # 啟動背景執行
        threading.Thread(target=run_in_thread, daemon=True).start()
    
    def _check_version_2_with_retry(self, mds, email_found):
        """版本 -2：檢查條件後下載（如果郵件未找到或條件不符合，每5分鐘檢查一次工具網站條件，最多2小時）"""
        try:
            # 如果郵件已找到，直接檢查條件並下載
            if email_found:
                driver, download_dir = self._check_and_download_version_2(mds)
                # 如果條件不符合，返回 None（_check_and_download_version_2 已經處理了關閉窗口）
                if driver is None:
                    # 條件不符合，進入重試循環（最多2小時）
                    return self._check_version_2_conditions_with_timeout(mds)
                return driver, download_dir
            
            # 如果郵件未找到，每5分鐘檢查一次工具網站條件（最多2小時）
            self.update_demand_status("running", "版本 -2：郵件未找到，開始每5分鐘檢查工具網站條件...")
            return self._check_version_2_conditions_with_timeout(mds)
            
        except Exception as e:
            if 'driver' in locals() and driver:
                try:
                    driver.quit()
                except:
                    pass
            messagebox.showerror("錯誤", f"檢查版本 -2 條件時發生錯誤：{e}")
            return None, None
    
    def _check_version_2_conditions_with_timeout(self, mds):
        """版本 -2：檢查條件（每5分鐘檢查一次，最多1.5小時，超過1.5小時發送 Chat 和郵件通知）"""
        # 使用類屬性存儲結果
        if not hasattr(self, '_version_2_check_result'):
            self._version_2_check_result = None
        self._version_2_check_result = None
        
        check_count = 0
        driver = None
        download_dir = None
        start_time = time.time()
        max_duration = 1.5 * 60 * 60  # 1.5 小時（秒）
        check_interval = 5 * 60  # 5 分鐘（秒）
        last_check_time = start_time
        
        # 創建倒計時窗口
        countdown_window = tk.Toplevel(self.root)
        countdown_window.title("版本 -2 條件檢查重試中")
        # 自适应弹窗大小
        screen_width = self.root.winfo_screenwidth()
        screen_height = self.root.winfo_screenheight()
        popup_width = min(450, int(screen_width * 0.35))
        popup_height = min(250, int(screen_height * 0.3))
        popup_x = (screen_width - popup_width) // 2
        popup_y = (screen_height - popup_height) // 2
        countdown_window.geometry(f"{popup_width}x{popup_height}+{popup_x}+{popup_y}")
        countdown_window.transient(self.root)
        countdown_window.grab_set()
        
        countdown_label = tk.Label(countdown_window, text="", font=("Arial", 14, "bold"))
        countdown_label.pack(pady=20)
        
        status_label = tk.Label(countdown_window, text="正在每 5 分鐘檢查工具網站條件...", font=("Arial", 10))
        status_label.pack(pady=10)
        
        def update_countdown():
            nonlocal driver, download_dir, check_count, last_check_time
            elapsed = time.time() - start_time
            remaining = max_duration - elapsed
            
            if not self.demand_summary_running:
                if driver:
                    try:
                        driver.quit()
                    except:
                        pass
                countdown_window.destroy()
                self.update_demand_status("idle", "已停止")
                self._version_2_check_result = (None, None)
                return
            
            if remaining <= 0:
                # 超過 1.5 小時
                if driver:
                    try:
                        driver.quit()
                    except:
                        pass
                countdown_window.destroy()
                self.update_demand_status("error", "超過 1.5 小時")
                
                # 發送超時通知（Chat 和郵件通知）
                self.send_timeout_notification(mds)
                
                self.root.after(0, lambda: messagebox.showwarning("超時", 
                    f"版本 -2 條件檢查已執行超過 1.5 小時，MDS Name: {mds}\n\n"
                    "系統已發送 Chat 和郵件通知給 IT 人員。\n"
                    "系統可能出現異常，請 IT 人員協助檢查。\n"
                    "確認後請重新執行自動化流程。"))
                self._version_2_check_result = (None, None)
                return
            
            # 更新倒計時顯示
            hours = int(remaining // 3600)
            minutes = int((remaining % 3600) // 60)
            seconds = int(remaining % 60)
            countdown_text = f"剩餘時間: {hours:02d}:{minutes:02d}:{seconds:02d}"
            countdown_label.config(text=countdown_text)
            
            # 每 5 分鐘檢查一次
            if time.time() - last_check_time >= check_interval:
                last_check_time = time.time()
                check_count += 1
                status_label.config(text=f"正在檢查條件（第 {check_count} 次）...")
                self.update_demand_status("running", f"版本 -2：正在檢查條件（第 {check_count} 次）...")
                countdown_window.update()
                
                try:
                    # 重新初始化 driver 並檢查條件
                    if driver:
                        try:
                            driver.quit()
                        except:
                            pass
                    
                    status_label.config(text=f"正在初始化瀏覽器（第 {check_count} 次檢查）...")
                    driver, download_dir = self.initialize_edge_driver()
                    wait = WebDriverWait(driver, 60)
                    
                    # 清空下載目錄
                    if os.path.exists(download_dir):
                        for f in os.listdir(download_dir):
                            try:
                                os.remove(os.path.join(download_dir, f))
                            except:
                                pass
                    
                    driver.get("http://tools.gemteks.com/login.aspx")
                    time.sleep(1)
                    
                    try:
                        proceed_button = WebDriverWait(driver, 5).until(
                            EC.element_to_be_clickable((By.XPATH, '//*[@id="proceed-button"]')))
                        proceed_button.click()
                        time.sleep(1)
                    except:
                        pass
                    
                    employee_no_field = wait.until(EC.element_to_be_clickable((By.XPATH, '//*[@id="userLogin_UserName"]')))
                    employee_no_field.clear()
                    employee_no_field.send_keys("18003221")
                    
                    password_field = wait.until(EC.element_to_be_clickable((By.XPATH, '//*[@id="userLogin_Password"]')))
                    password_field.clear()
                    password_field.send_keys("123456")
                    
                    sign_in_button = wait.until(EC.element_to_be_clickable((By.XPATH, '//*[@id="userLogin_LoginButton"]')))
                    sign_in_button.click()
                    
                    wait.until(EC.url_contains("mainpage.aspx"))
                    time.sleep(2)
                    
                    # 檢查版本 -2 的條件
                    conditions_met = self.check_version_2_conditions(driver)
                    
                    if conditions_met:
                        # 條件符合，導航到下載頁面，不關閉窗口
                        countdown_window.destroy()
                        status_label.config(text="條件符合，正在導航到下載頁面...")
                        self.update_demand_status("running", "版本 -2：條件符合，正在導航到下載頁面...")
                        
                        # 先回到 mainpage.aspx
                        driver.get("http://tools.gemteks.com/mainpage.aspx")
                        time.sleep(2)
                        
                        # 選擇 ERP 標籤
                        erp_tab = wait.until(EC.element_to_be_clickable((By.XPATH, "//a[contains(text(), 'ERP')]")))
                        erp_tab.click()
                        
                        # 點擊菜單元素
                        menu_element = wait.until(EC.element_to_be_clickable((By.XPATH, '//*[@id="ctl00_ctl00_MainContentPlaceHolder_Menun12"]')))
                        menu_element.click()
                        time.sleep(2)
                        
                        # 保存結果供返回
                        self._version_2_check_result = (driver, download_dir)
                        self.update_demand_status("running", "版本 -2：準備下載檔案...")
                        return
                    else:
                        # 條件不符合，關閉 driver，等待5分鐘後再次檢查
                        status_label.config(text=f"條件不符合（第 {check_count} 次），等待 5 分鐘後再次檢查...")
                        self.update_demand_status("running", f"版本 -2：條件不符合（第 {check_count} 次），等待 5 分鐘後再次檢查...")
                        
                        # 第一次檢查失敗時顯示提示
                        if check_count == 1:
                            self.root.after(0, lambda: messagebox.showinfo(
                                "條件不符",
                                "版本 -2 條件檢查失敗（狀態不是 COMPLETE 或欄位不符合）。\n\n"
                                "系統將每隔 5 分鐘自動重試檢查，最多 1.5 小時。\n"
                                "如果超過 1.5 小時仍不符合，將發送 Chat 和郵件通知。\n\n"
                                "您可以繼續使用程式，系統會在背景持續檢查。"
                            ))
                        
                        # 關閉 driver（條件不符合時關閉視窗）
                        driver.quit()
                        driver = None
                        
                except Exception as e:
                    status_label.config(text=f"檢查時發生錯誤: {str(e)[:30]}...")
                    self.update_demand_status("running", f"版本 -2：檢查錯誤（第 {check_count} 次）: {str(e)[:30]}")
                    if driver:
                        try:
                            driver.quit()
                        except:
                            pass
                        driver = None
            
            # 繼續倒計時
            if self.demand_summary_running and remaining > 0:
                countdown_window.after(1000, update_countdown)
            else:
                if not self.demand_summary_running:
                    if driver:
                        try:
                            driver.quit()
                        except:
                            pass
                    countdown_window.destroy()
                    self.update_demand_status("idle", "已停止")
                    if self._version_2_check_result is None:
                        self._version_2_check_result = (None, None)
        
        # 開始倒計時
        update_countdown()
        
        # 等待結果（最多等待1.5小時+一些緩衝時間）
        max_wait_time = max_duration + 60  # 多等1分鐘作為緩衝
        wait_start = time.time()
        while time.time() - wait_start < max_wait_time:
            if self._version_2_check_result is not None:
                result = self._version_2_check_result
                self._version_2_check_result = None  # 重置
                return result
            if not self.demand_summary_running:
                break
            time.sleep(0.5)
        
        # 超時或停止執行
        if self._version_2_check_result is None:
            self._version_2_check_result = None  # 重置
        return None, None
    
    def _check_and_download_version_2(self, mds):
        """版本 -2：檢查條件後下載（郵件已找到的情況）"""
        try:
            # 初始化 Edge WebDriver
            self.update_demand_status("running", "正在初始化 Edge 瀏覽器...")
            driver, download_dir = self.initialize_edge_driver()
            
            # 清空下載目錄
            if os.path.exists(download_dir):
                for f in os.listdir(download_dir):
                    try:
                        os.remove(os.path.join(download_dir, f))
                    except:
                        pass
            
            # 登入並導航到目標頁面
            wait = WebDriverWait(driver, 60)
            driver.get("http://tools.gemteks.com/login.aspx")
            time.sleep(1)
            
            # 處理進入按鈕
            try:
                proceed_button = WebDriverWait(driver, 5).until(
                    EC.element_to_be_clickable((By.XPATH, '//*[@id="proceed-button"]')))
                proceed_button.click()
                time.sleep(1)
            except:
                pass
            
            # 登入
            employee_no_field = wait.until(EC.element_to_be_clickable((By.XPATH, '//*[@id="userLogin_UserName"]')))
            employee_no_field.clear()
            employee_no_field.send_keys("18003221")
            
            password_field = wait.until(EC.element_to_be_clickable((By.XPATH, '//*[@id="userLogin_Password"]')))
            password_field.clear()
            password_field.send_keys("123456")
            
            sign_in_button = wait.until(EC.element_to_be_clickable((By.XPATH, '//*[@id="userLogin_LoginButton"]')))
            sign_in_button.click()
            
            wait.until(EC.url_contains("mainpage.aspx"))
            time.sleep(2)
            
            # 檢查版本 -2 的條件
            self.update_demand_status("running", "正在檢查版本 -2 條件...")
            conditions_met = self.check_version_2_conditions(driver)
            
            if not conditions_met:
                messagebox.showwarning("條件不符", "版本 -2 條件檢查失敗，無法繼續執行")
                driver.quit()
                return None, None
            
            # 條件符合後，需要導航到下載頁面（與版本 -1 相同的路徑）
            # 先回到 mainpage.aspx
            driver.get("http://tools.gemteks.com/mainpage.aspx")
            time.sleep(2)
            
            # 選擇 ERP 標籤
            erp_tab = wait.until(EC.element_to_be_clickable((By.XPATH, "//a[contains(text(), 'ERP')]")))
            erp_tab.click()
            
            # 點擊菜單元素
            menu_element = wait.until(EC.element_to_be_clickable((By.XPATH, '//*[@id="ctl00_ctl00_MainContentPlaceHolder_Menun12"]')))
            menu_element.click()
            time.sleep(2)
            
            return driver, download_dir
        except Exception as e:
            if 'driver' in locals():
                try:
                    driver.quit()
                except:
                    pass
            messagebox.showerror("錯誤", f"檢查版本 -2 條件時發生錯誤：{e}")
            return None, None
    
    def _download_demand_summary_files(self):
        """下載 Demand Summary 檔案（版本 -1）"""
        try:
            # 初始化 Edge WebDriver
            self.update_demand_status("running", "正在初始化 Edge 瀏覽器...")
            driver, download_dir = self.initialize_edge_driver()
            
            # 清空下載目錄
            if os.path.exists(download_dir):
                for f in os.listdir(download_dir):
                    try:
                        os.remove(os.path.join(download_dir, f))
                    except:
                        pass
            
            # 登入並導航到目標頁面
            wait = WebDriverWait(driver, 60)
            driver.get("http://tools.gemteks.com/login.aspx")
            time.sleep(1)
            
            # 處理進入按鈕
            try:
                proceed_button = WebDriverWait(driver, 5).until(
                    EC.element_to_be_clickable((By.XPATH, '//*[@id="proceed-button"]')))
                proceed_button.click()
                time.sleep(1)
            except:
                pass
            
            # 登入
            employee_no_field = wait.until(EC.element_to_be_clickable((By.XPATH, '//*[@id="userLogin_UserName"]')))
            employee_no_field.clear()
            employee_no_field.send_keys("18003221")
            
            password_field = wait.until(EC.element_to_be_clickable((By.XPATH, '//*[@id="userLogin_Password"]')))
            password_field.clear()
            password_field.send_keys("123456")
            
            sign_in_button = wait.until(EC.element_to_be_clickable((By.XPATH, '//*[@id="userLogin_LoginButton"]')))
            sign_in_button.click()
            
            wait.until(EC.url_contains("mainpage.aspx"))
            time.sleep(2)
            
            # 選擇 ERP 標籤
            erp_tab = wait.until(EC.element_to_be_clickable((By.XPATH, "//a[contains(text(), 'ERP')]")))
            erp_tab.click()
            
            # 點擊菜單元素
            menu_element = wait.until(EC.element_to_be_clickable((By.XPATH, '//*[@id="ctl00_ctl00_MainContentPlaceHolder_Menun12"]')))
            menu_element.click()
            time.sleep(2)
            
            return driver, download_dir
        except Exception as e:
            if 'driver' in locals():
                try:
                    driver.quit()
                except:
                    pass
            messagebox.showerror("錯誤", f"初始化瀏覽器時發生錯誤：{e}")
            return None, None
    
    def _download_files_from_tools(self, driver, download_dir, is_version_2=False):
        """從工具網站下載檔案
        
        Args:
            driver: WebDriver 實例
            download_dir: 下載目錄
            is_version_2: 是否為版本 -2（版本 -2 已經在正確的頁面，不需要重新導航）
        """
        try:
            self.update_demand_status("running", "正在執行爬蟲下載...")
            wait = WebDriverWait(driver, 60)
            
            # 版本 -2 已經在正確的頁面（已經點擊了兩個連結並檢查了條件）
            # 版本 -1 需要導航到目標頁面
            if not is_version_2:
                # 如果不在目標頁面，導航到目標頁面
                current_url = driver.current_url
                if "mainpage.aspx" in current_url:
                    # 選擇 ERP 標籤
                    erp_tab = wait.until(EC.element_to_be_clickable((By.XPATH, "//a[contains(text(), 'ERP')]")))
                    erp_tab.click()
                    
                    # 點擊菜單元素
                    menu_element = wait.until(EC.element_to_be_clickable((By.XPATH, '//*[@id="ctl00_ctl00_MainContentPlaceHolder_Menun12"]')))
                    menu_element.click()
                    time.sleep(2)
            
            # 下載檔案
            downloaded_files = []
            file_org_mapping = {}
            organizations = ["GMH", "GMV", "ALL"]
            
            for org in organizations:
                try:
                    org_dropdown = wait.until(EC.element_to_be_clickable(
                        (By.XPATH, "//select[contains(@name, 'Org') or contains(@id, 'Org')]")))
                    select = Select(org_dropdown)
                    select.select_by_visible_text(org)
                    time.sleep(3)
                    
                    excel_button = wait.until(EC.element_to_be_clickable(
                        (By.XPATH, '//*[@id="ctl00_ctl00_MainContentPlaceHolder_ChildContentPlaceHolder_ibtnExcel"]')))
                    excel_button.click()
                    
                    downloaded_file = self.wait_for_download_complete(download_dir)
                    if downloaded_file:
                        downloaded_files.append(downloaded_file)
                        file_org_mapping[downloaded_file] = org
                except Exception as e:
                    continue
            
            # 下載第四個檔案（Expand）
            try:
                checkbox = wait.until(EC.element_to_be_clickable(
                    (By.XPATH, '//*[@id="fieldset1"]/table[2]/tbody/tr/td[2]//input[@type="checkbox"]')))
                if not checkbox.is_selected():
                    checkbox.click()
                time.sleep(2)
                
                excel_button_2 = wait.until(EC.element_to_be_clickable(
                    (By.XPATH, '//*[@id="ctl00_ctl00_MainContentPlaceHolder_ChildContentPlaceHolder_ibtnExcel"]')))
                excel_button_2.click()
                
                downloaded_file = self.wait_for_download_complete(download_dir)
                if downloaded_file:
                    downloaded_files.append(downloaded_file)
                    file_org_mapping[downloaded_file] = 'EXPAND'
            except:
                pass
            
            return downloaded_files, file_org_mapping
        except Exception as e:
            messagebox.showerror("錯誤", f"下載檔案時發生錯誤：{e}")
            return [], {}
    
    def _process_and_upload_files(self, downloaded_files, file_org_mapping, mds):
        """處理並上傳檔案"""
        try:
            # 重命名檔案並創建資料夾
            self.update_demand_status("running", "正在重命名檔案...")
            
            today = datetime.datetime.now()
            date_str = today.strftime("%y-%m%d")
            year_full = today.year
            
            # 生成 MDS 字串
            mds_parts = mds.split('-')
            if len(mds_parts) == 2:
                ww = mds_parts[0][-2:]
                version = mds_parts[1]
                folder_mds = f"WK{ww}-{version}"
            else:
                folder_mds = f"WK{mds}"
            
            mds_wk = f"WK{mds}"
            
            folder_name = f"{date_str} {folder_mds} Forecast Demand Summary Report"
            desktop_path = os.path.join(os.path.expanduser("~"), "Desktop")
            target_folder = os.path.join(desktop_path, folder_name)
            
            if not os.path.exists(target_folder):
                os.makedirs(target_folder)
            
            # 重命名並移動檔案
            renamed_files = []
            for file_path in downloaded_files:
                if not os.path.exists(file_path):
                    continue
                
                file_name_lower = os.path.basename(file_path).lower()
                org = file_org_mapping.get(file_path, '')
                
                if 'expand' in file_name_lower:
                    new_name = f"{date_str} {mds_wk} Forecast All Org Demand & Supply Summary List.xlsx"
                elif org == 'ALL':
                    new_name = f"ALL {date_str} {mds_wk} Forecast Demand Summary Report.xlsx"
                elif org in ['GMH', 'GMV']:
                    new_name = f"{org} {date_str} {mds_wk} Forecast Demand Summary Report.xlsx"
                else:
                    new_name = os.path.basename(file_path)
                
                new_path = os.path.join(target_folder, new_name)
                
                if os.path.exists(new_path):
                    try:
                        os.remove(new_path)
                    except:
                        pass
                
                try:
                    os.rename(file_path, new_path)
                    renamed_files.append(new_path)
                except Exception as e:
                    try:
                        import shutil
                        shutil.copy2(file_path, new_path)
                        renamed_files.append(new_path)
                    except:
                        renamed_files.append(file_path)
            
            # 上傳到 Google Drive
            self.update_demand_status("running", "正在上傳檔案...")
            uploaded_links = []
            for file_path in renamed_files:
                if os.path.exists(file_path):
                    try:
                        link = upload_to_drive_and_share(file_path)
                        if link:
                            uploaded_links.append({'name': os.path.basename(file_path), 'link': link})
                    except Exception as e:
                        continue
            
            return renamed_files, uploaded_links
        except Exception as e:
            messagebox.showerror("錯誤", f"處理檔案時發生錯誤：{e}")
            return [], []
    
    def _verify_and_send_with_retry(self, mds, uploaded_links, renamed_files):
        """驗證 MDS Name 並發送郵件（帶重試機制，每 5 分鐘檢查一次，最多 1.5 小時，超過將發送 Chat 和郵件通知）"""
        try:
            # 第一次驗證
            self.update_demand_status("running", "正在驗證 MDS Name...")
            driver, _ = self.initialize_edge_driver()
            
            # 登入並導航
            wait = WebDriverWait(driver, 60)
            driver.get("http://tools.gemteks.com/login.aspx")
            time.sleep(1)
            
            try:
                proceed_button = WebDriverWait(driver, 5).until(
                    EC.element_to_be_clickable((By.XPATH, '//*[@id="proceed-button"]')))
                proceed_button.click()
                time.sleep(1)
            except:
                pass
            
            employee_no_field = wait.until(EC.element_to_be_clickable((By.XPATH, '//*[@id="userLogin_UserName"]')))
            employee_no_field.clear()
            employee_no_field.send_keys("18003221")
            
            password_field = wait.until(EC.element_to_be_clickable((By.XPATH, '//*[@id="userLogin_Password"]')))
            password_field.clear()
            password_field.send_keys("123456")
            
            sign_in_button = wait.until(EC.element_to_be_clickable((By.XPATH, '//*[@id="userLogin_LoginButton"]')))
            sign_in_button.click()
            
            wait.until(EC.url_contains("mainpage.aspx"))
            time.sleep(2)
            
            mds_verified = self.verify_mds_name_from_tools(mds, uploaded_links, renamed_files, driver)
            
            if mds_verified:
                # 驗證通過，直接發送郵件
                driver.quit()
                self._send_demand_summary_email(mds, uploaded_links, renamed_files)
                return
            
            # 驗證失敗，開始重試機制（每 5 分鐘檢查一次，最多 1.5 小時，超過將發送 Chat 和郵件通知）
            self.update_demand_status("running", "MDS 驗證失敗，開始每 5 分鐘重試檢查...")
            
            # 先關閉當前的 driver
            try:
                driver.quit()
            except:
                pass
            
            # 創建倒計時窗口
            countdown_window = tk.Toplevel(self.root)
            countdown_window.title("MDS 驗證重試中")
            # 自适应弹窗大小
            screen_width = self.root.winfo_screenwidth()
            screen_height = self.root.winfo_screenheight()
            popup_width = min(400, int(screen_width * 0.3))
            popup_height = min(200, int(screen_height * 0.25))
            popup_x = (screen_width - popup_width) // 2
            popup_y = (screen_height - popup_height) // 2
            countdown_window.geometry(f"{popup_width}x{popup_height}+{popup_x}+{popup_y}")
            countdown_window.transient(self.root)
            countdown_window.grab_set()
            
            countdown_label = tk.Label(countdown_window, text="", font=("Arial", 14, "bold"))
            countdown_label.pack(pady=20)
            
            status_label = tk.Label(countdown_window, text="正在每 5 分鐘檢查 MDS Name...", font=("Arial", 10))
            status_label.pack(pady=10)
            
            start_time = time.time()
            max_duration = 1.5 * 60 * 60  # 1.5 小時（秒）
            check_interval = 5 * 60  # 5 分鐘（秒）
            last_check_time = start_time
            retry_driver = None
            
            def update_countdown():
                nonlocal last_check_time, retry_driver
                elapsed = time.time() - start_time
                remaining = max_duration - elapsed
                
                if remaining <= 0:
                    # 超過 1.5 小時
                    if retry_driver:
                        try:
                            retry_driver.quit()
                        except:
                            pass
                    countdown_window.destroy()
                    self.update_demand_status("error", "超過 1.5 小時")
                    
                    # 保存資料供手動發送
                    today = datetime.datetime.now()
                    date_str = today.strftime("%y-%m%d")
                    year_full = today.year
                    mds_parts = mds.split('-')
                    if len(mds_parts) == 2:
                        ww = mds_parts[0][-2:]
                        version = mds_parts[1]
                        folder_mds = f"WK{ww}-{version}"
                    else:
                        folder_mds = f"WK{mds}"
                    
                    self.demand_pending_data = {
                        'uploaded_links': uploaded_links,
                        'renamed_files': renamed_files,
                        'mds': mds,
                        'date_str': date_str,
                        'folder_mds': folder_mds,
                        'year_full': year_full
                    }
                    
                    # 發送超時通知
                    self.send_timeout_notification(mds)
                    
                    messagebox.showwarning("超時", 
                        f"MDS 驗證已執行超過 1.5 小時，MDS Name: {mds}\n\n"
                        "系統已發送 Chat 和郵件通知給 IT 人員。\n"
                        "系統可能出現異常，請 IT 人員協助檢查。\n"
                        "確認後請使用「手動發送郵件」按鈕發送。")
                    return
                
                # 更新倒計時顯示
                hours = int(remaining // 3600)
                minutes = int((remaining % 3600) // 60)
                seconds = int(remaining % 60)
                countdown_label.config(text=f"剩餘時間: {hours:02d}:{minutes:02d}:{seconds:02d}")
                
                # 每 5 分鐘檢查一次
                if time.time() - last_check_time >= check_interval:
                    last_check_time = time.time()
                    status_label.config(text="正在檢查 MDS Name...")
                    countdown_window.update()
                    
                    try:
                        # 重新初始化 driver 並檢查 MDS Name
                        if retry_driver:
                            try:
                                retry_driver.quit()
                            except:
                                pass
                        
                        retry_driver, _ = self.initialize_edge_driver()
                        wait = WebDriverWait(retry_driver, 60)
                        retry_driver.get("http://tools.gemteks.com/login.aspx")
                        time.sleep(1)
                        
                        try:
                            proceed_button = WebDriverWait(retry_driver, 5).until(
                                EC.element_to_be_clickable((By.XPATH, '//*[@id="proceed-button"]')))
                            proceed_button.click()
                            time.sleep(1)
                        except:
                            pass
                        
                        employee_no_field = wait.until(EC.element_to_be_clickable((By.XPATH, '//*[@id="userLogin_UserName"]')))
                        employee_no_field.clear()
                        employee_no_field.send_keys("18003221")
                        
                        password_field = wait.until(EC.element_to_be_clickable((By.XPATH, '//*[@id="userLogin_Password"]')))
                        password_field.clear()
                        password_field.send_keys("123456")
                        
                        sign_in_button = wait.until(EC.element_to_be_clickable((By.XPATH, '//*[@id="userLogin_LoginButton"]')))
                        sign_in_button.click()
                        
                        wait.until(EC.url_contains("mainpage.aspx"))
                        time.sleep(2)
                        
                        # 重新檢查 MDS Name
                        verified = self.verify_mds_name_from_tools(mds, uploaded_links, renamed_files, retry_driver)
                        
                        if verified:
                            # 驗證通過，發送郵件
                            countdown_window.destroy()
                            retry_driver.quit()
                            self._send_demand_summary_email(mds, uploaded_links, renamed_files)
                            return
                        else:
                            status_label.config(text="MDS Name 不一致，將在 5 分鐘後再次檢查...")
                            retry_driver.quit()
                            retry_driver = None
                    except Exception as e:
                        status_label.config(text=f"檢查時發生錯誤: {str(e)[:30]}...")
                        if retry_driver:
                            try:
                                retry_driver.quit()
                            except:
                                pass
                            retry_driver = None
                
                # 繼續倒計時
                countdown_window.after(1000, update_countdown)
            
            # 開始倒計時
            update_countdown()
            
        except Exception as e:
            if 'driver' in locals():
                try:
                    driver.quit()
                except:
                    pass
            messagebox.showerror("錯誤", f"驗證 MDS Name 時發生錯誤：{e}")
    
    def _send_demand_summary_email(self, mds, uploaded_links, renamed_files):
        """發送 Demand Summary 郵件"""
        try:
            self.update_demand_status("running", "正在發送郵件...")
            
            # 從UI輸入框讀取收件人和副本
            if hasattr(self, 'demand_to_entry') and hasattr(self, 'demand_cc_entry'):
                to_emails = self.demand_to_entry.get("1.0", "end-1c").strip()
                cc_emails = self.demand_cc_entry.get("1.0", "end-1c").strip()
            else:
                to_emails = self.settings["aps_mail"]["demand_summary"]["to_emails"]
                cc_emails = self.settings["aps_mail"]["demand_summary"]["cc_emails"]
            
            today = datetime.datetime.now()
            mmdd = today.strftime('%m%d')
            subject = f"GMV/GMH/ALL== APS Demand summary=={mmdd}"
            
            # 生成固定路徑
            date_str = today.strftime("%y-%m%d")
            year_full = today.year
            mds_parts = mds.split('-')
            if len(mds_parts) == 2:
                ww = mds_parts[0][-2:]
                version = mds_parts[1]
                folder_mds = f"WK{ww}-{version}"
            else:
                folder_mds = f"WK{mds}"
            
            year_text = f"{year_full}年度"
            file_path = rf"\\10.5.1.184\coo-資材處\GPMC\APS Demand Summary\APS Demand Summary {year_text}\{date_str} {folder_mds} Forecast Demand Summary Report"
            
            body = (
                "Dear All:<br><br>"
                "APS Demand summary資料如附件，請參閱.<br>"
                "Forecast All Org Demand & Supply Summary資料如附件，請參閱.<br>"
                f"{file_path}<br><br>"
            )
            
            if uploaded_links:
                body += "Google Drive 連結：<br>"
                for file_info in uploaded_links:
                    body += f'<a href="{file_info["link"]}">{file_info["name"]}</a><br>'
            
            body += self.get_email_signature(is_html=True)
            
            if to_emails:
                cc_list = [email.strip() for email in cc_emails.split(",") if email.strip()] if cc_emails else None
                if self.send_email(to_emails, subject, body, cc_list, is_html=True):
                    self.update_demand_status("success", "執行成功")
                    self.demand_pending_data = None
                    messagebox.showinfo("成功", "Demand Summary 自動化流程執行成功！")
                else:
                    self.update_demand_status("error", "發送失敗")
                    messagebox.showerror("失敗", "郵件發送失敗")
            else:
                self.update_demand_status("error", "無收件人")
                messagebox.showerror("錯誤", "未設定收件人，無法發送郵件")
        except Exception as e:
            self.update_demand_status("error", f"發送郵件時發生錯誤: {str(e)[:30]}")
            messagebox.showerror("錯誤", f"發送郵件失敗：{e}")
    
    def _cleanup_temp_directory(self):
        """清理臨時下載目錄"""
        try:
            temp_download_dir = os.path.join(os.path.expanduser("~"), "Desktop", "APS_Demand_Summary_Temp")
            if os.path.exists(temp_download_dir):
                import shutil
                import platform
                if platform.system() == 'Windows':
                    try:
                        import ctypes
                        kernel32 = ctypes.windll.kernel32
                        for root, dirs, files in os.walk(temp_download_dir):
                            for file in files:
                                file_path = os.path.join(root, file)
                                try:
                                    os.chmod(file_path, 0o777)
                                    kernel32.DeleteFileW(ctypes.c_wchar_p(file_path))
                                except:
                                    try:
                                        os.remove(file_path)
                                    except:
                                        pass
                        for root, dirs, files in os.walk(temp_download_dir, topdown=False):
                            for dir_name in dirs:
                                dir_path = os.path.join(root, dir_name)
                                try:
                                    kernel32.RemoveDirectoryW(ctypes.c_wchar_p(dir_path))
                                except:
                                    try:
                                        os.rmdir(dir_path)
                                    except:
                                        pass
                        try:
                            kernel32.RemoveDirectoryW(ctypes.c_wchar_p(temp_download_dir))
                        except:
                            try:
                                os.rmdir(temp_download_dir)
                            except:
                                pass
                    except:
                        shutil.rmtree(temp_download_dir, ignore_errors=True)
                else:
                    shutil.rmtree(temp_download_dir, ignore_errors=True)
        except:
            pass

    def send_mo_excess_no_cancel(self, factory_code):
        """發送 MO Excess（無 Cancelled）郵件，依 r1 版邏輯"""
        try:
            to_email = self.mo_factory_entries[factory_code]['to'].get("1.0", "end-1c").strip()
            cc_email = self.mo_factory_entries[factory_code]['cc'].get("1.0", "end-1c").strip()
            search_date = self.mo_date_entries[factory_code].get().strip() if self.mo_date_entries[factory_code].get() else ""
            try:
                date_obj = datetime.datetime.strptime(search_date, "%Y-%m-%d")
                date_str = date_obj.strftime("%Y/%m/%d")
            except Exception:
                date_str = search_date
            if not to_email and not cc_email:
                messagebox.showerror("錯誤", "請至少填寫一個寄件人或副本")
                return
            
            original_content = self.search_mo_excess_email(factory_code, search_date)
            # 檢查是否為錯誤信息（以 <i> 開頭或包含 "未找到" 或 "搜尋郵件時發生錯誤"）
            is_error = False
            if not original_content:
                is_error = True
                error_msg = "搜尋郵件時發生未知錯誤"
            elif original_content.strip().startswith("<i>") or "未找到" in original_content or "搜尋郵件時發生錯誤" in original_content:
                is_error = True
                # 移除所有 HTML 標籤，保留純文本內容
                import re
                error_msg = original_content
                # 移除所有 HTML 標籤（多次處理確保移除乾淨）
                error_msg = re.sub(r'<[^>]+>', '', error_msg)
                error_msg = re.sub(r'&nbsp;', ' ', error_msg)  # 移除 &nbsp;
                error_msg = re.sub(r'&lt;', '<', error_msg)  # 處理 HTML 實體
                error_msg = re.sub(r'&gt;', '>', error_msg)
                error_msg = re.sub(r'&amp;', '&', error_msg)
                # 移除多餘的空白字符
                error_msg = re.sub(r'\s+', ' ', error_msg)
                error_msg = error_msg.strip()
                # 限制錯誤訊息長度，避免顯示過長內容
                if len(error_msg) > 500:
                    error_msg = error_msg[:500] + "...\n\n(訊息已截斷)"
            
            if is_error:
                # 使用 showinfo 並顯示完整錯誤信息（包括調試信息）
                messagebox.showinfo("未找到郵件", error_msg)
                return
            # 只取 body 內容
            original_content = self.extract_body_content(original_content)
            if not original_content:
                messagebox.showwarning("警告", "無法提取郵件內容")
                return
            today_str = datetime.datetime.now().strftime("%Y/%m/%d")
            subject = f"{factory_code} AUTO MO Excess on {today_str}"
            # 產生簽名檔
            account_prefix = self.email_account.split('@')[0]
            if '_' in account_prefix:
                signature_name = '_'.join([part.capitalize() for part in account_prefix.split('_')])
            else:
                signature_name = account_prefix.capitalize()
            signature = f"<br><br>Best Regards<br>{signature_name}"
            # 固定內文 + 簽名檔 + hr + 原始郵件內容
            body = f"Hi All:<br>此版無Cancelled工單{signature}<hr>{original_content}"
            result = self.send_email(to_email, subject, body, cc_email, is_html=True)
            if result:
                messagebox.showinfo("成功", "MO Excess 郵件發送成功！")
            else:
                messagebox.showerror("錯誤", "郵件發送失敗")
        except Exception as e:
            messagebox.showerror("錯誤", f"發送郵件時發生錯誤：{str(e)}\n\n{traceback.format_exc()}")

    def send_iso_status_no_cancel(self, factory_code):
        """發送 ISO Status（無 Cancelled）郵件，依 r1 版邏輯"""
        try:
            to_email = self.iso_factory_entries[factory_code]['to'].get("1.0", "end-1c").strip()
            cc_email = self.iso_factory_entries[factory_code]['cc'].get("1.0", "end-1c").strip()
            search_date = self.iso_date_entries[factory_code].get().strip() if self.iso_date_entries[factory_code].get() else ""
            try:
                date_obj = datetime.datetime.strptime(search_date, "%Y-%m-%d")
                date_str = date_obj.strftime("%Y/%m/%d")
            except Exception:
                date_str = search_date
            if not to_email and not cc_email:
                messagebox.showerror("錯誤", "請至少填寫一個寄件人或副本")
                return
            
            original_content = self.search_iso_status_email(factory_code, search_date)
            # 檢查是否為錯誤信息（以 <i> 開頭或包含 "未找到" 或 "搜尋郵件時發生錯誤"）
            is_error = False
            if not original_content:
                is_error = True
                error_msg = "搜尋郵件時發生未知錯誤"
            elif original_content.strip().startswith("<i>") or "未找到" in original_content or "搜尋郵件時發生錯誤" in original_content:
                is_error = True
                # 移除所有 HTML 標籤，保留純文本內容
                import re
                error_msg = original_content
                # 移除所有 HTML 標籤（多次處理確保移除乾淨）
                error_msg = re.sub(r'<[^>]+>', '', error_msg)
                error_msg = re.sub(r'&nbsp;', ' ', error_msg)  # 移除 &nbsp;
                error_msg = re.sub(r'&lt;', '<', error_msg)  # 處理 HTML 實體
                error_msg = re.sub(r'&gt;', '>', error_msg)
                error_msg = re.sub(r'&amp;', '&', error_msg)
                # 移除多餘的空白字符
                error_msg = re.sub(r'\s+', ' ', error_msg)
                error_msg = error_msg.strip()
                # 限制錯誤訊息長度，避免顯示過長內容
                if len(error_msg) > 500:
                    error_msg = error_msg[:500] + "...\n\n(訊息已截斷)"
            
            if is_error:
                # 使用 showinfo 並顯示完整錯誤信息（包括調試信息）
                messagebox.showinfo("未找到郵件", error_msg)
                return
            # 只取 body 內容
            original_content = self.extract_body_content(original_content)
            if not original_content:
                messagebox.showwarning("警告", "無法提取郵件內容")
                return
            today_str = datetime.datetime.now().strftime("%Y/%m/%d")
            subject = f"{factory_code} ISO Status on {today_str}"
            # 產生簽名檔
            account_prefix = self.email_account.split('@')[0]
            if '_' in account_prefix:
                signature_name = '_'.join([part.capitalize() for part in account_prefix.split('_')])
            else:
                signature_name = account_prefix.capitalize()
            signature = f"<br><br>Best Regards<br>{signature_name}"
            # 固定內文 + 簽名檔 + hr + 原始郵件內容
            body = f"Hi All:<br>此版無Cancelled ISO{signature}<hr>{original_content}"
            result = self.send_email(to_email, subject, body, cc_email, is_html=True)
            if result:
                messagebox.showinfo("成功", "ISO Status 郵件發送成功！")
            else:
                messagebox.showerror("錯誤", "郵件發送失敗")
        except Exception as e:
            messagebox.showerror("錯誤", f"發送郵件時發生錯誤：{str(e)}\n\n{traceback.format_exc()}")
    
    def validate_mds_format(self, factory_code):
        """驗證 MDS 格式（不顯示錯誤，僅用於即時驗證）"""
        import re
        mds_number = self.mds_entries[factory_code].get().strip()
        if mds_number:
            if re.match(r'^\d{4}-\d+$', mds_number):
                self.mds_entries[factory_code].config(style="Valid.TEntry")
            else:
                self.mds_entries[factory_code].config(style="Invalid.TEntry")
        return True
    
    def update_mds(self, factory_code):
        """更新 MDS 並開始檢查郵件（改進版）"""
        import re
        import logging
        import datetime
        
        mds_number = self.mds_entries[factory_code].get().strip()
        if not mds_number:
            messagebox.showwarning("警告", f"請輸入 {FACTORIES[factory_code]['name']} MDS Number")
            return
        if not re.match(r'^\d{4}-\d+$', mds_number):
            messagebox.showerror("錯誤", f"請輸入有效的 {FACTORIES[factory_code]['name']} MDS Number\n格式：YYWW-版本 (例如: 2453-2)")
            return
        
        # 檢查是否與現有值相同
        if self.mds_numbers.get(factory_code) == mds_number and self.check_status.get(factory_code):
            messagebox.showinfo("提示", f"{FACTORIES[factory_code]['name']} MDS 已是 {mds_number}，檢查中...")
            return
        
        # 只要 To 或 Cc 其中一個有填即可
        to_entry = self.stop_factory_entries[factory_code]['to'].get("1.0", "end-1c").strip()
        cc_entry = self.stop_factory_entries[factory_code]['cc'].get("1.0", "end-1c").strip()
        if not to_entry and not cc_entry:
            messagebox.showerror("錯誤", f"{FACTORIES[factory_code]['name']} 停工通知收件者 (To) 與副本 (Cc) 不能同時為空，無法進行 MDS 郵件檢查與發送！")
            return
        
        self.mds_numbers[factory_code] = mds_number
        self.check_status[factory_code] = True
        self.update_status_indicator(factory_code, "checking")
        self.mds_status_label.config(text=f"MDS 搜尋狀態：{FACTORIES[factory_code]['name']} MDS 更新為 {mds_number}，將立即檢查郵件。")
        logging.info(f"{FACTORIES[factory_code]['name']} MDS 更新為 {mds_number}，將立即檢查郵件。")
        self.root.update_idletasks()
        
        # 在背景執行檢查，避免阻塞 UI
        self.root.after(100, lambda: self._check_mds_async(factory_code, mds_number))
    
    def _check_mds_async(self, factory_code, mds_number):
        """異步檢查 MDS 郵件"""
        import logging
        try:
            with imaplib.IMAP4_SSL(IMAP_SERVER, IMAP_PORT) as mail:
                mail.login(self.email_account, self.password)
                mail.select("INBOX")
                self.process_factory_emails(mail, factory_code, mds_number)
        except imaplib.IMAP4.error as e:
            self.update_status_indicator(factory_code, "error")
            self.mds_status_label.config(text=f"MDS 搜尋狀態：IMAP 連線失敗：{e}")
            messagebox.showerror("錯誤", "IMAP 連線失敗，請檢查網路或帳號！")
        except Exception as e:
            self.update_status_indicator(factory_code, "error")
            self.mds_status_label.config(text=f"MDS 搜尋狀態：{FACTORIES[factory_code]['name']} 檢查失敗：{str(e)}")
            messagebox.showerror("錯誤", f"檢查郵件時發生錯誤：{str(e)}")
        finally:
            self.root.update_idletasks()
            self.start_auto_check()
    
    def update_status_indicator(self, factory_code, status):
        """更新狀態指示器顏色"""
        colors = {
            "idle": "#CCCCCC",      # 灰色 - 待機
            "checking": "#FFA500",  # 橙色 - 檢查中
            "active": "#00FF00",    # 綠色 - 運行中
            "error": "#FF0000",     # 紅色 - 錯誤
            "stopped": "#888888"    # 深灰 - 已停止
        }
        color = colors.get(status, "#CCCCCC")
        canvas = self.mds_status_indicators[factory_code]['canvas']
        indicator = self.mds_status_indicators[factory_code]['indicator']
        canvas.itemconfig(indicator, fill=color)
    
    def stop_mds_check(self, factory_code):
        """停止指定工廠的 MDS 檢查"""
        import logging
        self.check_status[factory_code] = False
        self.update_status_indicator(factory_code, "stopped")
        self.mds_status_label.config(text=f"MDS 搜尋狀態：{FACTORIES[factory_code]['name']} 檢查已停止")
        logging.info(f"{FACTORIES[factory_code]['name']} MDS 檢查已停止")
        self.root.update_idletasks()
        self.start_auto_check()  # 重新啟動自動檢查以更新狀態
    
    def stop_all_mds_check(self):
        """停止所有工廠的 MDS 檢查"""
        for factory_code in FACTORIES.keys():
            self.stop_mds_check(factory_code)
        messagebox.showinfo("成功", "已停止所有工廠的 MDS 檢查")
    
    def update_all_mds(self):
        """批量更新所有工廠的 MDS"""
        import re
        updated_count = 0
        errors = []
        
        for factory_code in FACTORIES.keys():
            mds_number = self.mds_entries[factory_code].get().strip()
            if mds_number:
                if re.match(r'^\d{4}-\d+$', mds_number):
                    to_entry = self.stop_factory_entries[factory_code]['to'].get("1.0", "end-1c").strip()
                    cc_entry = self.stop_factory_entries[factory_code]['cc'].get("1.0", "end-1c").strip()
                    if to_entry or cc_entry:
                        self.mds_numbers[factory_code] = mds_number
                        self.check_status[factory_code] = True
                        self.update_status_indicator(factory_code, "checking")
                        updated_count += 1
                        self.root.after(updated_count * 200, lambda fc=factory_code, mds=mds_number: self._check_mds_async(fc, mds))
                    else:
                        errors.append(f"{FACTORIES[factory_code]['name']}: 未設置收件者")
                else:
                    errors.append(f"{FACTORIES[factory_code]['name']}: MDS 格式錯誤")
        
        if updated_count > 0:
            messagebox.showinfo("成功", f"已更新 {updated_count} 個工廠的 MDS，開始檢查郵件")
        if errors:
            messagebox.showwarning("部分失敗", "\n".join(errors))
        self.start_auto_check()
    
    def manual_check_all(self):
        """手動立即檢查所有運行中的工廠"""
        import logging
        checked_count = 0
        for factory_code in FACTORIES.keys():
            if self.check_status.get(factory_code) and self.mds_numbers.get(factory_code):
                mds_number = self.mds_numbers[factory_code]
                checked_count += 1
                self.root.after(checked_count * 200, lambda fc=factory_code, mds=mds_number: self._check_mds_async(fc, mds))
        
        if checked_count > 0:
            messagebox.showinfo("提示", f"正在檢查 {checked_count} 個工廠的郵件...")
        else:
            messagebox.showwarning("提示", "沒有運行中的 MDS 檢查")
    
    def process_factory_emails(self, mail, factory_code, mds_number):
        """處理工廠郵件（參考 r1 的實現）"""
        import logging
        import datetime
        from email.parser import BytesParser
        from email.policy import default
        
        import datetime
        factory = FACTORIES[factory_code]
        factory_mds = f"{factory['mds_prefix']}{mds_number}"
        self.update_status_indicator(factory_code, "checking")
        self.mds_status_label.config(text=f"MDS 搜尋狀態：正在檢查 {factory['name']} (MDS: {factory_mds})")
        self.last_check_time[factory_code] = datetime.datetime.now()
        if hasattr(self, 'mds_last_check_labels') and factory_code in self.mds_last_check_labels:
            time_str = self.last_check_time[factory_code].strftime("%H:%M:%S")
            self.mds_last_check_labels[factory_code].config(text=f"上次: {time_str}")
        self.root.update_idletasks()  # 強制更新 GUI
        logging.info(f"開始檢查 {factory['name']} 的郵件，MDS: {factory_mds}")
        search_criteria = f'Subject "Org:{factory_code} MDS: {factory_mds} Run APS Phase2 Complete."'
        try:
            status, messages = mail.search(None, search_criteria)
            if status == 'OK':
                if messages[0]:
                    email_ids = messages[0].split()
                    logging.info(f"找到 {len(email_ids)} 封符合條件的郵件 for {factory['name']}")
                    self.mds_status_label.config(text=f"MDS 搜尋狀態：{factory['name']} 找到 {len(email_ids)} 封郵件")
                    self.root.update_idletasks()
                    for email_id in email_ids:
                        status, msg_data = mail.fetch(email_id, '(RFC822)')
                        if status == 'OK':
                            for response_part in msg_data:
                                if isinstance(response_part, tuple):
                                    system_current_datetime = datetime.datetime.now()
                                    current_date_mmdd = system_current_datetime.strftime('%m/%d')
                                    msg_obj = BytesParser(policy=default).parsebytes(response_part[1])
                                    content_from_email = msg_obj.get_body(preferencelist=('plain')).get_content()
                                    if factory_code == "GMV":
                                        subject = f"Đã Hoàn Thành Tác Nghiệp ({current_date_mmdd}) APS Xưởng Việt Nam & 復工通知"
                                        body = (
                                            "Dear All:\n"
                                            "        Có Thể Làm Việc Trở Lại~ \n"
                                            "        可以復工了~~\n\n"
                                            "Hoàn Thành Tác Nghiệp APS Xưởng Việt Nam!!  \n"
                                            f"{factory['name']} {current_date_mmdd} APS 執行完畢!!\n"
                                            "========================\n"
                                            f"{content_from_email.strip()}\n"
                                            "========================"
                                            f"{self.get_email_signature(is_html=False)}"
                                        )
                                    else:
                                        subject = f"{factory['name']} APS {current_date_mmdd} 已經執行完畢 & 復工通知"
                                        body = (
                                            f"Dear All:\n可以復工了~~\n"
                                            f"{factory['name']} {current_date_mmdd} APS 執行完畢!!\n"
                                            "========================\n"
                                            f"{content_from_email.strip()}\n"
                                            "========================"
                                            f"{self.get_email_signature(is_html=False)}"
                                        )
                                    to_emails_str = self.stop_factory_entries[factory_code]['to'].get("1.0", "end-1c").strip()
                                    cc_emails_str = self.stop_factory_entries[factory_code]['cc'].get("1.0", "end-1c").strip()
                                    try:
                                        if to_emails_str and self.send_email(to_emails_str, subject, body, cc_emails_str):
                                            mail.store(email_id, '+FLAGS', '\\Seen')
                                            self.check_status[factory_code] = False
                                            self.update_status_indicator(factory_code, "active")
                                            self.mds_status_label.config(text=f"MDS 搜尋狀態：{factory['name']} 復工通知已發送，停止檢查")
                                            logging.info(f"已發送 {factory['name']} 復工通知，停止檢查 {factory_code}")
                                            messagebox.showinfo("成功", f"{factory['name']} 復工通知已發送！")
                                        else:
                                            self.mds_status_label.config(text=f"MDS 搜尋狀態：{factory['name']} 復工通知發送失敗 (無收件者或郵件發送函數返回 False)")
                                            logging.warning(f"發送 {factory['name']} 復工通知失敗，繼續檢查")
                                    except Exception as send_err:
                                        self.mds_status_label.config(text=f"MDS 搜尋狀態：{factory['name']} 復工通知發送失敗：{send_err}")
                                        logging.error(f"發送 {factory['name']} 復工通知時發生錯誤：{send_err}")
                                    self.root.update_idletasks()
                        else:
                            logging.error(f"無法取得郵件內容 ID: {email_id}, 狀態: {status}")
                else:
                    self.mds_status_label.config(text=f"MDS 搜尋狀態：{factory['name']} 無符合條件的未讀郵件")
                    logging.info(f"{factory['name']} 無符合條件的未讀郵件")
                    self.root.update_idletasks()
            else:
                self.mds_status_label.config(text=f"MDS 搜尋狀態：{factory['name']} 搜尋失敗")
                logging.error(f"搜尋 {factory['name']} 郵件失敗，狀態：{status}")
                self.root.update_idletasks()
        except Exception as e:
            self.mds_status_label.config(text=f"MDS 搜尋狀態：{factory['name']} 搜尋或處理失敗：{str(e)}")
            logging.error(f"處理 {factory['name']} 郵件失敗：{e}")
            self.root.update_idletasks()
    
    def start_auto_check(self):
        """開始自動檢查郵件（參考 r1 的實現）"""
        import logging
        import re
        # 如果已經有排程任務，先取消它以避免重複排程
        if hasattr(self, '_after_id'):
            self.root.after_cancel(self._after_id)
            del self._after_id
        # 檢查是否還有任何工廠需要自動檢查
        if not any(self.check_status.values()):
            self.mds_status_label.config(text="MDS 搜尋狀態：所有工廠自動檢查已停止。")
            logging.info("所有 MDS 自動檢查已停止，不重新啟動。")
            return
        try:
            with imaplib.IMAP4_SSL(IMAP_SERVER, IMAP_PORT) as mail:
                mail.login(self.email_account, self.password)
                mail.select("INBOX")
                for factory_code in FACTORIES.keys():
                    if self.check_status[factory_code]:
                        mds_number = self.mds_entries[factory_code].get().strip()
                        if mds_number and re.match(r'^\d{4}-\d+$', mds_number):
                            self.process_factory_emails(mail, factory_code, mds_number)
                        else:
                            logging.warning(f"{FACTORIES[factory_code]['name']} MDS 號碼無效或為空，跳過檢查。")
                            self.mds_status_label.config(text=f"MDS 搜尋狀態：{FACTORIES[factory_code]['name']} MDS 號碼無效，跳過。")
                            self.root.update_idletasks()
        except imaplib.IMAP4.error as e:
            self.mds_status_label.config(text="MDS 搜尋狀態：IMAP 連線失敗。請檢查網路或帳號。")
            logging.error(f"IMAP 連線失敗：{e}")
        # 使用設定的檢查間隔自動循環
        interval = getattr(self, 'check_interval', 300000)
        self._after_id = self.root.after(interval, self.start_auto_check)
    
    def mds_name_validate(self, e, l): return True

    # 4. 報表處理 (v33 Core)
    def read_main_file_deep_scan(self, file_path):
        self.log(f"讀取主檔: {os.path.basename(file_path)}")
        raw_df = None
        try:
            dfs = pd.read_html(file_path)
            if dfs: 
                valid_dfs = [d for d in dfs if d.shape[0] > 0 and d.shape[1] > 2]
                if valid_dfs: raw_df = pd.concat(valid_dfs, ignore_index=True)
        except: pass
        if raw_df is None:
            try: raw_df = pd.read_excel(file_path, header=None)
            except: pass
        if raw_df is None:
            try: raw_df = pd.read_csv(file_path, sep='\t', header=None, on_bad_lines='skip')
            except: raise ValueError("無法讀取主檔")

        header_row_idx = -1
        col_map_idx = {}
        for i in range(min(50, len(raw_df))):
            row_str = " ".join([str(x) for x in raw_df.iloc[i].values]).lower()
            if 'part' in row_str and 'description' in row_str:
                header_row_idx = i
                for col_idx, val in enumerate(raw_df.iloc[i].values):
                    v = str(val).strip()
                    v_low = v.lower()
                    if v == 'Part': col_map_idx['Part'] = col_idx
                    elif v == 'Description': col_map_idx['Description'] = col_idx
                    elif v == 'P_Qty' or v == 'Qty': col_map_idx['P_Qty'] = col_idx
                    elif v_low == 't-need': col_map_idx['T-Need'] = col_idx
                    elif v_low == 'reference': col_map_idx['Reference'] = col_idx
                    elif v_low == 'assembly': col_map_idx['Assembly'] = col_idx
                    elif v_low == 'assem description': col_map_idx['Assem Description'] = col_idx
                    elif v_low == 'model': col_map_idx['Model'] = col_idx
                    elif 'locator' in v_low: col_map_idx['Subinv Locator'] = col_idx
                break
        
        if header_row_idx == -1:
            col_map_idx = {'Part':0, 'Description':1, 'T-Need':2, 'P_Qty':3, 'Reference':4, 'Assembly':5, 'Assem Description':6, 'Model':7, 'Subinv Locator':8}
            start_data_idx = 0
        else:
            start_data_idx = header_row_idx + 1

        valid_data = []
        p_idx = col_map_idx.get('Part', 0)
        for i in range(start_data_idx, len(raw_df)):
            row = raw_df.iloc[i]
            part_val = str(row[p_idx]).strip()
            if not part_val or part_val.lower() == 'nan' or part_val == 'Part': continue
            valid_data.append(row)

        return valid_data, col_map_idx

    def get_excess_data(self, excess_path):
        excess_db = {}
        try:
            df = pd.read_excel(excess_path, sheet_name='GMH', header=None)
            start_idx = 0
            for i in range(min(20, len(df))):
                if len(str(df.iloc[i, 0])) > 5 and "Item" not in str(df.iloc[i, 0]): start_idx = i; break
            for i in range(start_idx, len(df)):
                row = df.iloc[i]
                if len(row) > 23:
                    key = clean_key(row[0])
                    if key:
                        desc = str(row[2]).strip() if len(row) > 2 else ""
                        if key not in excess_db: excess_db[key] = {'tw_on': 0, 'tw_in': 0, 'vn_in': 0, 'desc': desc}
                        excess_db[key]['tw_on'] = safe_float(row[3])
                        excess_db[key]['tw_in'] = safe_float(row[23])
                        if desc and not excess_db[key]['desc']: excess_db[key]['desc'] = desc
        except: pass
        try:
            df = pd.read_excel(excess_path, sheet_name='GMV', header=None)
            start_idx = 0
            for i in range(min(20, len(df))):
                if len(str(df.iloc[i, 0])) > 5 and "Item" not in str(df.iloc[i, 0]): start_idx = i; break
            for i in range(start_idx, len(df)):
                row = df.iloc[i]
                if len(row) > 23:
                    key = clean_key(row[0])
                    if key:
                        if key not in excess_db: excess_db[key] = {'tw_on': 0, 'tw_in': 0, 'vn_in': 0, 'desc': ''}
                        excess_db[key]['vn_in'] = safe_float(row[23])
        except: pass
        return excess_db

    def get_price_data(self, inv_path):
        price_db = {}
        try:
            df = pd.read_excel(inv_path, sheet_name='INV', header=None)
            start_idx = 0
            for i in range(min(20, len(df))):
                val = str(df.iloc[i, 8])
                if len(val) > 5 and "Item" not in val: start_idx = i; break
            
            for i in range(start_idx, len(df)):
                row = df.iloc[i]
                if len(row) > 14:
                    key = clean_key(row[8]) 
                    if key and key not in price_db: 
                        price_db[key] = {'price': safe_float(row[14]), 'desc': str(row[9]).strip() if len(row)>9 else ""}
        except: pass
        return price_db

    def process_report_final(self):
        main_path = self.path_main_entry.get().strip()
        excess_path = self.path_excess_entry.get().strip()
        inv_path = self.path_inv_entry.get().strip()
        mds_val = self.process_mds_entry.get().strip() if hasattr(self, "process_mds_entry") else ""

        if not all([main_path, excess_path, inv_path]):
            messagebox.showerror("錯誤", "請選擇所有檔案")
            return
        # MDS 必填且格式需符合 YYWW-版本（如 2550-2）
        if not mds_val:
            messagebox.showerror("錯誤", "請填寫 MDS Name (格式: YYWW-版本，例如 2550-2)")
            return
        if not re.match(r'^\d{4}-\d$', mds_val):
            messagebox.showerror("錯誤", f"MDS Name 格式不符: {mds_val}\n請使用 YYWW-版本，例如 2550-2")
            return

        self.log_text.delete(1.0, tk.END)
        self.log("=== 開始執行 ===")

        try:
            excess_db = self.get_excess_data(excess_path)
            price_db = self.get_price_data(inv_path)
            d_main_rows, col_map = self.read_main_file_deep_scan(main_path)
            
            d_main_rows.sort(key=lambda row: clean_key(row[col_map.get('Part', 0)]))

            final_rows = []
            current_item = None
            current_desc = ""
            group_qty_sum = 0
            group_rows_buffer = []
            grand_total_qty = 0
            grand_total_cost = 0.0

            green_fill = PatternFill(start_color="92D050", end_color="92D050", fill_type="solid")
            yellow_fill = PatternFill(start_color="FFFF00", end_color="FFFF00", fill_type="solid")
            header_fill = PatternFill(start_color="FFFF00", end_color="FFFF00", fill_type="solid")
            header_font = Font(name='Calibri', bold=True, color="FF0000")
            bold_font = Font(name='Calibri', bold=True)
            normal_font = Font(name='Calibri')
            thin_border = Side(border_style="thin", color="000000")
            full_border = Border(left=thin_border, right=thin_border, top=thin_border, bottom=thin_border)

            idx_desc_src = col_map.get('Description', -1)

            for row in d_main_rows:
                item_key = clean_key(row[col_map.get('Part', 0)])
                qty = safe_float(row[col_map.get('P_Qty', 3)])
                
                row_desc = ""
                if idx_desc_src != -1 and idx_desc_src < len(row):
                    row_desc = str(row[idx_desc_src]).strip()
                if not row_desc or row_desc.lower() == 'nan':
                    if price_db.get(item_key, {}).get('desc'): row_desc = price_db[item_key]['desc']
                    elif excess_db.get(item_key, {}).get('desc'): row_desc = excess_db[item_key]['desc']

                if current_item is not None and item_key != current_item:
                    for r in group_rows_buffer: final_rows.append({"type": "data", "data": r})
                    curr_pri = price_db.get(current_item, {'price': 0})
                    curr_exc = excess_db.get(current_item, {'tw_on': 0, 'tw_in': 0, 'vn_in': 0})
                    s_price = curr_pri['price']
                    s_cost = group_qty_sum * s_price
                    grand_total_qty += group_qty_sum
                    grand_total_cost += s_cost

                    total_row = [None] * len(STANDARD_HEADERS)
                    total_row[0] = current_item
                    total_row[1] = current_desc
                    total_row[2] = "合計"
                    total_row[3] = group_qty_sum
                    total_row[4] = curr_exc['tw_on']
                    total_row[5] = curr_exc['tw_in']
                    total_row[6] = curr_exc['vn_in']
                    total_row[7] = s_price
                    total_row[8] = s_cost
                    final_rows.append({"type": "subtotal", "data": total_row})
                    group_qty_sum = 0
                    group_rows_buffer = []
                    current_desc = ""

                if item_key != current_item:
                    current_item = item_key
                    current_desc = row_desc
                elif not current_desc and row_desc:
                    current_desc = row_desc

                group_qty_sum += qty
                
                new_row = [None] * len(STANDARD_HEADERS)
                for idx, h_name in enumerate(STANDARD_HEADERS):
                    if idx not in [4, 5, 6, 7, 8]:
                        src_idx = col_map.get(h_name, -1)
                        val = ""
                        if src_idx != -1 and src_idx < len(row): val = row[src_idx]
                        if h_name == 'Description' and (pd.isna(val) or str(val).strip() == ""): val = row_desc
                        new_row[idx] = val
                    else: new_row[idx] = ""
                group_rows_buffer.append(new_row)

            if group_rows_buffer:
                for r in group_rows_buffer: final_rows.append({"type": "data", "data": r})
                curr_pri = price_db.get(current_item, {'price': 0})
                curr_exc = excess_db.get(current_item, {'tw_on': 0, 'tw_in': 0, 'vn_in': 0})
                s_price = curr_pri['price']
                s_cost = group_qty_sum * s_price
                grand_total_qty += group_qty_sum
                grand_total_cost += s_cost

                total_row = [None] * len(STANDARD_HEADERS)
                total_row[0] = current_item
                total_row[1] = current_desc
                total_row[2] = "合計"
                total_row[3] = group_qty_sum
                total_row[4] = curr_exc['tw_on']
                total_row[5] = curr_exc['tw_in']
                total_row[6] = curr_exc['vn_in']
                total_row[7] = s_price
                total_row[8] = s_cost
                final_rows.append({"type": "subtotal", "data": total_row})

            grand_row = [None] * len(STANDARD_HEADERS)
            grand_row[2] = "總計"
            grand_row[3] = grand_total_qty
            grand_row[8] = grand_total_cost
            final_rows.append({"type": "grand_total", "data": grand_row})

            self.log("寫入 Excel...")
            new_wb = openpyxl.Workbook()
            new_ws = new_wb.active
            new_ws.title = "GMV"
            new_ws.append(STANDARD_HEADERS)
            
            for cell in new_ws[1]:
                cell.border = full_border
                cell.fill = header_fill
                cell.font = header_font

            new_ws.freeze_panes = 'A2'
            new_ws.sheet_properties.outlinePr.summaryBelow = True

            r_idx = 2
            for item in final_rows:
                row_data = item["data"]
                row_type = item["type"]
                new_ws.append(row_data)
                row_cells = new_ws[r_idx]
                
                if row_type == "data":
                    new_ws.row_dimensions[r_idx].outline_level = 2
                    new_ws.row_dimensions[r_idx].hidden = True
                    for c in row_cells: 
                        c.border = full_border
                        c.font = normal_font
                elif row_type == "subtotal":
                    new_ws.row_dimensions[r_idx].outline_level = 1
                    new_ws.row_dimensions[r_idx].collapsed = False
                    for c in row_cells:
                        c.fill = green_fill
                        c.font = bold_font
                        c.border = full_border
                elif row_type == "grand_total":
                    new_ws.row_dimensions[r_idx].outline_level = 0
                    for c in row_cells:
                        c.fill = yellow_fill
                        c.font = bold_font
                        c.border = full_border

                if 4 <= len(row_data): new_ws.cell(row=r_idx, column=4).number_format = '#,##0'
                for c in [5, 6, 7]:
                    if c <= len(row_data): new_ws.cell(row=r_idx, column=c).number_format = '#,##0'
                # Price 欄位直接沿用原 INV 的數值精度，不再強制兩位小數
                if 8 <= len(row_data): new_ws.cell(row=r_idx, column=8).number_format = 'General'
                if 9 <= len(row_data): new_ws.cell(row=r_idx, column=9).number_format = '"$NT$"#,##0.00'
                r_idx += 1

            default_name = os.path.splitext(os.path.basename(main_path))[0] + "_Processed.xlsx"
            try:
                mds_val = self.process_mds_entry.get().strip() if hasattr(self, "process_mds_entry") else ""
                yy = datetime.datetime.now().strftime("%y")
                mmdd = datetime.datetime.now().strftime("%m%d")
                m = re.match(r'^(\d{2})(\d{2})-(\d)$', mds_val)
                if m:
                    week = m.group(2)
                    sub = m.group(3)
                    default_name = f"WW{week}-{sub} GMH Excess As GMV Supply {yy}-{mmdd}.xlsx"
            except Exception:
                pass
            save_path = filedialog.asksaveasfilename(defaultextension=".xlsx", initialfile=default_name)
            if save_path:
                new_wb.save(save_path)
                self.log(f"✅ 成功！已儲存於: {save_path}")
                messagebox.showinfo("成功", "處理完成")
            else:
                self.log("❌ 使用者取消儲存")

        except Exception:
            err = traceback.format_exc()
            self.log("❌ 發生錯誤")
            messagebox.showerror("錯誤", f"處理失敗：\n{err}")

if __name__ == "__main__":
    try:
        # 優化啟動速度：先顯示啟動畫面
        splash = tk.Tk()
        splash.title("啟動中...")
        splash.overrideredirect(True)  # 移除標題欄
        
        # 居中顯示啟動畫面
        screen_width = splash.winfo_screenwidth()
        screen_height = splash.winfo_screenheight()
        splash_width = 350
        splash_height = 180
        x = (screen_width - splash_width) // 2
        y = (screen_height - splash_height) // 2
        splash.geometry(f"{splash_width}x{splash_height}+{x}+{y}")
        
        # 啟動畫面內容
        splash.configure(bg='#2C3E50')
        label = tk.Label(splash, text="APS郵件工具", font=("Arial", 18, "bold"), 
                         fg='white', bg='#2C3E50')
        label.pack(pady=25)
        status_label = tk.Label(splash, text="正在載入模組...", font=("Arial", 10), 
                                fg='#ECF0F1', bg='#2C3E50')
        status_label.pack(pady=5)
        
        # 進度條
        progress_frame = tk.Frame(splash, bg='#2C3E50')
        progress_frame.pack(pady=10, padx=30, fill=tk.X)
        progress_bar = tk.Canvas(progress_frame, width=290, height=20, bg='#34495E', highlightthickness=0)
        progress_bar.pack()
        progress_fill = progress_bar.create_rectangle(0, 0, 0, 20, fill='#1ABC9C', outline='')
    except Exception as e:
        # 如果創建啟動畫面失敗，直接創建主窗口
        try:
            root = tk.Tk()
            root.withdraw()
            messagebox.showerror("啟動錯誤", f"無法創建啟動畫面：{str(e)}\n\n嘗試直接啟動主窗口...")
            root.destroy()
            # 直接創建主窗口
            root = tk.Tk()
            login_window = LoginWindow(root)
            root.mainloop()
        except Exception as e2:
            # 如果連主窗口都無法創建，顯示錯誤
            error_root = tk.Tk()
            error_root.withdraw()
            messagebox.showerror("啟動錯誤", f"無法啟動程式：{str(e2)}\n\n原始錯誤：{str(e)}\n\n{traceback.format_exc()}")
            error_root.destroy()
            sys.exit(0)
    
    # 線程安全的進度更新函數
    def update_progress(percent, text=""):
        """更新進度條（線程安全）"""
        def _update():
            width = int(290 * percent / 100)
            progress_bar.coords(progress_fill, 0, 0, width, 20)
            if text:
                status_label.config(text=text)
            splash.update_idletasks()
        
        # 使用 after 確保在主線程中執行
        splash.after(0, _update)
    
    # 立即更新畫面顯示
    splash.update_idletasks()
    splash.update()
    update_progress(10, "正在載入模組...")
    splash.update_idletasks()
    splash.update()
    
    # 在背景執行緒中初始化（不阻塞UI）
    init_complete = threading.Event()
    init_error = [None]  # 使用列表以便在閉包中修改
    
    def init_app():
        try:
            update_progress(30, "正在初始化介面...")
            time.sleep(0.05)
            
            update_progress(60, "正在準備登入視窗...")
            time.sleep(0.05)
            
            update_progress(90, "啟動完成...")
            time.sleep(0.1)
            
            update_progress(100, "完成")
            init_complete.set()
        except Exception as e:
            init_error[0] = e
            init_complete.set()
    
    # 啟動背景初始化
    init_thread = threading.Thread(target=init_app, daemon=True)
    init_thread.start()
    
    # 在主線程中處理事件循環，同時等待初始化完成
    def check_init():
        if init_complete.is_set():
            if init_error[0]:
                # 有錯誤，顯示錯誤訊息
                splash.destroy()
                root = tk.Tk()
                root.withdraw()
                messagebox.showerror("啟動錯誤", f"程式啟動失敗：{init_error[0]}\n\n請檢查是否已安裝所有必要的套件。")
                root.destroy()
            else:
                # 成功，關閉啟動畫面並打開主窗口
                splash.after(100, close_splash)
        else:
            splash.after(50, check_init)
    
    def close_splash():
        try:
            splash.destroy()
        except:
            pass
        try:
            root = tk.Tk()
            login_window = LoginWindow(root)
            root.mainloop()
        except Exception as e:
            # 如果創建主窗口失敗，顯示錯誤訊息
            error_root = tk.Tk()
            error_root.withdraw()
            messagebox.showerror("啟動錯誤", f"無法創建主窗口：{str(e)}\n\n{traceback.format_exc()}")
            error_root.destroy()
    
    # 開始檢查初始化狀態
    check_init()
    
    # 保持啟動畫面運行直到初始化完成
    try:
        splash.mainloop()
    except Exception as e:
        # 如果啟動畫面出錯，嘗試顯示錯誤訊息
        try:
            error_root = tk.Tk()
            error_root.withdraw()
            messagebox.showerror("啟動錯誤", f"啟動畫面出錯：{str(e)}\n\n{traceback.format_exc()}")
            error_root.destroy()
        except:
            # 如果連錯誤訊息都無法顯示，至少打印到控制台
            print(f"啟動錯誤：{str(e)}")
            print(traceback.format_exc())