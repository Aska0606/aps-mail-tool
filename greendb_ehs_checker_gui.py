import os
import re
import time
import json
import shutil
import tempfile
import zipfile
import subprocess
import urllib.request
import threading
import smtplib
import ssl
from pathlib import Path
from datetime import datetime
from email.mime.text import MIMEText
from email.mime.multipart import MIMEMultipart

import pandas as pd
from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.common.keys import Keys
from selenium.webdriver.chrome.service import Service as ChromeService
from selenium.webdriver.chrome.options import Options as ChromeOptions
from selenium.webdriver.edge.service import Service as EdgeService
from selenium.webdriver.edge.options import Options as EdgeOptions
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from selenium.common.exceptions import TimeoutException

import tkinter as tk
from tkinter import ttk, filedialog, messagebox, scrolledtext

# PIL 圖片處理（可選）
try:
    from PIL import Image, ImageTk
    PIL_AVAILABLE = True
except ImportError:
    PIL_AVAILABLE = False

# Google Sheet 相關導入（可選）
try:
    import gspread
    from oauth2client.service_account import ServiceAccountCredentials
    GSHEET_AVAILABLE = True
except ImportError:
    GSHEET_AVAILABLE = False

# webdriver-manager 相關導入（可選，用於自動下載 EdgeDriver）
try:
    from webdriver_manager.microsoft import EdgeChromiumDriverManager
    EDGE_DRIVER_MANAGER_AVAILABLE = True
except ImportError:
    EDGE_DRIVER_MANAGER_AVAILABLE = False

# === 基本設定 ===
login_url = "https://greendb.gemteks.com/index.do"

# Google Sheet ID（寫死）
GOOGLE_SHEET_ID = "12eCKGcBzyEHJf5ClP7P_hvJZmhrHu3b-UeLbY0vZ5M0"

# SMTP 郵件設定
SMTP_SERVER = 'smtp.gmail.com'
SMTP_PORT = 465

# XPath（依您提供）
xpath_user = "/html/body/div[1]/form/table/tbody/tr/td/div/table[2]/tbody/tr/td/table/tbody/tr/td/table[2]/tbody/tr[1]/td[2]/input"
xpath_pass = "/html/body/div[1]/form/table/tbody/tr/td/div/table[2]/tbody/tr/td/table/tbody/tr/td/table[2]/tbody/tr[2]/td[2]/input"
xpath_part_input1 = "/html/body/div[1]/table[1]/tbody/tr[2]/td/div/form/input[3]"
xpath_part_input2 = "/html/body/div[1]/table[1]/tbody/tr[2]/td/div/form/input[4]"
# 查詢按鈕的 XPath（input[4] 就是查詢按鈕）
xpath_search_btn = "/html/body/div/table[1]/tbody/tr[2]/td/div/form/input[4]"

row_xpath = "//*[@id='row']/tbody/tr"
status_cell_idx = 14  # td[14]
detail_link_idx = 17  # td[17]/a
supplier_idx = 18     # td[18]

contact1_xpath = "/html/body/div[1]/form[1]/table/tbody/tr[12]/td[2]"
contact2_xpath = "/html/body/div[1]/form[1]/table/tbody/tr[13]/td[2]"
contact3_xpath = "/html/body/div[1]/form[1]/table/tbody/tr[16]/td[2]"
# 詳情頁面的供應商名稱 XPath
supplier_detail_xpath = "/html/body/div[1]/form[1]/table/tbody/tr[2]/td[2]"
# EHS Detail 頁面的連結（td[9]/a）
ehs_detail_link_idx = 9  # td[9]/a
# EHS Detail 頁面的廠商填寫者和業務 email XPath
vendor_filler_email_xpath = "/html/body/div[1]/form[1]/table/tbody/tr[1]/td/table/tbody/tr[17]/td[2]"
vendor_sales_email_xpath = "/html/body/div[1]/form[1]/table/tbody/tr[1]/td/table/tbody/tr[18]/td[2]"
# EHS Detail 頁面的供應商名稱檢查 XPath
ehs_detail_supplier_xpath1 = "/html/body/div/form[1]/table/tbody/tr[1]/td/table/tbody/tr[1]/td[2]"
ehs_detail_supplier_xpath2 = "/html/body/div/form[1]/table/tbody/tr[2]/td[2]"

# 桌面路徑
DESKTOP_PATH = os.path.join(os.path.expanduser("~"), "Desktop")

def find_latest_log_file():
    """查找桌面上最新的 greendb_ehs_log 檔案，用於確定資料庫路徑"""
    try:
        log_files = []
        for file in os.listdir(DESKTOP_PATH):
            if file.startswith("greendb_ehs_log_") and file.endswith(".txt"):
                file_path = os.path.join(DESKTOP_PATH, file)
                # 獲取檔案修改時間
                mtime = os.path.getmtime(file_path)
                log_files.append((file_path, mtime, file))
        
        if log_files:
            # 按修改時間排序，最新的在前
            log_files.sort(key=lambda x: x[1], reverse=True)
            latest_log = log_files[0][0]
            return latest_log
    except:
        pass
    return None

def get_database_path():
    """根據最新的日誌檔案確定資料庫路徑"""
    # 日誌檔案統一存放在桌面，資料庫也統一存放在桌面
    # 優先查找桌面上是否有資料庫檔案
    default_db = os.path.join(DESKTOP_PATH, "greendb_ehs_database.json")
    if os.path.exists(default_db):
        return default_db
    
    # 如果桌面上沒有，檢查是否有其他位置的資料庫檔案（根據最新的日誌檔案）
    latest_log = find_latest_log_file()
    if latest_log:
        log_dir = os.path.dirname(latest_log)
        # 如果日誌檔案不在桌面，檢查該目錄下是否有資料庫檔案
        if log_dir != DESKTOP_PATH:
            db_path = os.path.join(log_dir, "greendb_ehs_database.json")
            if os.path.exists(db_path):
                return db_path
    
    # 預設使用桌面上的路徑
    return default_db

# 資料庫檔案路徑（動態確定，在程式啟動時初始化）
DB_FILE = get_database_path()


# === WebDriver 自動更新功能 ===
def get_chrome_version():
    """獲取當前 Chrome 瀏覽器完整版本號"""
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
    ]
    
    for chrome_path in chrome_paths:
        try:
            if os.path.exists(chrome_path):
                result = subprocess.run(
                    [chrome_path, "--version"],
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
    
    return None


def download_chromedriver_for_testing(chrome_major_version, progress_callback=None):
    """從 Chrome for Testing API 下載匹配的 ChromeDriver"""
    try:
        if progress_callback:
            progress_callback("正在查找匹配的 ChromeDriver 版本...")
        
        driver_version = None
        
        if chrome_major_version:
            try:
                if progress_callback:
                    progress_callback(f"正在查詢 Chrome {chrome_major_version} 的匹配版本...")
                known_versions_url = "https://googlechromelabs.github.io/chrome-for-testing/known-good-versions-with-downloads.json"
                with urllib.request.urlopen(known_versions_url, timeout=30) as kv_response:
                    kv_data = json.loads(kv_response.read().decode())
                    versions = kv_data.get('versions', [])
                    
                    matching_versions = []
                    for v in reversed(versions):
                        version_str = v.get('version', '')
                        if version_str and version_str.split('.')[0] == str(chrome_major_version):
                            downloads = v.get('downloads', {})
                            chromedriver = downloads.get('chromedriver', [])
                            if chromedriver:
                                for item in chromedriver:
                                    if item.get('platform') == 'win64':
                                        matching_versions.append(version_str)
                                        break
                    
                    if matching_versions:
                        driver_version = matching_versions[0]
                        if progress_callback:
                            progress_callback(f"找到匹配版本: {driver_version}")
            except Exception as e:
                if progress_callback:
                    progress_callback(f"查詢版本時發生錯誤: {str(e)[:50]}")
        
        if not driver_version:
            try:
                if progress_callback:
                    progress_callback("查詢最新穩定版本...")
                version_url = "https://googlechromelabs.github.io/chrome-for-testing/LatestVersions.json"
                with urllib.request.urlopen(version_url, timeout=15) as response:
                    data = json.loads(response.read().decode())
                    stable_version = data.get('channels', {}).get('Stable', {}).get('version', '')
                    if stable_version:
                        stable_major = stable_version.split('.')[0]
                        if stable_major == str(chrome_major_version):
                            driver_version = stable_version
                            if progress_callback:
                                progress_callback(f"使用穩定版本: {driver_version}")
            except:
                pass
        
        if not driver_version:
            if progress_callback:
                progress_callback("無法找到可用的 ChromeDriver 版本")
            return None
        
        download_url = f"https://storage.googleapis.com/chrome-for-testing-public/{driver_version}/win64/chromedriver-win64.zip"
        
        if progress_callback:
            progress_callback(f"正在下載 ChromeDriver {driver_version}...")
        
        temp_dir = tempfile.mkdtemp()
        zip_path = os.path.join(temp_dir, "chromedriver.zip")
        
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
        
        driver_path = None
        for root, dirs, files in os.walk(temp_dir):
            if 'chromedriver.exe' in files:
                driver_path = os.path.join(root, 'chromedriver.exe')
                break
        
        if driver_path and os.path.exists(driver_path):
            if progress_callback:
                progress_callback("正在安裝 ChromeDriver...")
            wdm_dir = os.path.join(os.path.expanduser("~"), ".wdm", "drivers", "chromedriver", driver_version, "win64")
            os.makedirs(wdm_dir, exist_ok=True)
            final_path = os.path.join(wdm_dir, "chromedriver.exe")
            if os.path.exists(final_path):
                try:
                    os.remove(final_path)
                except:
                    pass
            shutil.move(driver_path, final_path)
            
            if progress_callback:
                progress_callback("ChromeDriver 安裝完成！")
            return final_path
        
    except Exception as e:
        if progress_callback:
            progress_callback(f"發生錯誤: {str(e)[:50]}")
    return None


def get_edge_version():
    """獲取 Edge 瀏覽器版本號（參考 APS郵件工具v05.py）"""
    try:
        import winreg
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
                result = subprocess.run(
                    [edge_path, "--version"],
                    capture_output=True,
                    text=True,
                    timeout=10,
                    creationflags=subprocess.CREATE_NO_WINDOW if hasattr(subprocess, 'CREATE_NO_WINDOW') else 0
                )
                if result.returncode == 0:
                    version_match = re.search(r'(\d+)\.', result.stdout)
                    if version_match:
                        return version_match.group(1)
        except:
            pass
    except:
        pass
    return None


def download_edgedriver_for_testing(edge_major_version, progress_callback=None):
    """從 Microsoft EdgeDriver 官方下載匹配的 EdgeDriver（參考 APS郵件工具v05.py）"""
    try:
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
        
        driver_version = None
        if edge_major_version:
            try:
                if progress_callback:
                    progress_callback(f"正在查詢 Edge {edge_major_version} 的匹配版本...")
                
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
                    driver_version = f"{edge_major_version}.0.0.0"
                
                if progress_callback:
                    progress_callback(f"找到版本: {driver_version}")
                
                download_urls = [
                    f"https://msedgedriver.azureedge.net/{driver_version}/edgedriver_win64.zip",
                    f"https://msedgedriver.azureedge.net/{driver_version}/edgedriver_win32.zip",
                ]
                
                for download_url in download_urls:
                    try:
                        if progress_callback:
                            progress_callback(f"正在下載 EdgeDriver {driver_version}...")
                        
                        temp_dir = tempfile.mkdtemp()
                        zip_path = os.path.join(temp_dir, "edgedriver.zip")
                        
                        urllib.request.urlretrieve(download_url, zip_path)
                        
                        if progress_callback:
                            progress_callback("正在解壓縮...")
                        
                        with zipfile.ZipFile(zip_path, 'r') as zip_ref:
                            zip_ref.extractall(temp_dir)
                        
                        driver_path = None
                        for root, dirs, files in os.walk(temp_dir):
                            if 'msedgedriver.exe' in files:
                                driver_path = os.path.join(root, 'msedgedriver.exe')
                                break
                        
                        if driver_path and os.path.exists(driver_path):
                            if progress_callback:
                                progress_callback("正在安裝 EdgeDriver...")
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
                            return final_path
                    except:
                        continue
            except:
                pass
        
        return None
    except:
        pass
    return None


def initialize_driver(use_chrome=True, progress_callback=None, download_dir=None):
    """初始化 WebDriver（自動處理 EdgeDriver，參考 APS郵件工具v05.py）"""
    user_data_dir = None
    try:
        if progress_callback:
            progress_callback("正在自動設定 Edge Driver...")
        else:
            print("正在自動設定 Edge Driver...")
        
        # 獲取 Edge 版本
        edge_version = get_edge_version()
        
        # 優先使用 webdriver-manager（最可靠的方法）
        if EDGE_DRIVER_MANAGER_AVAILABLE:
            try:
                if progress_callback:
                    progress_callback("使用 webdriver-manager 自動下載 EdgeDriver...")
                driver_path = EdgeChromiumDriverManager().install()
                if driver_path and os.path.exists(driver_path):
                    service = EdgeService(driver_path)
                    if progress_callback:
                        progress_callback("EdgeDriver 下載完成！")
                else:
                    raise Exception("webdriver-manager 下載失敗")
            except Exception as e:
                if progress_callback:
                    progress_callback(f"webdriver-manager 失敗，嘗試備用方法: {str(e)[:50]}")
                # 備用方案：嘗試自動下載匹配的 EdgeDriver
                if edge_version:
                    driver_path = download_edgedriver_for_testing(edge_version, progress_callback)
                    if driver_path and os.path.exists(driver_path):
                        service = EdgeService(driver_path)
                    else:
                        # 最後備用：使用 Selenium Manager
                        if progress_callback:
                            progress_callback("使用 Selenium Manager 作為最後備用方案...")
                        service = EdgeService()
                else:
                    # 如果無法檢測版本，使用 Selenium Manager
                    if progress_callback:
                        progress_callback("無法檢測 Edge 版本，使用 Selenium Manager...")
                    service = EdgeService()
        else:
            # 如果沒有 webdriver-manager，嘗試自動下載
            if edge_version:
                driver_path = download_edgedriver_for_testing(edge_version, progress_callback)
                if driver_path and os.path.exists(driver_path):
                    service = EdgeService(driver_path)
                else:
                    # 備用：使用 Selenium Manager
                    if progress_callback:
                        progress_callback("使用 Selenium Manager 作為備用方案...")
                    service = EdgeService()
            else:
                # 如果無法檢測版本，使用 Selenium Manager
                if progress_callback:
                    progress_callback("無法檢測 Edge 版本，使用 Selenium Manager...")
                service = EdgeService()
        
        # 建立臨時用戶資料目錄（不使用，避免影響其他 Edge 實例）
        # user_data_dir = tempfile.mkdtemp()
        user_data_dir = None
        
        edge_options = EdgeOptions()
        edge_options.add_experimental_option("excludeSwitches", ["enable-automation"])
        edge_options.add_argument("--start-maximized")
        edge_options.add_argument("--disable-cache")
        edge_options.add_argument("--no-sandbox")
        edge_options.add_argument("--disable-dev-shm-usage")
        # 減少瀏覽器日誌輸出
        edge_options.add_argument("--log-level=3")
        edge_options.add_argument("--disable-logging")
        edge_options.add_experimental_option('useAutomationExtension', False)
        
        # 設定下載目錄
        if download_dir:
            prefs = {
                "download.default_directory": download_dir,
                "download.prompt_for_download": False,
                "download.directory_upgrade": True,
                "safebrowsing.enabled": False,
                "plugins.always_open_pdf_externally": True,
            }
            edge_options.add_experimental_option("prefs", prefs)
        
        driver = webdriver.Edge(service=service, options=edge_options)
        
        if progress_callback:
            progress_callback("Edge Driver 自動設定完成，瀏覽器已啟動。")
        else:
            print("Edge Driver 自動設定完成，瀏覽器已啟動。")
        
        return driver, user_data_dir
        
    except Exception as e:
        # 清理臨時目錄
        if user_data_dir and os.path.exists(user_data_dir):
            try:
                shutil.rmtree(user_data_dir, ignore_errors=True)
            except:
                pass
        
        error_msg = f"WebDriver 自動初始化失敗: {e}"
        if progress_callback:
            progress_callback(error_msg)
        else:
            print(error_msg)
        
        # 提供更詳細的錯誤訊息和解決方案
        error_detail = str(e)
        if "msedgedriver.exe" in error_detail or "unexpectedly exited" in error_detail:
            raise Exception(
                f"無法自動設定 Microsoft Edge Driver。\n\n"
                f"請嘗試以下解決方案：\n"
                f"1. 安裝 webdriver-manager: pip install webdriver-manager\n"
                f"2. 確認您的電腦已安裝 Microsoft Edge 瀏覽器\n"
                f"3. 檢查網路連線是否正常\n"
                f"4. 用工作管理員關閉所有 Edge 背景程序後再試一次\n"
                f"5. 清除 EdgeDriver 緩存: 刪除 C:\\Users\\{os.getlogin()}\\.wdm 資料夾\n\n"
                f"錯誤詳細資訊: {error_detail[:200]}"
            )
        else:
            raise Exception(f"無法自動設定 Microsoft Edge Driver。\n\n請確認：\n1. 您的電腦已安裝 Microsoft Edge 瀏覽器。\n2. 您的網路連線正常，且沒有被防火牆阻擋。\n3. 請嘗試用工作管理員關閉所有 Edge 背景程序後再試一次。\n\n錯誤詳細資訊: {error_detail}")


# === 下載檔案（從 tools.gemteks.com） ===
def download_demand_summary(driver, download_dir, progress_callback=None):
    """從 tools.gemteks.com 網站下載檔案"""
    def log(msg):
        if progress_callback:
            progress_callback(msg)
        else:
            print(msg)
    
    try:
        # 新網站的 URL 和 XPath
        login_url_new = "http://tools.gemteks.com/login.aspx?ReturnUrl=%2F"
        xpath_username = "//*[@id='userLogin_UserName']"
        xpath_password = "//*[@id='userLogin_Password']"
        xpath_login_btn = "//*[@id='userLogin_LoginButton']"
        xpath_inv_link = "//*[@id='ctl00_lbtn_INV']"
        xpath_download_btn = "//*[@id='ctl00_ctl00_MainContentPlaceHolder_ChildContentPlaceHolder_btn_download']"
        
        # 固定帳號密碼
        username = "18003221"
        password = "123456"
        
        log("正在開啟登入頁面...")
        driver.get(login_url_new)
        time.sleep(2)
        
        # 等待並輸入帳號
        log("正在輸入帳號...")
        wait = WebDriverWait(driver, 15)
        username_input = wait.until(EC.presence_of_element_located((By.XPATH, xpath_username)))
        username_input.clear()
        username_input.send_keys(username)
        
        # 輸入密碼
        log("正在輸入密碼...")
        password_input = driver.find_element(By.XPATH, xpath_password)
        password_input.clear()
        password_input.send_keys(password)
        
        # 點擊登入按鈕
        log("正在點擊登入按鈕...")
        login_btn = driver.find_element(By.XPATH, xpath_login_btn)
        driver.execute_script("arguments[0].click();", login_btn)
        time.sleep(3)
        
        # 檢查是否登入成功
        current_url = driver.current_url
        if "login" in current_url.lower():
            raise Exception("登入失敗，請檢查帳號密碼")
        
        log("登入成功")
        
        # 點擊 INV 連結
        log("正在點擊 INV 連結...")
        inv_link = wait.until(EC.element_to_be_clickable((By.XPATH, xpath_inv_link)))
        driver.execute_script("arguments[0].click();", inv_link)
        time.sleep(3)
        
        # 點擊 Download 按鈕
        log("正在點擊 Download 按鈕...")
        download_btn = wait.until(EC.element_to_be_clickable((By.XPATH, xpath_download_btn)))
        driver.execute_script("arguments[0].click();", download_btn)
        log("已點擊下載按鈕，等待檔案下載...")
        
        # 等待檔案下載完成（最多等待 60 秒）
        max_wait_time = 60
        wait_interval = 1
        elapsed_time = 0
        
        while elapsed_time < max_wait_time:
            time.sleep(wait_interval)
            elapsed_time += wait_interval
            
            # 檢查桌面是否有新的 Excel 檔案
            downloaded_files = []
            try:
                for file in os.listdir(DESKTOP_PATH):
                    # 只要是以 .xlsx 或 .xls 結尾的檔案都考慮
                    if file.endswith(('.xlsx', '.xls')):
                        file_path = os.path.join(DESKTOP_PATH, file)
                        # 檢查檔案是否還在寫入（檔案大小是否穩定）
                        try:
                            size1 = os.path.getsize(file_path)
                            time.sleep(0.5)
                            size2 = os.path.getsize(file_path)
                            if size1 == size2 and size1 > 0:
                                # 檢查檔案修改時間（應該是最近下載的）
                                mtime = os.path.getmtime(file_path)
                                if time.time() - mtime < 120:  # 2分鐘內修改的檔案
                                    downloaded_files.append(file_path)
                        except:
                            pass
            except Exception as e:
                log(f"檢查桌面時發生錯誤: {e}")
            
            if downloaded_files:
                # 找到最新的檔案
                latest_file = max(downloaded_files, key=os.path.getmtime)
                log(f"檔案下載完成: {latest_file}")
                return latest_file
            
            # 每 5 秒顯示一次進度
            if elapsed_time % 5 == 0:
                log(f"等待檔案下載中... ({elapsed_time}/{max_wait_time} 秒)")
        
        raise Exception(f"下載超時（等待 {max_wait_time} 秒），請檢查桌面下載目錄")
        
    except Exception as e:
        error_msg = str(e)
        log(f"下載檔案失敗: {error_msg}")
        raise Exception(f"下載檔案失敗: {error_msg}")


# === 讀取需求，挑出需處理的料號 ===
def load_parts(demand_file, progress_callback=None):
    """從 Excel 讀取 D 欄位（Item Number）作為料號"""
    def log(msg):
        if progress_callback:
            progress_callback(msg)
        else:
            print(msg)
    
    log("正在分析 Excel 檔案結構...")
    
    # 先讀取檔案，不指定標題行，看看結構
    df_raw = pd.read_excel(demand_file, header=None)
    log(f"Excel 檔案共有 {len(df_raw)} 行，{len(df_raw.columns)} 列")
    
    # 尋找標題行（包含 "Item Number" 的行）
    header_row = None
    target_col_name = "Item Number"
    
    for idx in range(min(20, len(df_raw))):  # 檢查前20行
        row_values = [str(val).upper().strip() for val in df_raw.iloc[idx].tolist()]
        # 檢查是否包含 "Item Number"
        if any("ITEM" in val and "NUMBER" in val for val in row_values):
            header_row = idx
            log(f"在第 {idx + 1} 行找到標題行（包含 Item Number）")
            break
    
    # 如果找到標題行，使用它；否則使用第一行
    if header_row is not None:
        df = pd.read_excel(demand_file, header=header_row)
    else:
        log("未找到標題行，使用第一行作為標題")
        df = pd.read_excel(demand_file, header=0)
    
    # 標準化列名（去除空格，轉大寫）
    available_cols = df.columns.tolist()
    available_cols_normalized = {str(col).upper().strip(): col for col in available_cols}
    log(f"可用的列名：{available_cols[:10]}")
    
    # 尋找 Item Number 欄位
    part_col = None
    
    # 優先尋找 "Item Number" 欄位
    if "Item Number" in df.columns:
        part_col = "Item Number"
        log("使用列名 'Item Number' 作為料號欄位")
    else:
        # 嘗試模糊匹配 Item Number
        for col in available_cols:
            col_upper = str(col).upper().strip()
            if "ITEM" in col_upper and "NUMBER" in col_upper:
                part_col = col
                log(f"使用列名 '{col}' 作為料號欄位（Item Number）")
                break
        
        if not part_col:
            # 如果找不到 Item Number，使用 D 欄位（索引3，第4列）
            if len(df.columns) > 3:
                part_col = df.columns[3]  # D 欄位是索引3
                log(f"使用 D 欄位（第4列）'{part_col}' 作為料號欄位（備選方案）")
            else:
                raise ValueError("找不到 Item Number 欄位，且 Excel 檔案列數不足（需要至少4列）")
    
    # 讀取所有料號（不過濾，直接讀取所有非空值）
    parts = df[part_col].dropna().astype(str).unique().tolist()
    # 過濾掉空字串
    parts = [p.strip() for p in parts if p.strip()]
    log(f"從 D 欄位（Item Number）提取到 {len(parts)} 個唯一的料號")
    
    return parts


# === 登入功能 ===
def login(driver, username, password, progress_callback=None):
    """登入 greendb 網站"""
    def log(msg):
        if progress_callback:
            progress_callback(msg)
        else:
            print(msg)
    
    log("正在開啟登入頁面...")
    driver.get(login_url)
    
    wait = WebDriverWait(driver, 15)
    log("正在輸入帳號...")
    username_input = wait.until(EC.presence_of_element_located((By.XPATH, xpath_user)))
    username_input.clear()
    time.sleep(0.3)
    username_input.send_keys(username)
    
    log("正在輸入密碼...")
    password_input = wait.until(EC.presence_of_element_located((By.XPATH, xpath_pass)))
    password_input.clear()
    time.sleep(0.3)
    password_input.send_keys(password)
    
    # 尋找並點擊登入按鈕
    log("正在尋找登入按鈕...")
    login_button = None
    
    # 方法1：尋找 submit 類型的 input
    try:
        submit_buttons = driver.find_elements(By.XPATH, "//input[@type='submit']")
        if submit_buttons:
            login_button = submit_buttons[0]
            log("找到 submit 按鈕")
    except:
        pass
    
    # 方法2：尋找包含「登入」或「login」文字的按鈕
    if not login_button:
        try:
            buttons = driver.find_elements(By.XPATH, "//input[@type='button' or @type='submit'] | //button")
            for btn in buttons:
                value = btn.get_attribute("value") or ""
                text = btn.text or ""
                if any(keyword in (value + text).lower() for keyword in ["登入", "login", "submit", "確定"]):
                    login_button = btn
                    log(f"找到登入按鈕（文字: {value or text}）")
                    break
        except:
            pass
    
    # 方法3：尋找表單中的第一個 submit 按鈕
    if not login_button:
        try:
            # 找到密碼輸入框所在的表單
            form = password_input.find_element(By.XPATH, "./ancestor::form")
            submit_btn = form.find_element(By.XPATH, ".//input[@type='submit'] | .//button[@type='submit']")
            login_button = submit_btn
            log("找到表單中的 submit 按鈕")
        except:
            pass
    
    # 如果找到登入按鈕，點擊它
    if login_button:
        log("正在點擊登入按鈕...")
        try:
            # 先嘗試普通點擊
            login_button.click()
        except:
            # 如果普通點擊失敗，使用 JavaScript 點擊
            try:
                driver.execute_script("arguments[0].click();", login_button)
            except:
                # 最後嘗試使用 Enter 鍵
                password_input.send_keys(Keys.ENTER)
    else:
        log("警告：找不到登入按鈕，嘗試使用 Enter 鍵...")
        password_input.send_keys(Keys.ENTER)
    
    # 等待頁面跳轉或載入
    time.sleep(3)
    
    # 檢查是否登入成功（檢查是否有登入錯誤訊息或仍在登入頁面）
    try:
        # 檢查是否還在登入頁面（如果還在，表示登入失敗）
        current_url = driver.current_url
        if "index.do" in current_url or "login" in current_url.lower():
            # 檢查是否有錯誤訊息
            try:
                error_elements = driver.find_elements(By.XPATH, "//*[contains(text(), '錯誤') or contains(text(), '錯誤') or contains(text(), '失敗')]")
                if error_elements:
                    error_msg = error_elements[0].text
                    raise Exception(f"登入失敗：{error_msg}")
            except:
                pass
            
            # 再次檢查是否真的登入成功（等待一下看是否跳轉）
            time.sleep(2)
            current_url = driver.current_url
            if "index.do" in current_url or "login" in current_url.lower():
                raise Exception("登入失敗：仍在登入頁面，請檢查帳號密碼是否正確")
        
        log("登入成功，已跳轉至主頁面")
        return True
    except Exception as e:
        if "登入失敗" in str(e):
            raise
        # 如果沒有明確的錯誤，假設登入成功（讓後續操作來驗證）
        log("登入操作完成，等待後續驗證")
        return True


# === 查詢按鈕偵測 ===
def find_search_button(driver):
    """自動偵測查詢按鈕"""
    if xpath_search_btn:
        return driver.find_element(By.XPATH, xpath_search_btn)
    
    candidates = driver.find_elements(By.XPATH, "//input[@type='submit' or @type='button']")
    for btn in candidates:
        txt = (btn.get_attribute("value") or "").strip().lower()
        if any(k in txt for k in ["查", "search", "query", "submit"]):
            return btn
    
    btns = driver.find_elements(By.XPATH, "//button")
    for b in btns:
        txt = (b.text or "").strip().lower()
        if any(k in txt for k in ["查", "search", "query"]):
            return b
    
    raise RuntimeError("找不到查詢按鈕，請填入 xpath_search_btn")


# === 檢查是否登入（處理超時） ===
def check_login_status(driver, username, password, progress_callback=None):
    """檢查登入狀態，如果超時則重新登入"""
    def log(msg):
        if progress_callback:
            progress_callback(msg)
        else:
            print(msg)
    
    try:
        # 檢查是否有超時提示
        try:
            alert = driver.switch_to.alert
            alert_text = alert.text
            alert.accept()
            if "逾時" in alert_text or "超時" in alert_text or "timeout" in alert_text.lower():
                log("偵測到登入逾時，正在重新登入...")
                login(driver, username, password, progress_callback)
                time.sleep(2)
                return True
        except:
            pass
        
        # 檢查當前 URL 是否還在登入頁面
        current_url = driver.current_url
        if "index.do" in current_url or "login" in current_url.lower():
            log("偵測到需要重新登入...")
            login(driver, username, password, progress_callback)
            time.sleep(2)
            return True
        
        return False
    except Exception as e:
        log(f"檢查登入狀態時發生錯誤: {e}")
        return False


# === 查詢單一料號 ===
def query_part(driver, part, username=None, password=None, progress_callback=None):
    """查詢單一料號的 EHS 資料"""
    def log(msg):
        if progress_callback:
            progress_callback(msg)
        else:
            print(msg)
    
    max_retries = 3
    for retry in range(max_retries):
        try:
            # 先檢查登入狀態
            if username and password:
                check_login_status(driver, username, password, progress_callback)
            
            # 確保在正確的頁面（EHS 查詢頁面）
            log(f"正在查詢料號: {part} (嘗試 {retry + 1}/{max_retries})")
            
            # 等待查詢輸入框出現
            wait = WebDriverWait(driver, 15)
            wait.until(EC.presence_of_element_located((By.XPATH, xpath_part_input1)))
            
            # 清空並輸入料號
            input1 = driver.find_element(By.XPATH, xpath_part_input1)
            input1.clear()
            time.sleep(0.3)
            input1.send_keys(part)
            
            # 找到查詢按鈕並點擊（使用您提供的 XPath）
            log("正在點擊查詢按鈕...")
            search_btn = wait.until(EC.element_to_be_clickable((By.XPATH, xpath_search_btn)))
            # 使用 JavaScript 點擊，更可靠
            driver.execute_script("arguments[0].click();", search_btn)
            log("查詢按鈕已點擊")
            
            # 等待查詢結果載入
            time.sleep(2)
            
            # 檢查是否跳回登入頁面
            current_url = driver.current_url
            if "index.do" in current_url or "login" in current_url.lower():
                log("偵測到跳回登入頁面，可能需要重新登入")
                if username and password and retry < max_retries - 1:
                    log("正在重新登入...")
                    login(driver, username, password, progress_callback)
                    time.sleep(2)
                    continue
                else:
                    raise Exception("查詢後跳回登入頁面，登入可能已失效")
            
            # 等待結果表格出現
            try:
                wait.until(EC.presence_of_element_located((By.XPATH, row_xpath)))
                log("查詢結果已載入")
                break  # 成功，跳出重試循環
            except TimeoutException:
                log("等待查詢結果超時，可能沒有結果或頁面未正確載入")
                # 檢查是否有錯誤訊息
                try:
                    error_elements = driver.find_elements(By.XPATH, "//*[contains(text(), '錯誤') or contains(text(), '找不到')]")
                    if error_elements:
                        log(f"頁面顯示錯誤: {error_elements[0].text}")
                except:
                    pass
                break  # 即使沒有結果也繼續處理
            
        except Exception as e:
            import traceback
            error_msg = str(e)
            error_traceback = traceback.format_exc()
            
            # 記錄完整錯誤信息（包含堆棧跟踪）
            log(f"查詢時發生錯誤: {error_msg}")
            if error_traceback and error_traceback != error_msg:
                log(f"錯誤詳情:\n{error_traceback}")
            
            # 如果是超時或登入相關錯誤，嘗試重新登入
            if ("逾時" in error_msg or "timeout" in error_msg.lower() or 
                "alert" in error_msg.lower() or "login" in error_msg.lower() or
                "登入" in error_msg):
                if username and password and retry < max_retries - 1:
                    log(f"嘗試重新登入 (重試 {retry + 1}/{max_retries})...")
                    try:
                        login(driver, username, password, progress_callback)
                        time.sleep(2)
                        continue
                    except:
                        pass
                else:
                    raise Exception(f"查詢失敗: {error_msg}")
            else:
                # 其他錯誤直接拋出
                raise
    
    rows = driver.find_elements(By.XPATH, row_xpath)
    results = []
    part_status = None  # 記錄料號的狀態（用於資料庫）
    
    for row in rows:
        tds = row.find_elements(By.TAG_NAME, "td")
        if len(tds) < supplier_idx:
            continue
        
        status = tds[status_cell_idx - 1].text.strip()
        
        # 提取額外欄位：Gemtek Part No., Supplier Part No., Gemtek Description
        gemtek_part_no = ""
        supplier_part_no = ""
        gemtek_description = ""
        
        try:
            if len(tds) >= 8:
                gemtek_part_no = tds[7].text.strip()  # td[8] = index 7
        except:
            pass
        
        try:
            if len(tds) >= 12:
                supplier_part_no = tds[11].text.strip()  # td[12] = index 11
        except:
            pass
        
        try:
            if len(tds) >= 20:
                gemtek_description = tds[19].text.strip()  # td[20] = index 19
        except:
            pass
        
        # 優先從 td[17]/a 獲取供應商名稱（按鈕文字），如果沒有則使用 td[18]
        supplier = ""
        try:
            detail_link = tds[detail_link_idx - 1].find_element(By.TAG_NAME, "a")
            supplier = detail_link.text.strip()  # 從按鈕文字獲取供應商名稱
        except:
            pass
        
        # 如果按鈕文字為空，則使用 td[18] 的文字
        if not supplier:
            supplier = tds[supplier_idx - 1].text.strip()
        
        # 記錄第一個狀態（通常一個料號只有一個狀態）
        if part_status is None:
            part_status = status
        
        # 如果是 Pass 或 Condition Approved，跳過（不需要處理）
        if status in ("Pass", "Condition Approved", "PASS", "APPROVED"):
            continue
        
        # 需要處理的狀態：NG Intial Uploaded、Initial、NG
        # 這些狀態都需要查詢詳情頁面獲取聯絡人資訊
        if status not in ("NG Intial Uploaded", "Initial", "NG", "NG Initial Uploaded"):
            continue
        
        try:
            main_window = driver.current_window_handle
            # 保存當前 row 的引用，以便後續點擊 EHS Detail 連結
            current_row = row
            detail_link.click()
            time.sleep(2)  # 增加等待時間，確保新視窗載入
            
            # 切換到新視窗
            new_window = None
            for h in driver.window_handles:
                if h != main_window:
                    new_window = h
                    driver.switch_to.window(h)
                    break
            
            if new_window is None:
                log(f"警告：無法找到新視窗，料號 {part} 狀態 {status}")
                continue
            
            # 等待頁面載入
            time.sleep(1)
            
            # 檢查供應商名稱是否一致
            wait = WebDriverWait(driver, 10)
            try:
                supplier_detail_element = wait.until(
                    EC.presence_of_element_located((By.XPATH, supplier_detail_xpath))
                )
                supplier_detail = supplier_detail_element.text.strip()
                
                # 比較列表中的供應商名稱和詳情頁面的供應商名稱
                if supplier_detail and supplier:
                    # 去除空格和特殊字符後比較（不區分大小寫）
                    supplier_normalized = re.sub(r'\s+', '', supplier).upper()
                    supplier_detail_normalized = re.sub(r'\s+', '', supplier_detail).upper()
                    
                    if supplier_normalized != supplier_detail_normalized:
                        log(f"⚠️ 警告：料號 {part} 的供應商名稱不一致！")
                        log(f"  列表中的供應商: {supplier}")
                        log(f"  詳情頁面的供應商: {supplier_detail}")
                        log(f"  將使用詳情頁面的供應商名稱: {supplier_detail}")
                        # 使用詳情頁面的供應商名稱（更準確）
                        supplier = supplier_detail
                    else:
                        log(f"✓ 料號 {part} 的供應商名稱一致: {supplier}")
                elif supplier_detail:
                    # 如果列表中的供應商為空，使用詳情頁面的
                    log(f"資訊：列表中的供應商為空，使用詳情頁面的供應商: {supplier_detail}")
                    supplier = supplier_detail
            except Exception as e:
                log(f"警告：無法獲取詳情頁面的供應商名稱，料號 {part} 狀態 {status}: {str(e)}")
                # 繼續使用列表中的供應商名稱
            
            # 獲取聯絡人資訊（可能包含多個 email，用分號分隔）
            
            # 收集所有聯絡人資訊（可能有多個欄位）
            all_contacts = []
            
            try:
                contact1_element = wait.until(
                    EC.presence_of_element_located((By.XPATH, contact1_xpath))
                )
                contact1_text = contact1_element.text.strip()
                if contact1_text:
                    all_contacts.append(contact1_text)
            except:
                log(f"警告：無法獲取 contact1，料號 {part} 狀態 {status}")
            
            try:
                contact2_element = wait.until(
                    EC.presence_of_element_located((By.XPATH, contact2_xpath))
                )
                contact2_text = contact2_element.text.strip()
                if contact2_text:
                    all_contacts.append(contact2_text)
            except:
                log(f"警告：無法獲取 contact2，料號 {part} 狀態 {status}")
            
            try:
                contact3_element = wait.until(
                    EC.presence_of_element_located((By.XPATH, contact3_xpath))
                )
                contact3_text = contact3_element.text.strip()
                if contact3_text:
                    all_contacts.append(contact3_text)
            except:
                log(f"警告：無法獲取 contact3，料號 {part} 狀態 {status}")
            
            # 合併所有聯絡人資訊，並提取所有 email（支援分號分隔）
            all_emails = []
            combined_contact = " ".join(all_contacts)
            
            if combined_contact:
                # 直接使用正則表達式提取所有 email（支援分號、空格、換行等分隔符）
                # email 格式：包含 @ 和 . 的完整 email 地址
                email_pattern = r'[\w\.-]+@[\w\.-]+\.\w+'
                all_emails = re.findall(email_pattern, combined_contact)
                
                # 去重並保留順序（不區分大小寫）
                seen = set()
                unique_emails = []
                for email in all_emails:
                    email_lower = email.lower()
                    if email_lower not in seen:
                        seen.add(email_lower)
                        unique_emails.append(email)  # 保留原始大小寫
                
                # 將 email 分配到三個欄位
                # contact1: 第一個 email
                # contact2: 第二個 email
                # contact3: 第三個及之後的所有 email（用分號分隔）
                contact1 = unique_emails[0] if len(unique_emails) > 0 else ""
                contact2 = unique_emails[1] if len(unique_emails) > 1 else ""
                if len(unique_emails) > 2:
                    # 第三個及之後的所有 email 用分號分隔
                    contact3 = "; ".join(unique_emails[2:])
                else:
                    contact3 = ""
            else:
                contact1 = ""
                contact2 = ""
                contact3 = ""
                log(f"警告：料號 {part}（狀態: {status}）沒有聯絡人資訊")
            
            # 【新增步驟】點擊 EHS Detail 連結，獲取廠商填寫者和業務 email
            vendor_filler_email = ""
            vendor_sales_email = ""
            
            try:
                # 回到列表頁面
                driver.close()
                driver.switch_to.window(main_window)
                time.sleep(1)  # 等待視窗切換完成
                
                # 保存列表頁面的供應商名稱（td[17]）用於後續檢查
                list_supplier_name = ""
                try:
                    if 'current_row' in locals():
                        tds_list = current_row.find_elements(By.TAG_NAME, "td")
                        if len(tds_list) >= 17:
                            list_supplier_name = tds_list[16].text.strip()  # td[17] = index 16
                except Exception as e:
                    log(f"警告：無法獲取列表頁面的供應商名稱，料號 {part}: {str(e)}")
                
                # 使用保存的 current_row 來點擊 EHS Detail 連結
                if 'current_row' in locals():
                    tds = current_row.find_elements(By.TAG_NAME, "td")
                    if len(tds) >= ehs_detail_link_idx:
                        try:
                            ehs_detail_link = tds[ehs_detail_link_idx - 1].find_element(By.TAG_NAME, "a")
                            ehs_detail_window = driver.current_window_handle
                            ehs_detail_link.click()
                            time.sleep(2)  # 等待新視窗載入
                            
                            # 切換到 EHS Detail 新視窗
                            ehs_detail_new_window = None
                            for h in driver.window_handles:
                                if h != ehs_detail_window:
                                    ehs_detail_new_window = h
                                    driver.switch_to.window(h)
                                    break
                            
                            if ehs_detail_new_window:
                                # 等待頁面載入
                                time.sleep(1)
                                ehs_wait = WebDriverWait(driver, 10)
                                
                                # 【新增】檢查供應商名稱是否一致
                                try:
                                    # 提取 EHS Detail 頁面的兩個供應商名稱
                                    ehs_supplier1 = ""
                                    ehs_supplier2 = ""
                                    
                                    try:
                                        supplier_element1 = ehs_wait.until(
                                            EC.presence_of_element_located((By.XPATH, ehs_detail_supplier_xpath1))
                                        )
                                        # 使用 JavaScript 獲取第一個文字節點（text()[1]）
                                        try:
                                            # 嘗試使用 JavaScript 獲取第一個文字節點
                                            ehs_supplier1 = driver.execute_script("""
                                                var elem = arguments[0];
                                                var textNodes = [];
                                                for (var node = elem.firstChild; node; node = node.nextSibling) {
                                                    if (node.nodeType === 3) { // Text node
                                                        textNodes.push(node.textContent);
                                                    }
                                                }
                                                return textNodes.length > 0 ? textNodes[0].trim() : elem.textContent.trim();
                                            """, supplier_element1)
                                        except:
                                            # 如果 JavaScript 失敗，使用標準方式
                                            ehs_supplier1 = supplier_element1.text.strip()
                                            # 如果有多行，取第一行
                                            if '\n' in ehs_supplier1:
                                                ehs_supplier1 = ehs_supplier1.split('\n')[0].strip()
                                    except Exception as e:
                                        log(f"警告：無法獲取 EHS Detail 第一個供應商名稱，料號 {part}: {str(e)}")
                                    
                                    try:
                                        supplier_element2 = ehs_wait.until(
                                            EC.presence_of_element_located((By.XPATH, ehs_detail_supplier_xpath2))
                                        )
                                        ehs_supplier2 = supplier_element2.text.strip()
                                    except Exception as e:
                                        log(f"警告：無法獲取 EHS Detail 第二個供應商名稱，料號 {part}: {str(e)}")
                                    
                                    # 比較三個位置的供應商名稱
                                    if list_supplier_name and ehs_supplier1 and ehs_supplier2:
                                        # 標準化比較（去除空白、轉小寫）
                                        list_name = list_supplier_name.strip().lower()
                                        ehs_name1 = ehs_supplier1.strip().lower()
                                        ehs_name2 = ehs_supplier2.strip().lower()
                                        
                                        if list_name == ehs_name1 == ehs_name2:
                                            log(f"✓ 供應商名稱檢查通過：三個位置一致 ({list_supplier_name})")
                                        else:
                                            log(f"⚠️ 警告：供應商名稱不一致！")
                                            log(f"  列表頁面 (td[17]): {list_supplier_name}")
                                            log(f"  EHS Detail 位置1: {ehs_supplier1}")
                                            log(f"  EHS Detail 位置2: {ehs_supplier2}")
                                    elif list_supplier_name or ehs_supplier1 or ehs_supplier2:
                                        log(f"警告：部分供應商名稱無法獲取，無法完整檢查")
                                        if list_supplier_name:
                                            log(f"  列表頁面 (td[17]): {list_supplier_name}")
                                        if ehs_supplier1:
                                            log(f"  EHS Detail 位置1: {ehs_supplier1}")
                                        if ehs_supplier2:
                                            log(f"  EHS Detail 位置2: {ehs_supplier2}")
                                    else:
                                        log(f"警告：無法獲取任何供應商名稱進行檢查，料號 {part}")
                                except Exception as e:
                                    log(f"警告：供應商名稱檢查時發生錯誤，料號 {part}: {str(e)}")
                                
                                # 提取廠商填寫者 email
                                try:
                                    vendor_filler_element = ehs_wait.until(
                                        EC.presence_of_element_located((By.XPATH, vendor_filler_email_xpath))
                                    )
                                    vendor_filler_text = vendor_filler_element.text.strip()
                                    if vendor_filler_text:
                                        # 提取 email
                                        email_match = re.search(r'[\w\.-]+@[\w\.-]+\.\w+', vendor_filler_text)
                                        if email_match:
                                            vendor_filler_email = email_match.group(0)
                                            log(f"✓ 獲取廠商填寫者 email: {vendor_filler_email}")
                                except Exception as e:
                                    log(f"警告：無法獲取廠商填寫者 email，料號 {part}: {str(e)}")
                                
                                # 提取廠商業務 email
                                try:
                                    vendor_sales_element = ehs_wait.until(
                                        EC.presence_of_element_located((By.XPATH, vendor_sales_email_xpath))
                                    )
                                    vendor_sales_text = vendor_sales_element.text.strip()
                                    if vendor_sales_text:
                                        # 提取 email
                                        email_match = re.search(r'[\w\.-]+@[\w\.-]+\.\w+', vendor_sales_text)
                                        if email_match:
                                            vendor_sales_email = email_match.group(0)
                                            log(f"✓ 獲取廠商業務 email: {vendor_sales_email}")
                                except Exception as e:
                                    log(f"警告：無法獲取廠商業務 email，料號 {part}: {str(e)}")
                                
                                # 關閉 EHS Detail 視窗，回到列表頁面
                                driver.close()
                                driver.switch_to.window(ehs_detail_window)
                                time.sleep(0.5)
                            else:
                                log(f"警告：無法找到 EHS Detail 新視窗，料號 {part}")
                        except Exception as e:
                            log(f"警告：無法點擊 EHS Detail 連結，料號 {part}: {str(e)}")
                    else:
                        log(f"警告：無法找到 td[{ehs_detail_link_idx}]，料號 {part}")
                else:
                    log(f"警告：無法找到料號 {part} 的列，無法點擊 EHS Detail 連結")
            except Exception as e:
                log(f"警告：獲取 EHS Detail 資訊時發生錯誤，料號 {part}: {str(e)}")
                # 確保回到主視窗
                try:
                    driver.switch_to.window(main_window)
                except:
                    pass
            
            # 檢查廠商填寫者和業務 email 是否與現有 email 重複
            existing_emails = set()
            for email in [contact1, contact2]:
                if email:
                    existing_emails.add(email.lower())
            if contact3:
                # contact3 可能包含多個 email（用分號分隔）
                contact3_emails = re.findall(r'[\w\.-]+@[\w\.-]+\.\w+', contact3)
                for email in contact3_emails:
                    existing_emails.add(email.lower())
            
            # 如果廠商填寫者 email 與現有 email 重複，則不新增
            if vendor_filler_email and vendor_filler_email.lower() in existing_emails:
                log(f"資訊：廠商填寫者 email {vendor_filler_email} 與現有 email 重複，不新增")
                vendor_filler_email = ""
            elif vendor_filler_email:
                log(f"✓ 新增廠商填寫者 email: {vendor_filler_email}")
            
            # 如果廠商業務 email 與現有 email 重複，則不新增
            if vendor_sales_email and vendor_sales_email.lower() in existing_emails:
                log(f"資訊：廠商業務 email {vendor_sales_email} 與現有 email 重複，不新增")
                vendor_sales_email = ""
            elif vendor_sales_email:
                log(f"✓ 新增廠商業務 email: {vendor_sales_email}")
            
            # 加入結果列表（包含新的兩個欄位和額外欄位）
            if contact1 or contact2 or contact3 or vendor_filler_email or vendor_sales_email:
                results.append((part, status, supplier, contact1, contact2, contact3, vendor_filler_email, vendor_sales_email, gemtek_part_no, supplier_part_no, gemtek_description))
                total_emails = len([e for e in [contact1, contact2, vendor_filler_email, vendor_sales_email] if e]) + (len(contact3.split(';')) if contact3 else 0)
                log(f"成功獲取料號 {part} 的聯絡人資訊（狀態: {status}）：共 {total_emails} 個 email")
                log(f"  contact1={contact1}")
                if contact2:
                    log(f"  contact2={contact2}")
                if contact3:
                    log(f"  contact3={contact3}")
                if vendor_filler_email:
                    log(f"  廠商填寫者 email={vendor_filler_email}")
                if vendor_sales_email:
                    log(f"  廠商業務 email={vendor_sales_email}")
            else:
                log(f"警告：料號 {part}（狀態: {status}）沒有有效的 email 資訊")
                if combined_contact:
                    log(f"  原始聯絡人資訊: {combined_contact}")
            
            # 確保回到主視窗（如果還沒關閉詳情視窗）
            try:
                if len(driver.window_handles) > 1:
                    driver.close()
                driver.switch_to.window(main_window)
                time.sleep(0.5)  # 等待視窗切換完成
            except:
                pass
        except Exception as e:
            log(f"獲取料號 {part}（狀態: {status}）詳情時發生錯誤: {str(e)}")
            # 確保回到主視窗
            try:
                driver.switch_to.window(main_window)
            except:
                pass
            continue
    
    # 如果沒有找到任何結果，使用第一個狀態（如果有的話）
    if part_status is None and rows:
        try:
            first_row = rows[0]
            tds = first_row.find_elements(By.TAG_NAME, "td")
            if len(tds) >= status_cell_idx:
                part_status = tds[status_cell_idx - 1].text.strip()
        except:
            pass
    
    return results, part_status  # 返回結果和狀態


# === 資料庫管理功能 ===
def load_database():
    """載入資料庫"""
    if os.path.exists(DB_FILE):
        try:
            with open(DB_FILE, 'r', encoding='utf-8') as f:
                return json.load(f)
        except:
            return {}
    return {}

def save_database(db):
    """儲存資料庫"""
    try:
        with open(DB_FILE, 'w', encoding='utf-8') as f:
            json.dump(db, f, ensure_ascii=False, indent=2)
    except Exception as e:
        print(f"儲存資料庫失敗: {e}")

def update_google_sheet(db, sheet_id=None, credentials_file=None, progress_callback=None, worksheet_index=0):
    """更新 Google Sheet 資料庫（第一個分頁）- 只更新狀態為 Pass 或 Condition Approved 的料號"""
    def log(msg):
        if progress_callback:
            progress_callback(msg)
        else:
            print(msg)
    
    if not GSHEET_AVAILABLE:
        log("警告：未安裝 gspread 或 oauth2client，無法更新 Google Sheet")
        return False
    
    if not sheet_id:
        log("警告：未提供 Google Sheet ID，跳過更新")
        return False
    
    if not credentials_file or not os.path.exists(credentials_file):
        log("警告：未提供或找不到 Google 服務帳號憑證檔案，跳過更新")
        return False
    
    try:
        log("正在連線到 Google Sheet...")
        scope = ['https://spreadsheets.google.com/feeds', 'https://www.googleapis.com/auth/drive']
        creds = ServiceAccountCredentials.from_json_keyfile_name(credentials_file, scope)
        client = gspread.authorize(creds)
        
        log("正在開啟 Google Sheet...")
        spreadsheet = client.open_by_key(sheet_id)
        
        # 確保有足夠的分頁
        worksheets = spreadsheet.worksheets()
        if len(worksheets) <= worksheet_index:
            log(f"正在建立分頁 {worksheet_index + 1}...")
            for i in range(len(worksheets), worksheet_index + 1):
                spreadsheet.add_worksheet(title=f"Sheet{i+1}", rows=1000, cols=10)
        
        sheet = spreadsheet.get_worksheet(worksheet_index)
        
        # 讀取現有資料（保留非 Pass/Approved 的料號）
        log("正在讀取現有 Google Sheet 資料...")
        existing_data = {}
        try:
            all_values = sheet.get_all_values()
            if len(all_values) > 1:  # 有標題行和資料
                for row in all_values[1:]:
                    if len(row) >= 2:
                        part = row[0].strip()
                        status = row[1].strip()
                        last_check = row[2].strip() if len(row) > 2 else ""
                        if part:
                            existing_data[part] = {
                                'status': status,
                                'last_check': last_check
                            }
        except:
            pass
        
        # 準備資料 - 只更新狀態為 Pass 或 Condition Approved 的料號
        log("正在準備資料（只更新 Pass/Condition Approved 狀態的料號）...")
        rows = [['料號', '狀態', '最後檢查時間']]  # 標題行
        
        # 先加入所有現有的非 Pass/Approved 料號
        for part, data in sorted(existing_data.items()):
            status = data.get('status', '').strip()
            # 保留非 Pass/Approved 的料號
            if status.upper() not in ("PASS", "CONDITION APPROVED", "APPROVED"):
                rows.append([
                    part,
                    data.get('status', ''),
                    data.get('last_check', '')
                ])
        
        # 加入資料庫中狀態為 Pass 或 Condition Approved 的料號
        pass_approved_count = 0
        for part, data in sorted(db.items()):
            status = data.get('status', '').strip()
            # 只更新狀態為 Pass 或 Condition Approved 的料號
            if status.upper() in ("PASS", "CONDITION APPROVED", "APPROVED"):
                rows.append([
                    part,
                    data.get('status', ''),
                    data.get('last_check', '')
                ])
                pass_approved_count += 1
        
        # 清空現有資料
        log("正在清空現有資料...")
        sheet.clear()
        
        # 寫入新資料
        log(f"正在寫入 {len(rows) - 1} 筆資料到 Google Sheet 第一個分頁...")
        log(f"  - Pass/Approved 狀態: {pass_approved_count} 筆")
        log(f"  - 其他狀態（保留）: {len(rows) - 1 - pass_approved_count} 筆")
        sheet.update('A1', rows)
        
        log("Google Sheet 資料庫分頁更新完成！")
        return True
        
    except Exception as e:
        error_msg = str(e)
        log(f"更新 Google Sheet 失敗: {error_msg}")
        return False

def update_google_sheet_supplier_data(all_rows, sheet_id=None, credentials_file=None, progress_callback=None, worksheet_index=1):
    """更新 Google Sheet 供應商資料（第二個分頁，用於寄信）"""
    def log(msg):
        if progress_callback:
            progress_callback(msg)
        else:
            print(msg)
    
    if not GSHEET_AVAILABLE:
        log("警告：未安裝 gspread 或 oauth2client，無法更新 Google Sheet")
        return False
    
    if not sheet_id:
        log("警告：未提供 Google Sheet ID，跳過更新")
        return False
    
    if not credentials_file or not os.path.exists(credentials_file):
        log("警告：未提供或找不到 Google 服務帳號憑證檔案，跳過更新")
        return False
    
    if not all_rows:
        log("沒有供應商資料需要更新")
        return False
    
    try:
        log("正在連線到 Google Sheet...")
        scope = ['https://spreadsheets.google.com/feeds', 'https://www.googleapis.com/auth/drive']
        creds = ServiceAccountCredentials.from_json_keyfile_name(credentials_file, scope)
        client = gspread.authorize(creds)
        
        log("正在開啟 Google Sheet...")
        spreadsheet = client.open_by_key(sheet_id)
        
        # 確保有足夠的分頁
        worksheets = spreadsheet.worksheets()
        if len(worksheets) <= worksheet_index:
            log(f"正在建立分頁 {worksheet_index + 1}...")
            for i in range(len(worksheets), worksheet_index + 1):
                spreadsheet.add_worksheet(title=f"Sheet{i+1}", rows=1000, cols=10)
        
        sheet = spreadsheet.get_worksheet(worksheet_index)
        
        # 準備資料
        log("正在準備供應商資料...")
        rows = [['料號', '狀態', '供應商', '聯絡人1', '聯絡人2', '聯絡人3', 'EHS Detail 廠商填寫者mail address', 'EHS Detail 廠商業務mail address']]  # 標題行
        
        for row_data in all_rows:
            # 檢查 row_data 的長度，支援舊格式（6個元素）和新格式（8個元素）
            if len(row_data) >= 8:
                rows.append(list(row_data[:8]))
            else:
                # 舊格式，補齊兩個空欄位
                row_list = list(row_data[:6])
                row_list.extend(["", ""])  # 補齊 vendor_filler_email 和 vendor_sales_email
                rows.append(row_list)
        
        # 清空現有資料
        log("正在清空現有資料...")
        sheet.clear()
        
        # 寫入新資料
        log(f"正在寫入 {len(rows)} 筆資料到 Google Sheet 第二個分頁（供應商資料）...")
        sheet.update('A1', rows)
        
        log("Google Sheet 供應商資料分頁更新完成！")
        return True
        
    except Exception as e:
        error_msg = str(e)
        log(f"更新 Google Sheet 供應商資料失敗: {error_msg}")
        return False

def check_part_in_database(part, db):
    """檢查料號是否在資料庫中，且狀態為 Pass 或 Condition Approved（只有這些狀態才跳過查詢）"""
    if part in db:
        status = db[part].get('status', '').strip()
        # 只有狀態為 Pass 或 Condition Approved 的才跳過查詢
        # 其他狀態（如 Initial、NG）仍需要查詢，因為可能需要處理
        if status in ("Pass", "Condition Approved", "PASS", "APPROVED"):
            return True, status
    return False, None

def read_google_sheet_status(sheet_id=None, credentials_file=None, progress_callback=None, worksheet_index=0):
    """從 Google Sheet 讀取料號狀態（第一個分頁）"""
    def log(msg):
        if progress_callback:
            progress_callback(msg)
        else:
            print(msg)
    
    if not GSHEET_AVAILABLE:
        log("警告：未安裝 gspread 或 oauth2client，無法讀取 Google Sheet")
        return {}
    
    if not sheet_id:
        log("警告：未提供 Google Sheet ID，無法讀取")
        return {}
    
    if not credentials_file or not os.path.exists(credentials_file):
        log("警告：未提供或找不到 Google 服務帳號憑證檔案，無法讀取")
        return {}
    
    try:
        log("正在連線到 Google Sheet...")
        scope = ['https://spreadsheets.google.com/feeds', 'https://www.googleapis.com/auth/drive']
        creds = ServiceAccountCredentials.from_json_keyfile_name(credentials_file, scope)
        client = gspread.authorize(creds)
        
        log("正在開啟 Google Sheet...")
        spreadsheet = client.open_by_key(sheet_id)
        
        # 確保有足夠的分頁
        worksheets = spreadsheet.worksheets()
        if len(worksheets) <= worksheet_index:
            log(f"警告：分頁 {worksheet_index + 1} 不存在，無法讀取")
            return {}
        
        sheet = spreadsheet.get_worksheet(worksheet_index)
        
        # 讀取所有資料
        log("正在讀取 Google Sheet 資料...")
        all_values = sheet.get_all_values()
        
        if not all_values or len(all_values) < 2:
            log("Google Sheet 中沒有資料")
            return {}
        
        # 第一行是標題：料號、狀態、最後檢查時間
        # 建立料號到狀態的對應字典
        part_status_map = {}
        header = [val.strip().upper() for val in all_values[0]]
        
        # 找到料號和狀態的欄位索引
        part_col_idx = None
        status_col_idx = None
        
        for idx, col_name in enumerate(header):
            if "料號" in col_name or "PART" in col_name or "ITEM" in col_name:
                part_col_idx = idx
            elif "狀態" in col_name or "STATUS" in col_name:
                status_col_idx = idx
        
        if part_col_idx is None or status_col_idx is None:
            log("警告：無法找到料號或狀態欄位，使用預設位置（A欄=料號，B欄=狀態）")
            part_col_idx = 0
            status_col_idx = 1
        
        # 讀取資料行（從第二行開始）
        for row_idx, row in enumerate(all_values[1:], start=2):
            if len(row) > max(part_col_idx, status_col_idx):
                part = str(row[part_col_idx]).strip()
                status = str(row[status_col_idx]).strip()
                if part:  # 只記錄有料號的行
                    part_status_map[part] = status
        
        log(f"從 Google Sheet 讀取到 {len(part_status_map)} 筆料號狀態")
        return part_status_map
        
    except Exception as e:
        error_msg = str(e)
        log(f"讀取 Google Sheet 失敗: {error_msg}")
        return {}

def check_part_in_google_sheet(part, part_status_map):
    """檢查料號是否在 Google Sheet 中，且狀態為 Pass 或 Condition Approved（只有這些狀態才跳過查詢）"""
    if part in part_status_map:
        status = part_status_map[part].strip()
        # 只有狀態為 Pass 或 Condition Approved 的才跳過查詢
        # 其他狀態（如 Initial、NG）仍需要查詢，因為可能需要處理
        if status.upper() in ("PASS", "CONDITION APPROVED", "APPROVED"):
            return True, status
    return False, None

def update_database(part, status, db):
    """更新資料庫"""
    db[part] = {
        'status': status,
        'last_check': datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    }
    save_database(db)

def extract_email_from_contact(contact):
    """從聯絡人資訊中提取 email 地址（支援多個 email，用分號分隔）"""
    if not contact:
        return ""
    
    # 可能的格式：
    # 1. "email1@domain.com; email2@domain.com"（多個 email 用分號分隔）
    # 2. "姓名 <email@domain.com>"
    # 3. "email@domain.com"
    # 4. "姓名 email@domain.com"
    # 5. 純文字（沒有 email）
    
    # 使用正則表達式提取所有 email
    email_pattern = r'[\w\.-]+@[\w\.-]+\.\w+'
    emails = re.findall(email_pattern, contact)
    
    if emails:
        # 如果只有一個 email，直接返回
        if len(emails) == 1:
            return emails[0]
        # 如果有多個 email，用分號分隔返回
        else:
            return "; ".join(emails)
    return ""

def send_email_to_supplier(email_account, email_password, to_emails, subject, body, cc_emails=None, progress_callback=None):
    """寄信給供應商"""
    def log(msg):
        if progress_callback:
            progress_callback(msg)
        else:
            print(msg)
    
    if not to_emails:
        log("警告：沒有收件人，跳過寄信")
        return False
    
    try:
        msg = MIMEMultipart()
        msg['From'] = email_account
        msg['To'] = to_emails if isinstance(to_emails, str) else ", ".join(to_emails)
        if cc_emails:
            msg['Cc'] = cc_emails if isinstance(cc_emails, str) else ", ".join(cc_emails)
        msg['Subject'] = subject
        msg.attach(MIMEText(body, 'html', 'utf-8'))
        
        log(f"正在寄信給: {to_emails}")
        context = ssl.create_default_context()
        with smtplib.SMTP_SSL(SMTP_SERVER, SMTP_PORT, context=context) as server:
            server.login(email_account, email_password)
            server.send_message(msg)
        
        log(f"✓ 郵件已成功寄出")
        return True
    except Exception as e:
        error_msg = str(e)
        log(f"✗ 寄信失敗: {error_msg}")
        return False

def generate_email_body(supplier_name, parts_data):
    """生成郵件內容（HTML 格式）"""
    html = f"""
    <html>
    <head>
        <meta charset="UTF-8">
        <style>
            body {{ font-family: Arial, "Microsoft YaHei", sans-serif; line-height: 1.6; }}
            table {{ border-collapse: collapse; width: 100%; margin: 20px 0; }}
            th {{ background-color: #366092; color: white; padding: 10px; text-align: left; border: 1px solid #ddd; }}
            td {{ border: 1px solid #ddd; padding: 8px; }}
            tr:nth-child(even) {{ background-color: #f2f2f2; }}
            .parts-table {{ margin: 20px 0; }}
        </style>
    </head>
    <body>
        <p>Dear Vendor 您好：</p>
        <br>
        <p>請參閱下表料件，尚未完成我司EHS系統的審核作業。</p>
        <br>
        <p>為確保後續流程順暢，請貴司務必於<strong>一週內</strong>完成此項審核。感謝您的協助與配合。</p>
        <br>
        <p>下面是表格</p>
        <table class="parts-table">
            <tr>
                <th>Gemtek Part No.</th>
                <th>Supplier Part No.</th>
                <th>HSF Approval Status</th>
                <th>Gemtek Description</th>
            </tr>
    """
    
    # 生成表格內容
    for part_data in parts_data:
        # 檢查資料長度，支援舊格式和新格式
        if len(part_data) >= 11:
            part, status, supplier, contact1, contact2, contact3, vendor_filler_email, vendor_sales_email, gemtek_part_no, supplier_part_no, gemtek_description = part_data[:11]
        elif len(part_data) >= 8:
            part, status, supplier, contact1, contact2, contact3, vendor_filler_email, vendor_sales_email = part_data[:8]
            gemtek_part_no = ""
            supplier_part_no = ""
            gemtek_description = ""
        else:
            part, status, supplier, contact1, contact2, contact3 = part_data[:6]
            gemtek_part_no = ""
            supplier_part_no = ""
            gemtek_description = ""
        
        html += f"""
            <tr>
                <td>{gemtek_part_no if gemtek_part_no else part}</td>
                <td>{supplier_part_no if supplier_part_no else ''}</td>
                <td>{status}</td>
                <td>{gemtek_description if gemtek_description else ''}</td>
            </tr>
        """
    
    html += """
        </table>
        <br>
        <p>EHS系統網址如下：</p>
        <p><a href="https://greendb.gemteks.com/">https://greendb.gemteks.com/</a></p>
        <br>
        <p>若貴司在操作上有任何問題，請聯繫以下窗口：</p>
        <table>
            <tr>
                <th>中文姓名</th>
                <th>Name</th>
                <th>分機 (Ext.)</th>
                <th>E-mail</th>
            </tr>
            <tr>
                <td>李楹榛</td>
                <td>Esa</td>
                <td>1407</td>
                <td><a href="mailto:esa_li@gemteks.com">esa_li@gemteks.com</a></td>
            </tr>
            <tr>
                <td>吳美慧</td>
                <td>Fina</td>
                <td>1443</td>
                <td><a href="mailto:fina_wu@gemteks.com">fina_wu@gemteks.com</a></td>
            </tr>
            <tr>
                <td>張雅珍</td>
                <td>Daya</td>
                <td>1258</td>
                <td><a href="mailto:daya_chang@gemteks.com">daya_chang@gemteks.com</a></td>
            </tr>
        </table>
    </body>
    </html>
    """
    return html


# === GUI 應用程式 ===
class GreenDBEHSCheckerApp:
    def __init__(self, root):
        self.root = root
        self.root.title("GreenDB EHS 檢查工具")
        
        # 自動適應螢幕大小，確保所有元素可見
        screen_width = self.root.winfo_screenwidth()
        screen_height = self.root.winfo_screenheight()
        
        # 設定視窗大小為螢幕的 75%（確保按鈕和所有元素可見）
        window_width = min(int(screen_width * 0.75), 1400)  # 最大寬度限制
        window_height = min(int(screen_height * 0.75), 900)  # 最大高度限制
        
        # 確保最小尺寸足夠顯示所有元素（包括按鈕和所有卡片）
        window_width = max(window_width, 1200)
        window_height = max(window_height, 850)  # 增加高度確保所有內容可見
        
        # 計算居中位置
        x = (screen_width - window_width) // 2
        y = (screen_height - window_height) // 2
        
        self.root.geometry(f"{window_width}x{window_height}+{x}+{y}")
        self.root.resizable(True, True)
        self.root.minsize(1000, 750)  # 最小尺寸，確保按鈕和所有卡片可見
        
        # 變數
        self.username = tk.StringVar()
        self.password = tk.StringVar()
        self.is_running = False
        self.should_stop = False  # 停止標誌
        self.driver = None
        self.log_file = None  # 日誌檔案
        self.database = load_database()  # 載入資料庫
        self.download_dir = DESKTOP_PATH  # 下載目錄（桌面）
        self.google_sheet_id = tk.StringVar()  # Google Sheet ID
        self.google_credentials_file = tk.StringVar()  # Google 服務帳號憑證檔案
        self.email_account = tk.StringVar()  # 郵件帳號
        self.email_password = tk.StringVar()  # 郵件密碼
        self.all_rows_data = []  # 儲存查詢結果，用於寄信
        
        # 設定企業風格配色（參考 gemteks.com - 藍底白字）
        self.bg_color = "#003366"  # 深藍色背景（企業網站主色）
        self.card_bg = "#004080"  # 稍淺的藍色卡片背景
        self.accent_color = "#FFFFFF"  # 白色主色調
        self.accent_color2 = "#66B3FF"  # 淺藍色強調色
        self.text_color = "#FFFFFF"  # 白色文字
        self.text_secondary = "#CCCCCC"  # 淺灰色次要文字
        self.success_color = "#4CAF50"  # 成功綠色（在藍底上更清晰）
        self.danger_color = "#FF6B6B"  # 危險紅色（在藍底上更清晰）
        self.border_color = "#0055AA"  # 邊框顏色（稍淺的藍色）
        self.hover_color = "#0055AA"  # 懸停顏色
        
        self.setup_ui()
    
    def setup_ui(self):
        # 設定視窗背景
        self.root.configure(bg=self.bg_color)
        
        # 主容器（響應式設計）
        main_container = tk.Frame(self.root, bg=self.bg_color)
        main_container.pack(fill=tk.BOTH, expand=True, padx=20, pady=20)
        
        # 配置主容器權重，確保響應式調整
        self.root.columnconfigure(0, weight=1)
        self.root.rowconfigure(0, weight=1)
        
        # 標題區域（使用 Gemtek banner 圖片）
        title_frame = tk.Frame(main_container, bg=self.bg_color, relief=tk.FLAT)
        title_frame.pack(fill=tk.X, pady=(0, 20))
        
        # 載入 Gemtek banner 圖片
        self.header_image = None
        # 嘗試多個可能的圖片位置和檔名（包含雙重副檔名的情況）
        possible_paths = [
            os.path.join(os.path.dirname(__file__), "gemtek_banner.png.png"),  # 優先：實際存在的檔案
            os.path.join(os.path.dirname(__file__), "gemtek_banner.png"),
            os.path.join(os.path.dirname(__file__), "gemtek_banner.jpg"),
            os.path.join(os.path.dirname(__file__), "gemtek_header.png"),
            os.path.join(os.path.dirname(__file__), "gemtek_header.jpg"),
            os.path.join(DESKTOP_PATH, "gemtek_banner.png.png"),
            os.path.join(DESKTOP_PATH, "gemtek_banner.png"),
            os.path.join(DESKTOP_PATH, "gemtek_banner.jpg"),
            os.path.join(DESKTOP_PATH, "gemtek_header.png"),
            os.path.join(DESKTOP_PATH, "gemtek_header.jpg"),
            os.path.join(os.path.dirname(__file__), "header.png"),
            os.path.join(os.path.dirname(__file__), "header.jpg"),
            os.path.join(os.path.dirname(__file__), "banner.png"),
            os.path.join(os.path.dirname(__file__), "banner.jpg"),
        ]
        
        header_image_path = None
        for path in possible_paths:
            if os.path.exists(path):
                header_image_path = path
                break
        
        if header_image_path and PIL_AVAILABLE:
            try:
                img = Image.open(header_image_path)
                
                # 獲取視窗寬度（動態調整）
                root_width = self.root.winfo_width()
                if root_width < 100:
                    root_width = 1200  # 預設寬度
                
                # 計算目標尺寸（拉伸填滿寬度，保持適當高度）
                target_width = max(root_width - 40, 1000)  # 減去左右 padding
                target_height = 200  # 固定高度
                
                # 拉伸圖片以填滿寬度（不保持比例，適應介面）
                img = img.resize((target_width, target_height), Image.Resampling.LANCZOS)
                self.header_image = ImageTk.PhotoImage(img)
                
                # 使用 Canvas 來疊加文字在圖片上
                header_canvas = tk.Canvas(
                    title_frame,
                    width=target_width,
                    height=target_height,
                    bg=self.bg_color,
                    highlightthickness=0
                )
                header_canvas.pack(fill=tk.X, pady=(0, 0))
                
                # 在 Canvas 上顯示圖片
                header_canvas.create_image(0, 0, anchor=tk.NW, image=self.header_image)
                
                # 在圖片中間添加文字 "EHS 系統承認檢核系統"（帶陰影效果，確保清晰可見）
                text_x = target_width // 2
                text_y = target_height // 2
                
                # 先繪製陰影（稍微偏移，深色）
                header_canvas.create_text(
                    text_x + 2,
                    text_y + 2,
                    text="EHS 系統承認檢核系統",
                    font=("Microsoft YaHei UI", 24, "bold"),
                    fill="#000000",
                    anchor=tk.CENTER
                )
                
                # 再繪製主文字（白色）
                header_canvas.create_text(
                    text_x,
                    text_y,
                    text="EHS 系統承認檢核系統",
                    font=("Microsoft YaHei UI", 24, "bold"),
                    fill="#FFFFFF",
                    anchor=tk.CENTER
                )
                
                # 綁定視窗大小改變事件，動態調整圖片大小（優化效能，減少 lag）
                self.resize_timer = None
                self.last_resize_width = target_width
                
                def resize_header(event=None):
                    # 防抖處理：延遲執行，避免頻繁重繪造成 lag
                    if self.resize_timer:
                        self.root.after_cancel(self.resize_timer)
                    
                    def do_resize():
                        if self.header_image and hasattr(self, 'header_image'):
                            try:
                                # 獲取當前視窗寬度
                                current_width = self.root.winfo_width()
                                if current_width > 100:  # 確保視窗已初始化
                                    new_width = max(current_width - 40, 1000)
                                    
                                    # 只有寬度變化超過 50px 才重新調整，減少不必要的重繪
                                    if abs(new_width - self.last_resize_width) < 50:
                                        return
                                    
                                    self.last_resize_width = new_width
                                    
                                    # 使用緩存的原始圖片，避免每次都重新打開檔案
                                    if not hasattr(self, '_original_header_image'):
                                        self._original_header_image = Image.open(header_image_path)
                                    
                                    img_resized = self._original_header_image.resize((new_width, target_height), Image.Resampling.LANCZOS)
                                    self.header_image = ImageTk.PhotoImage(img_resized)
                                    header_canvas.config(width=new_width)
                                    header_canvas.delete("all")
                                    header_canvas.create_image(0, 0, anchor=tk.NW, image=self.header_image)
                                    new_text_x = new_width // 2
                                    new_text_y = target_height // 2
                                    
                                    # 先繪製陰影
                                    header_canvas.create_text(
                                        new_text_x + 2,
                                        new_text_y + 2,
                                        text="EHS 系統承認檢核系統",
                                        font=("Microsoft YaHei UI", 24, "bold"),
                                        fill="#000000",
                                        anchor=tk.CENTER
                                    )
                                    
                                    # 再繪製主文字
                                    header_canvas.create_text(
                                        new_text_x,
                                        new_text_y,
                                        text="EHS 系統承認檢核系統",
                                        font=("Microsoft YaHei UI", 24, "bold"),
                                        fill="#FFFFFF",
                                        anchor=tk.CENTER
                                    )
                            except:
                                pass
                    
                    # 延遲 100ms 執行，避免頻繁觸發
                    self.resize_timer = self.root.after(100, do_resize)
                
                # 綁定視窗大小改變事件
                self.root.bind('<Configure>', resize_header)
                
                # 儲存 header_image_path 以便後續使用
                self.header_image_path = header_image_path
            except Exception as e:
                # 如果載入失敗，使用文字標題作為備用
                title_label = tk.Label(
                    title_frame,
                    text="GreenDB EHS 檢查工具",
                    font=("Microsoft YaHei UI", 22, "bold"),
                    bg=self.bg_color,
                    fg=self.accent_color,
                    pady=20
                )
                title_label.pack()
                
                subtitle_label = tk.Label(
                    title_frame,
                    text="自動化 EHS 料號檢查與爬蟲系統",
                    font=("Microsoft YaHei UI", 10),
                    bg=self.bg_color,
                    fg=self.text_secondary
                )
                subtitle_label.pack(pady=(0, 15))
        else:
            # 如果沒有圖片或 PIL 不可用，使用文字標題
            title_label = tk.Label(
                title_frame,
                text="GreenDB EHS 檢查工具",
                font=("Microsoft YaHei UI", 22, "bold"),
                bg=self.bg_color,
                fg=self.accent_color,
                pady=20
            )
            title_label.pack()
            
            subtitle_label = tk.Label(
                title_frame,
                text="自動化 EHS 料號檢查與爬蟲系統",
                font=("Microsoft YaHei UI", 10),
                bg=self.bg_color,
                fg=self.text_secondary
            )
            subtitle_label.pack(pady=(0, 15))
        
        # 控制按鈕區域（先創建，放在底部，確保始終可見）
        button_container = tk.Frame(main_container, bg=self.bg_color)
        button_container.pack(fill=tk.X, pady=(10, 0), side=tk.BOTTOM)
        
        # 開始執行按鈕
        self.execute_btn = tk.Button(
            button_container,
            text="▶ 開始執行",
            command=self.start_execution,
            font=("Microsoft YaHei UI", 14, "bold"),
            bg=self.success_color,
            fg="#ffffff",
            activebackground="#059669",
            activeforeground="#ffffff",
            relief=tk.FLAT,
            bd=0,
            padx=40,
            pady=18,
            cursor="hand2"
        )
        self.execute_btn.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=(0, 15))
        
        # 停止按鈕
        self.stop_btn = tk.Button(
            button_container,
            text="⏹ 停止執行",
            command=self.stop_execution,
            font=("Microsoft YaHei UI", 14, "bold"),
            bg=self.danger_color,
            fg="#ffffff",
            activebackground="#dc2626",
            activeforeground="#ffffff",
            relief=tk.FLAT,
            bd=0,
            padx=40,
            pady=18,
            state=tk.DISABLED,
            cursor="hand2"
        )
        self.stop_btn.pack(side=tk.LEFT, fill=tk.X, expand=True)
        
        # 內容區域（用於放置左右分欄，預留底部空間給按鈕）
        content_area = tk.Frame(main_container, bg=self.bg_color)
        content_area.pack(fill=tk.BOTH, expand=True, pady=(0, 10))
        
        # 左側設定區域（響應式設計，支援滾動以確保所有卡片可見）
        left_container = tk.Frame(content_area, bg=self.bg_color)
        left_container.pack(side=tk.LEFT, fill=tk.BOTH, expand=True, padx=(0, 10))
        content_area.columnconfigure(0, weight=1)  # 左側可調整
        
        # 創建可滾動的 Canvas 和 Scrollbar
        left_canvas = tk.Canvas(left_container, bg=self.bg_color, highlightthickness=0)
        left_scrollbar = tk.Scrollbar(left_container, orient="vertical", command=left_canvas.yview)
        left_frame = tk.Frame(left_canvas, bg=self.bg_color)
        
        # 綁定滾動區域
        left_frame.bind(
            "<Configure>",
            lambda e: left_canvas.configure(scrollregion=left_canvas.bbox("all"))
        )
        
        left_canvas.create_window((0, 0), window=left_frame, anchor="nw")
        left_canvas.configure(yscrollcommand=left_scrollbar.set)
        
        # 當 Canvas 大小改變時，調整內部 frame 的寬度
        def configure_canvas_width(event):
            canvas_width = event.width
            left_canvas.itemconfig(left_canvas.find_all()[0], width=canvas_width)
        
        left_canvas.bind('<Configure>', configure_canvas_width)
        
        left_canvas.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        left_scrollbar.pack(side=tk.RIGHT, fill=tk.Y)
        
        # 綁定滑鼠滾輪事件（只在左側 Canvas 區域內有效）
        def on_mousewheel(event):
            # 檢查滑鼠是否在 Canvas 區域內
            if left_canvas.winfo_containing(event.x_root, event.y_root):
                left_canvas.yview_scroll(int(-1 * (event.delta / 120)), "units")
        
        left_canvas.bind("<MouseWheel>", on_mousewheel)
        left_frame.bind("<MouseWheel>", on_mousewheel)
        
        # 登入資訊卡片（企業風格，帶邊框）
        login_card = tk.Frame(left_frame, bg=self.card_bg, relief=tk.FLAT, bd=1, highlightbackground=self.border_color, highlightthickness=1)
        login_card.pack(fill=tk.X, pady=(0, 15))
        
        login_title = tk.Label(
            login_card,
            text="登入資訊",
            font=("Microsoft YaHei UI", 12, "bold"),
            bg=self.card_bg,
            fg=self.text_color,
            anchor=tk.W
        )
        login_title.pack(fill=tk.X, padx=15, pady=(15, 10))
        
        # 帳號輸入
        tk.Label(
            login_card,
            text="EHS 登入帳號",
            font=("Microsoft YaHei UI", 9),
            bg=self.card_bg,
            fg=self.text_secondary,
            anchor=tk.W
        ).pack(fill=tk.X, padx=15, pady=(5, 2))
        
        username_entry = tk.Entry(
            login_card,
            textvariable=self.username,
            font=("Microsoft YaHei UI", 10),
            bg="#FFFFFF",
            fg="#333333",
            insertbackground=self.accent_color,
            relief=tk.SOLID,
            bd=1,
            highlightbackground=self.border_color,
            highlightthickness=1
        )
        username_entry.pack(fill=tk.X, padx=15, pady=(0, 10))
        
        # 密碼輸入
        tk.Label(
            login_card,
            text="EHS 登入密碼",
            font=("Microsoft YaHei UI", 9),
            bg=self.card_bg,
            fg=self.text_secondary,
            anchor=tk.W
        ).pack(fill=tk.X, padx=15, pady=(5, 2))
        
        password_entry = tk.Entry(
            login_card,
            textvariable=self.password,
            show="*",
            font=("Microsoft YaHei UI", 10),
            bg="#FFFFFF",
            fg="#333333",
            insertbackground=self.accent_color,
            relief=tk.SOLID,
            bd=1,
            highlightbackground=self.border_color,
            highlightthickness=1
        )
        password_entry.pack(fill=tk.X, padx=15, pady=(0, 15))
        
        # Google Sheet 設定卡片（企業風格，帶邊框）
        gsheet_card = tk.Frame(left_frame, bg=self.card_bg, relief=tk.FLAT, bd=1, highlightbackground=self.border_color, highlightthickness=1)
        gsheet_card.pack(fill=tk.X, pady=(0, 15))
        
        gsheet_title = tk.Label(
            gsheet_card,
            text="Google Sheet 設定（可選）",
            font=("Microsoft YaHei UI", 12, "bold"),
            bg=self.card_bg,
            fg=self.text_color,
            anchor=tk.W
        )
        gsheet_title.pack(fill=tk.X, padx=15, pady=(15, 10))
        
        # Google Sheet ID
        tk.Label(
            gsheet_card,
            text="Google Sheet ID",
            font=("Microsoft YaHei UI", 9),
            bg=self.card_bg,
            fg=self.text_secondary,
            anchor=tk.W
        ).pack(fill=tk.X, padx=15, pady=(5, 2))
        
        sheet_id_entry = tk.Entry(
            gsheet_card,
            textvariable=self.google_sheet_id,
            font=("Microsoft YaHei UI", 9),
            bg="#FFFFFF",
            fg="#666666",
            state='readonly',
            relief=tk.SOLID,
            bd=1,
            highlightbackground=self.border_color,
            highlightthickness=1
        )
        sheet_id_entry.pack(fill=tk.X, padx=15, pady=(0, 10))
        self.google_sheet_id.set(GOOGLE_SHEET_ID)
        
        # 憑證檔案
        tk.Label(
            gsheet_card,
            text="憑證檔案",
            font=("Microsoft YaHei UI", 9),
            bg=self.card_bg,
            fg=self.text_secondary,
            anchor=tk.W
        ).pack(fill=tk.X, padx=15, pady=(5, 2))
        
        cred_frame = tk.Frame(gsheet_card, bg=self.card_bg)
        cred_frame.pack(fill=tk.X, padx=15, pady=(0, 15))
        
        cred_entry = tk.Entry(
            cred_frame,
            textvariable=self.google_credentials_file,
            font=("Microsoft YaHei UI", 9),
            bg="#FFFFFF",
            fg="#333333",
            insertbackground=self.accent_color,
            relief=tk.SOLID,
            bd=1,
            highlightbackground=self.border_color,
            highlightthickness=1
        )
        cred_entry.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        
        cred_btn = tk.Button(
            cred_frame,
            text="選擇",
            command=self.select_credentials_file,
            font=("Microsoft YaHei UI", 9),
            bg="#FFFFFF",
            fg=self.bg_color,
            activebackground=self.accent_color2,
            activeforeground="#FFFFFF",
            relief=tk.FLAT,
            bd=0,
            padx=15,
            pady=5,
            cursor="hand2"
        )
        cred_btn.pack(side=tk.RIGHT, padx=(10, 0))
        
        # 郵件設定卡片（可選，企業風格）
        email_card = tk.Frame(left_frame, bg=self.card_bg, relief=tk.FLAT, bd=1, highlightbackground=self.border_color, highlightthickness=1)
        email_card.pack(fill=tk.X, pady=(0, 15))
        
        email_title = tk.Label(
            email_card,
            text="郵件設定（可選，用於寄信給供應商）",
            font=("Microsoft YaHei UI", 12, "bold"),
            bg=self.card_bg,
            fg=self.text_color,
            anchor=tk.W
        )
        email_title.pack(fill=tk.X, padx=15, pady=(15, 10))
        
        # 郵件帳號
        tk.Label(
            email_card,
            text="郵件帳號（發件人）",
            font=("Microsoft YaHei UI", 9),
            bg=self.card_bg,
            fg=self.text_secondary,
            anchor=tk.W
        ).pack(fill=tk.X, padx=15, pady=(5, 2))
        
        email_account_entry = tk.Entry(
            email_card,
            textvariable=self.email_account,
            font=("Microsoft YaHei UI", 9),
            bg="#FFFFFF",
            fg="#333333",
            insertbackground=self.accent_color,
            relief=tk.SOLID,
            bd=1,
            highlightbackground=self.border_color,
            highlightthickness=1
        )
        email_account_entry.pack(fill=tk.X, padx=15, pady=(0, 10))
        
        # 郵件密碼
        tk.Label(
            email_card,
            text="郵件密碼",
            font=("Microsoft YaHei UI", 9),
            bg=self.card_bg,
            fg=self.text_secondary,
            anchor=tk.W
        ).pack(fill=tk.X, padx=15, pady=(5, 2))
        
        email_password_entry = tk.Entry(
            email_card,
            textvariable=self.email_password,
            show="*",
            font=("Microsoft YaHei UI", 9),
            bg="#FFFFFF",
            fg="#333333",
            insertbackground=self.accent_color,
            relief=tk.SOLID,
            bd=1,
            highlightbackground=self.border_color,
            highlightthickness=1
        )
        email_password_entry.pack(fill=tk.X, padx=15, pady=(0, 15))
        # 右側狀態和日誌區域（響應式設計）
        right_frame = tk.Frame(content_area, bg=self.bg_color)
        right_frame.pack(side=tk.RIGHT, fill=tk.BOTH, expand=True)
        content_area.columnconfigure(1, weight=1)  # 右側可調整
        
        # 狀態卡片（企業風格）
        status_card = tk.Frame(right_frame, bg=self.card_bg, relief=tk.FLAT, bd=1, highlightbackground=self.border_color, highlightthickness=1)
        status_card.pack(fill=tk.X, pady=(0, 15))
        
        status_title = tk.Label(
            status_card,
            text="執行狀態",
            font=("Microsoft YaHei UI", 12, "bold"),
            bg=self.card_bg,
            fg=self.text_color,
            anchor=tk.W
        )
        status_title.pack(fill=tk.X, padx=15, pady=(15, 10))
        
        # 狀態標籤
        self.progress_var = tk.StringVar(value="等待執行...")
        self.progress_label = tk.Label(
            status_card,
            textvariable=self.progress_var,
            font=("Microsoft YaHei UI", 10),
            bg=self.card_bg,
            fg=self.accent_color,
            anchor=tk.W
        )
        self.progress_label.pack(fill=tk.X, padx=15, pady=(0, 10))
        
        # 進度條
        self.progress_bar = ttk.Progressbar(
            status_card,
            mode='indeterminate',
            style="Modern.Horizontal.TProgressbar"
        )
        self.progress_bar.pack(fill=tk.X, padx=15, pady=(0, 15))
        
        # 配置進度條樣式（藍底白字風格）
        style = ttk.Style()
        style.theme_use('clam')
        style.configure(
            "Modern.Horizontal.TProgressbar",
            background="#FFFFFF",
            troughcolor=self.border_color,
            borderwidth=1,
            lightcolor="#FFFFFF",
            darkcolor="#FFFFFF"
        )
        
        # 日誌區域卡片（藍底白字風格）
        log_card = tk.Frame(right_frame, bg=self.card_bg, relief=tk.FLAT, bd=1, highlightbackground=self.border_color, highlightthickness=1)
        log_card.pack(fill=tk.BOTH, expand=True)
        
        log_title = tk.Label(
            log_card,
            text="執行日誌",
            font=("Microsoft YaHei UI", 12, "bold"),
            bg=self.card_bg,
            fg=self.text_color,
            anchor=tk.W
        )
        log_title.pack(fill=tk.X, padx=15, pady=(15, 10))
        
        # 日誌文字區域
        log_frame = tk.Frame(log_card, bg=self.card_bg)
        log_frame.pack(fill=tk.BOTH, expand=True, padx=15, pady=(0, 15))
        
        self.log_text = scrolledtext.ScrolledText(
            log_frame,
            height=20,
            font=("Microsoft YaHei UI", 9),
            bg="#001F3F",
            fg="#FFFFFF",
            insertbackground="#FFFFFF",
            selectbackground="#66B3FF",
            selectforeground="#FFFFFF",
            relief=tk.SOLID,
            bd=1,
            highlightbackground=self.border_color,
            highlightthickness=1,
            wrap=tk.WORD
        )
        self.log_text.pack(fill=tk.BOTH, expand=True)
    
    def select_credentials_file(self):
        """選擇 Google 服務帳號憑證檔案"""
        filename = filedialog.askopenfilename(
            title="選擇 Google 服務帳號憑證檔案",
            filetypes=[("JSON files", "*.json"), ("All files", "*.*")]
        )
        if filename:
            self.google_credentials_file.set(filename)
    
    def log(self, message):
        """記錄日誌（同時寫入檔案和顯示在 GUI）"""
        timestamp = time.strftime("%H:%M:%S")
        log_message = f"[{timestamp}] {message}\n"
        
        # 顯示在 GUI
        self.log_text.insert(tk.END, log_message)
        self.log_text.see(tk.END)
        self.root.update_idletasks()
        
        # 寫入日誌檔案
        if self.log_file:
            try:
                self.log_file.write(log_message)
                self.log_file.flush()
            except:
                pass
    
    def update_progress(self, message):
        """更新進度"""
        self.progress_var.set(message)
        self.log(message)
        self.root.update_idletasks()
    
    def start_execution(self):
        """開始執行"""
        if self.is_running:
            messagebox.showwarning("警告", "程式正在執行中，請稍候...")
            return
        
        # 驗證輸入
        if not self.username.get() or not self.password.get():
            messagebox.showerror("錯誤", "請填入登入帳號和密碼！")
            return
        
        # 建立下載目錄
        if not os.path.exists(self.download_dir):
            os.makedirs(self.download_dir, exist_ok=True)
        
        # 建立日誌檔案
        timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        log_dir = DESKTOP_PATH
        self.log_file_path = os.path.join(log_dir, f"greendb_ehs_log_{timestamp}.txt")
        self.log_file = open(self.log_file_path, 'w', encoding='utf-8')
        self.log(f"=== GreenDB EHS 檢查工具執行日誌 ===")
        self.log(f"開始時間: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}")
        self.log(f"下載目錄: {self.download_dir}")
        self.log(f"資料庫檔案: {DB_FILE}")
        self.log(f"資料庫中已有 {len(self.database)} 筆記錄")
        self.log("=" * 50)
        
        # 在新線程中執行
        self.is_running = True
        self.should_stop = False  # 重置停止標誌
        self.execute_btn.config(state='disabled')
        self.stop_btn.config(state='normal')
        self.progress_bar.start()
        self.log_text.delete(1.0, tk.END)
        
        thread = threading.Thread(target=self.run_check, daemon=True)
        thread.start()
    
    def stop_execution(self):
        """停止執行"""
        if not self.is_running:
            return
        
        if messagebox.askyesno("確認停止", "確定要停止執行嗎？"):
            self.should_stop = True
            self.update_progress("正在停止執行...")
            self.log("使用者要求停止執行")
    
    def send_emails_to_suppliers(self, all_rows, test_mode=False):
        """按供應商分組寄信
        
        Args:
            all_rows: 所有資料列
            test_mode: 測試模式，如果為 True，則寄給發件人自己而不是供應商
        """
        if not all_rows:
            messagebox.showwarning("警告", "沒有資料需要寄信")
            return
        
        if not self.email_account.get() or not self.email_password.get():
            messagebox.showerror("錯誤", "請先設定郵件帳號和密碼")
            return
        
        # 按供應商分組
        supplier_groups = {}
        for row in all_rows:
            # 檢查 row 的長度，支援舊格式和新格式
            if len(row) >= 11:
                part, status, supplier, contact1, contact2, contact3, vendor_filler_email, vendor_sales_email, gemtek_part_no, supplier_part_no, gemtek_description = row[:11]
            elif len(row) >= 8:
                part, status, supplier, contact1, contact2, contact3, vendor_filler_email, vendor_sales_email = row[:8]
            else:
                part, status, supplier, contact1, contact2, contact3 = row[:6]
            
            if supplier not in supplier_groups:
                supplier_groups[supplier] = []
            supplier_groups[supplier].append(row)
        
        if test_mode:
            self.update_progress(f"\n【測試模式】開始寄送測試郵件給自己 ({self.email_account.get()})...")
            self.update_progress(f"將測試 {len(supplier_groups)} 個供應商的郵件內容")
        else:
            self.update_progress(f"\n開始寄信給 {len(supplier_groups)} 個供應商...")
        
        success_count = 0
        fail_count = 0
        failed_suppliers = []  # 記錄發信失敗的供應商
        
        # 測試模式下，收件人為發件人自己
        test_recipient = self.email_account.get() if test_mode else None
        
        for supplier, parts_data in supplier_groups.items():
            # 統一寄給指定信箱（暫時不依據供應商窗口信箱）
            TEST_EMAIL = "a0955195067@gmail.com"
            
            if test_mode:
                # 測試模式：寄給自己
                emails = [test_recipient]
                self.update_progress(f"\n【測試】供應商: {supplier} ({len(parts_data)} 個料號)")
            else:
                # 正常模式：統一寄給指定信箱
                emails = [TEST_EMAIL]
                self.update_progress(f"\n供應商: {supplier} ({len(parts_data)} 個料號) - 將寄送至: {TEST_EMAIL}")
            
            # 生成郵件內容
            email_body = generate_email_body(supplier, parts_data)
            if test_mode:
                subject = f"【測試】HSF 不符合通知 - {supplier} ({len(parts_data)} 個料號)"
            else:
                subject = f"HSF 不符合通知 - {supplier} ({len(parts_data)} 個料號)"
            
            # 寄信
            to_emails = ", ".join(emails)
            if send_email_to_supplier(
                self.email_account.get(),
                self.email_password.get(),
                to_emails,
                subject,
                email_body,
                progress_callback=self.update_progress
            ):
                success_count += 1
                if test_mode:
                    self.update_progress(f"✓ 【測試】{supplier}: 測試郵件已成功寄送給自己")
                else:
                    self.update_progress(f"✓ {supplier}: 已成功寄信給 {len(emails)} 個聯絡人")
            else:
                fail_count += 1
                failed_suppliers.append({
                    'supplier': supplier,
                    'parts_count': len(parts_data),
                    'emails': emails
                })
                if test_mode:
                    self.update_progress(f"✗ 【測試】{supplier}: 測試郵件寄送失敗")
                else:
                    self.update_progress(f"✗ {supplier}: 寄信失敗")
        
        # 顯示結果
        if test_mode:
            result_msg = f"測試郵件寄送完成！\n\n成功: {success_count} 個供應商\n失敗: {fail_count} 個供應商\n\n請檢查您的信箱 ({self.email_account.get()}) 確認郵件內容。"
            if success_count > 0:
                messagebox.showinfo("測試郵件完成", result_msg)
            else:
                messagebox.showerror("測試郵件失敗", result_msg)
        else:
            result_msg = f"寄信完成！\n\n成功: {success_count} 個供應商\n失敗: {fail_count} 個供應商"
            if success_count > 0:
                messagebox.showinfo("寄信完成", result_msg)
            else:
                messagebox.showerror("寄信失敗", result_msg)
            
            # 如果有失敗的供應商，發送統整郵件給寄件者
            if fail_count > 0 and failed_suppliers:
                try:
                    self.send_failure_summary_email(failed_suppliers, success_count, fail_count)
                except Exception as e:
                    self.update_progress(f"警告：發送失敗統整郵件時發生錯誤: {str(e)}")
    
    def send_failure_summary_email(self, failed_suppliers, success_count, fail_count):
        """發送發信失敗統整郵件給寄件者"""
        if not failed_suppliers:
            return
        
        try:
            # 生成失敗統整郵件內容
            html = f"""
            <html>
            <head>
                <meta charset="UTF-8">
                <style>
                    body {{ font-family: Arial, "Microsoft YaHei", sans-serif; line-height: 1.6; }}
                    table {{ border-collapse: collapse; width: 100%; margin: 20px 0; }}
                    th {{ background-color: #d32f2f; color: white; padding: 10px; text-align: left; border: 1px solid #ddd; }}
                    td {{ border: 1px solid #ddd; padding: 8px; }}
                    tr:nth-child(even) {{ background-color: #f2f2f2; }}
                </style>
            </head>
            <body>
                <h2>郵件發送失敗統整報告</h2>
                <p>您好，</p>
                <p>本次郵件發送作業已完成，但有部分供應商發信失敗，詳情如下：</p>
                <br>
                <p><strong>發送統計：</strong></p>
                <ul>
                    <li>成功：{success_count} 個供應商</li>
                    <li>失敗：{fail_count} 個供應商</li>
                </ul>
                <br>
                <p><strong>發信失敗的供應商列表：</strong></p>
                <table>
                    <tr>
                        <th>供應商名稱</th>
                        <th>料號數量</th>
                        <th>目標信箱</th>
                    </tr>
            """
            
            for failed in failed_suppliers:
                emails_str = ", ".join(failed['emails']) if isinstance(failed['emails'], list) else failed['emails']
                html += f"""
                    <tr>
                        <td>{failed['supplier']}</td>
                        <td>{failed['parts_count']}</td>
                        <td>{emails_str}</td>
                    </tr>
                """
            
            html += """
                </table>
                <br>
                <p>請檢查上述供應商的 email 地址是否正確，或聯繫系統管理員處理。</p>
            </body>
            </html>
            """
            
            # 發送統整郵件給寄件者
            subject = f"【重要】郵件發送失敗統整報告 - {fail_count} 個供應商發信失敗"
            to_email = self.email_account.get()
            
            if send_email_to_supplier(
                self.email_account.get(),
                self.email_password.get(),
                to_email,
                subject,
                html,
                progress_callback=self.update_progress
            ):
                self.update_progress(f"✓ 已發送失敗統整郵件至 {to_email}")
            else:
                self.update_progress(f"✗ 發送失敗統整郵件失敗")
        except Exception as e:
            self.update_progress(f"警告：發送失敗統整郵件時發生錯誤: {str(e)}")
    
    def run_check(self):
        """執行檢查（在背景線程中）"""
        demand_file_path = None
        was_stopped = False  # 記錄是否被停止
        try:
            # 初始化 WebDriver（使用 Selenium Manager 自動處理，參考 EHS 爬蟲系統）
            self.update_progress("正在初始化瀏覽器...")
            self.user_data_dir = None
            try:
                # 設定下載目錄為桌面
                self.driver, self.user_data_dir = initialize_driver(use_chrome=False, progress_callback=self.update_progress, download_dir=DESKTOP_PATH)
                self.update_progress("Edge 瀏覽器初始化成功")
            except Exception as e:
                self.update_progress(f"瀏覽器初始化失敗: {e}")
                raise
            
            # 步驟1：從 tools.gemteks.com 下載檔案（會自動登入該網站）
            self.update_progress("正在從 tools.gemteks.com 下載檔案...")
            try:
                demand_file_path = download_demand_summary(self.driver, self.download_dir, progress_callback=self.update_progress)
                self.update_progress(f"檔案下載完成: {demand_file_path}")
            except Exception as e:
                raise Exception(f"下載檔案失敗：{e}\n請確認網路連線正常")
            
            # 讀取料號
            self.update_progress("正在讀取下載的檔案...")
            parts = load_parts(demand_file_path, progress_callback=self.update_progress)
            self.update_progress(f"從 Excel 讀取到 {len(parts)} 個料號")
            
            # 讀取完成後刪除下載的檔案
            try:
                if os.path.exists(demand_file_path):
                    os.remove(demand_file_path)
                    self.update_progress(f"已刪除下載的檔案: {os.path.basename(demand_file_path)}")
            except Exception as e:
                self.update_progress(f"警告：無法刪除檔案 {demand_file_path}: {e}")
            
            # 過濾料號：排除以"96"開頭和18碼的料號
            self.update_progress("正在過濾料號...")
            filtered_parts = []
            filtered_96_count = 0  # 以96開頭被過濾的數量
            filtered_18len_count = 0  # 18碼被過濾的數量
            
            for part in parts:
                part_str = str(part).strip()
                
                # 檢查是否以"96"開頭
                if part_str.startswith("96"):
                    filtered_96_count += 1
                    continue
                
                # 檢查是否為18碼
                if len(part_str) == 18:
                    filtered_18len_count += 1
                    continue
                
                # 通過過濾的料號
                filtered_parts.append(part_str)
            
            parts = filtered_parts
            total_filtered = filtered_96_count + filtered_18len_count
            
            self.update_progress(f"過濾完成：")
            self.update_progress(f"  - 以'96'開頭被過濾: {filtered_96_count} 個")
            self.update_progress(f"  - 18碼被過濾: {filtered_18len_count} 個")
            self.update_progress(f"  - 總共過濾: {total_filtered} 個")
            self.update_progress(f"  - 剩餘需要處理: {len(parts)} 個料號")
            
            # 在開始查詢前，先從 Google Sheet 檢查料號狀態，統計可跳過的料號
            self.update_progress("正在從 Google Sheet 檢查料號狀態，統計可跳過的料號...")
            skipped_parts = []  # 記錄可跳過的料號
            parts_to_query = []  # 需要查詢的料號
            
            # 從 Google Sheet 讀取料號狀態
            part_status_map = {}
            if self.google_credentials_file.get():
                part_status_map = read_google_sheet_status(
                    sheet_id=GOOGLE_SHEET_ID,
                    credentials_file=self.google_credentials_file.get(),
                    progress_callback=self.update_progress,
                    worksheet_index=0
                )
            else:
                self.update_progress("警告：未設定 Google 憑證檔案，無法從 Google Sheet 讀取狀態，將查詢所有料號")
            
            # 檢查每個料號
            for part in parts:
                in_sheet, sheet_status = check_part_in_google_sheet(part, part_status_map)
                if in_sheet:
                    skipped_parts.append((part, sheet_status))
                else:
                    parts_to_query.append(part)
            
            skipped_count = len(skipped_parts)
            query_count = len(parts_to_query)
            
            self.update_progress(f"Google Sheet 檢查完成：")
            self.update_progress(f"  - 總料號數: {len(parts)}")
            self.update_progress(f"  - 可跳過（PASS/APPROVED）: {skipped_count} 個")
            self.update_progress(f"  - 需要查詢: {query_count} 個")
            if len(parts) > 0:
                self.update_progress(f"  - 效率提升: {skipped_count}/{len(parts)} = {skipped_count/len(parts)*100:.1f}% 的料號無需查詢")
            self.update_progress("")
            
            # 步驟2：登入 greendb 網站（用於後續 EHS 爬蟲）
            self.update_progress("正在登入 greendb 網站...")
            try:
                login(self.driver, self.username.get(), self.password.get(), progress_callback=self.update_progress)
                self.update_progress("greendb 登入成功")
            except Exception as e:
                raise Exception(f"登入 greendb 失敗：{e}\n請檢查帳號密碼是否正確")
            
            # 開始查詢料號
            self.update_progress("開始查詢料號...")
            all_rows = []
            
            # 先記錄跳過的料號
            for idx, (part, sheet_status) in enumerate(skipped_parts, 1):
                self.update_progress(f"[跳過 {idx}/{skipped_count}] ⏭️ {part} -> 已跳過查詢（Google Sheet 中狀態: {sheet_status}，無需重新查詢）")
            
            # 查詢需要處理的料號
            for idx, part in enumerate(parts_to_query, 1):
                # 檢查是否要求停止
                if self.should_stop:
                    was_stopped = True
                    self.update_progress("\n⚠️ 執行已停止（使用者要求）")
                    self.update_progress(f"已處理 {idx - 1}/{query_count} 個料號")
                    break
                
                try:
                    res, part_status = query_part(self.driver, part, 
                                   username=self.username.get(), 
                                   password=self.password.get(),
                                   progress_callback=self.update_progress)
                    
                    # 再次檢查停止標誌
                    if self.should_stop:
                        was_stopped = True
                        self.update_progress("\n⚠️ 執行已停止（使用者要求）")
                        self.update_progress(f"已處理 {idx}/{query_count} 個料號")
                        break
                    
                    # 更新資料庫（所有狀態都會記錄到本地資料庫）
                    if part_status:
                        update_database(part, part_status, self.database)
                        # 判斷是否會更新到 Google Sheet
                        status_upper = part_status.upper()
                        if status_upper in ("PASS", "CONDITION APPROVED", "APPROVED"):
                            self.update_progress(f"[查詢 {idx}/{query_count}] {part} -> {len(res)} 筆（狀態: {part_status}，已記錄到資料庫，將更新到 Google Sheet）")
                        else:
                            self.update_progress(f"[查詢 {idx}/{query_count}] {part} -> {len(res)} 筆（狀態: {part_status}，已記錄到本地資料庫，不更新到 Google Sheet）")
                    else:
                        self.update_progress(f"[查詢 {idx}/{query_count}] {part} -> {len(res)} 筆")
                    
                    all_rows.extend(res)
                    # 儲存資料用於寄信
                    self.all_rows_data = all_rows
                    
                except Exception as e:
                    error_msg = str(e)
                    # 如果是超時錯誤，記錄但繼續
                    if "逾時" in error_msg or "timeout" in error_msg.lower() or "alert" in error_msg.lower():
                        self.update_progress(f"[查詢 {idx}/{query_count}] 料號 {part} 失敗: 登入逾時，已嘗試重新登入")
                        # 嘗試重新查詢一次
                        try:
                            time.sleep(2)
                            res, part_status = query_part(self.driver, part, 
                                           username=self.username.get(), 
                                           password=self.password.get(),
                                           progress_callback=self.update_progress)
                            if part_status:
                                update_database(part, part_status, self.database)
                            all_rows.extend(res)
                            self.update_progress(f"[查詢 {idx}/{query_count}] {part} -> {len(res)} 筆（重試成功）")
                        except:
                            self.update_progress(f"[查詢 {idx}/{query_count}] 料號 {part} 失敗: 重試後仍失敗")
                    else:
                        self.update_progress(f"[查詢 {idx}/{query_count}] 料號 {part} 失敗: {error_msg[:100]}")
            
            if was_stopped:
                processed_count = idx - 1 if 'idx' in locals() else 0
                self.update_progress(f"\n⚠️ 執行已停止，部分結果如下：")
                self.update_progress(f"  - 總料號數: {len(parts)}")
                self.update_progress(f"  - 已跳過（PASS/APPROVED）: {skipped_count} 個")
                self.update_progress(f"  - 已查詢: {processed_count} 個")
                self.update_progress(f"  - 未查詢: {query_count - processed_count} 個")
            else:
                self.update_progress(f"\n查詢完成：")
                self.update_progress(f"  - 總料號數: {len(parts)}")
                self.update_progress(f"  - 已跳過（PASS/APPROVED）: {skipped_count} 個")
                self.update_progress(f"  - 實際查詢: {query_count} 個")
                if len(parts) > 0:
                    self.update_progress(f"  - 效率提升: 節省了 {skipped_count} 次查詢（{skipped_count/len(parts)*100:.1f}%）")
            
            # 處理資料並準備寄信
            if all_rows:
                # 儲存資料用於寄信
                self.all_rows_data = all_rows
                
                self.update_progress(f"\n共找到 {len(all_rows)} 筆需要處理的資料（HSF 不符合）")
                
                # 更新 Google Sheet 第二個分頁（供應商資料）
                if self.google_credentials_file.get():
                    self.update_progress("正在更新 Google Sheet 第二個分頁（供應商資料）...")
                    success = update_google_sheet_supplier_data(
                        all_rows,
                        sheet_id=GOOGLE_SHEET_ID,
                        credentials_file=self.google_credentials_file.get(),
                        progress_callback=self.update_progress,
                        worksheet_index=1
                    )
                    if success:
                        self.update_progress("Google Sheet 供應商資料分頁更新成功！")
                    else:
                        self.update_progress("Google Sheet 供應商資料分頁更新失敗")
                
                # 詢問是否寄信
                result_msg = f"執行完成！\n\n共找到 {len(all_rows)} 筆 HSF 不符合的料號\n\n"
                
                # 檢查是否有設定郵件
                if self.email_account.get() and self.email_password.get():
                    # 顯示明確的收件人資訊
                    result_msg += f"是否要寄信？\n\n（所有郵件將統一寄送至: a0955195067@gmail.com）"
                    if messagebox.askyesno("完成", result_msg):
                        # 詢問是測試模式還是正式寄送
                        test_result = messagebox.askyesno(
                            "選擇寄信模式",
                            "請選擇寄信模式：\n\n"
                            "【是】測試模式：寄給自己確認郵件內容\n"
                            "【否】正式模式：寄給供應商"
                        )
                        self.send_emails_to_suppliers(all_rows, test_mode=test_result)
                else:
                    messagebox.showinfo("完成", result_msg)
            else:
                self.update_progress("\n未找到任何需要處理的資料")
                messagebox.showinfo("完成", "執行完成！\n未找到任何需要處理的資料")
        
        except Exception as e:
            self.update_progress(f"執行失敗: {e}")
            messagebox.showerror("錯誤", f"執行失敗:\n{e}")
        
        finally:
            if self.driver:
                try:
                    self.driver.quit()
                    self.update_progress("瀏覽器已關閉")
                except:
                    pass
            
            # 清理臨時用戶資料目錄
            if hasattr(self, 'user_data_dir') and self.user_data_dir and os.path.exists(self.user_data_dir):
                try:
                    shutil.rmtree(self.user_data_dir, ignore_errors=True)
                    self.update_progress("已清理臨時設定檔")
                except:
                    pass
            
            # 關閉日誌檔案
            if self.log_file:
                try:
                    self.log(f"\n結束時間: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}")
                    self.log("=" * 50)
                    self.log_file.close()
                    self.update_progress(f"日誌已儲存至: {self.log_file_path}")
                except:
                    pass
            
            # 儲存資料庫
            save_database(self.database)
            self.update_progress(f"資料庫已更新，共 {len(self.database)} 筆記錄")
            
            # 更新 Google Sheet（如果已設定憑證檔案）
            # 注意：只有狀態為 Pass 或 Condition Approved 的料號才會更新到 Google Sheet
            # 其他狀態（NG、Initial 等）只存在本地資料庫，不會更新到 Google Sheet
            if self.google_credentials_file.get():
                self.update_progress("正在更新 Google Sheet（只更新 Pass/Condition Approved 狀態的料號）...")
                success = update_google_sheet(
                    self.database,
                    sheet_id=GOOGLE_SHEET_ID,
                    credentials_file=self.google_credentials_file.get(),
                    progress_callback=self.update_progress
                )
                if success:
                    self.update_progress("Google Sheet 更新成功！")
                    self.update_progress("注意：只有 Pass/Condition Approved 狀態的料號已更新到 Google Sheet")
                    self.update_progress("其他狀態（NG、Initial 等）只存在本地資料庫中")
                else:
                    self.update_progress("Google Sheet 更新失敗，但本地資料庫已儲存")
            
            self.is_running = False
            self.should_stop = False
            self.execute_btn.config(state='normal')
            self.stop_btn.config(state='disabled')
            self.progress_bar.stop()
            try:
                if was_stopped:
                    self.progress_var.set("執行已停止")
                else:
                    self.progress_var.set("執行完成")
            except:
                self.progress_var.set("執行完成")
    
    def convert_database_to_excel(self):
        """將資料庫 JSON 檔案轉換為 Excel 檔案"""
        try:
            # 檢查資料庫檔案是否存在
            if not os.path.exists(DB_FILE):
                messagebox.showerror("錯誤", f"找不到資料庫檔案:\n{DB_FILE}")
                return
            
            # 讀取資料庫
            self.update_progress("正在讀取資料庫...")
            database = load_database()
            
            if not database:
                messagebox.showwarning("警告", "資料庫為空，沒有可轉換的資料")
                return
            
            self.update_progress(f"資料庫中共有 {len(database)} 筆記錄")
            
            # 轉換為 DataFrame
            rows = []
            for part, data in database.items():
                row = {
                    '料號': part,
                    '狀態': data.get('status', ''),
                    '最後檢查時間': data.get('last_check', '')
                }
                rows.append(row)
            
            df = pd.DataFrame(rows)
            df = df.sort_values(by='料號')
            
            # 選擇輸出檔案路徑
            timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
            default_filename = f"greendb_ehs_database_export_{timestamp}.xlsx"
            default_path = os.path.join(os.path.expanduser("~"), "Desktop", default_filename)
            
            output_path = filedialog.asksaveasfilename(
                title="儲存 Excel 檔案",
                defaultextension=".xlsx",
                filetypes=[("Excel files", "*.xlsx"), ("All files", "*.*")],
                initialfile=os.path.basename(default_path),
                initialdir=os.path.dirname(default_path)
            )
            
            if not output_path:
                return
            
            self.update_progress(f"正在輸出 Excel 檔案: {output_path}")
            
            # 輸出並格式化 Excel
            try:
                from openpyxl import load_workbook
                from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
                
                # 輸出 DataFrame
                df.to_excel(output_path, index=False, engine='openpyxl')
                
                # 讀取並格式化 Excel
                wb = load_workbook(output_path)
                ws = wb.active
                
                # 設定標題行格式
                header_fill = PatternFill(start_color="366092", end_color="366092", fill_type="solid")
                header_font = Font(bold=True, color="FFFFFF", size=11)
                border = Border(
                    left=Side(style='thin'),
                    right=Side(style='thin'),
                    top=Side(style='thin'),
                    bottom=Side(style='thin')
                )
                
                # 格式化標題行
                for cell in ws[1]:
                    cell.fill = header_fill
                    cell.font = header_font
                    cell.alignment = Alignment(horizontal='center', vertical='center')
                    cell.border = border
                
                # 設定列寬
                ws.column_dimensions['A'].width = 25  # 料號
                ws.column_dimensions['B'].width = 15  # 狀態
                ws.column_dimensions['C'].width = 20  # 最後檢查時間
                
                # 格式化資料行
                for row in ws.iter_rows(min_row=2, max_row=ws.max_row):
                    for cell in row:
                        cell.alignment = Alignment(horizontal='left', vertical='center', wrap_text=True)
                        cell.border = border
                        
                        # 根據狀態設定顏色
                        if cell.column == 2:  # 狀態欄位
                            status = cell.value
                            if status in ('PASS', 'Pass', 'Condition Approved'):
                                cell.fill = PatternFill(start_color="C6EFCE", end_color="C6EFCE", fill_type="solid")
                                cell.font = Font(color="006100")
                            elif status in ('NG', 'Initial', 'NG Intial Uploaded'):
                                cell.fill = PatternFill(start_color="FFC7CE", end_color="FFC7CE", fill_type="solid")
                                cell.font = Font(color="9C0006")
                
                # 凍結標題行
                ws.freeze_panes = 'A2'
                
                # 儲存檔案
                wb.save(output_path)
                self.update_progress("Excel 檔案已格式化完成")
                
            except ImportError:
                # 如果沒有 openpyxl，使用基本方式
                df.to_excel(output_path, index=False)
                self.update_progress("注意：未安裝 openpyxl，使用基本格式輸出")
            
            self.update_progress(f"\n轉換完成！共轉換 {len(df)} 筆記錄")
            
            # 詢問是否開啟檔案
            if messagebox.askyesno("完成", 
                f"轉換完成！\n\n"
                f"共轉換 {len(df)} 筆記錄\n\n"
                f"檔案已儲存至:\n{output_path}\n\n"
                f"是否要開啟 Excel 檔案？"):
                try:
                    os.startfile(output_path)
                except:
                    self.update_progress("無法自動開啟檔案，請手動開啟")
            
        except Exception as e:
            error_msg = str(e)
            self.update_progress(f"轉換失敗: {error_msg}")
            messagebox.showerror("錯誤", f"轉換失敗:\n{error_msg}")


def main():
    root = tk.Tk()
    app = GreenDBEHSCheckerApp(root)
    root.mainloop()


if __name__ == "__main__":
    main()

