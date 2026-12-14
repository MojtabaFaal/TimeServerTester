# -*- coding: utf-8 -*-
"""Time Server Tester - bilingual, theme-aware Windows NTP utility."""
from __future__ import annotations

import atexit
import base64
import csv
import datetime as dt
import html
import io
import hashlib
import faulthandler
import ipaddress
import json
import math
import os
import queue
import re
import shutil
import socket
import struct
import subprocess
import sys
import threading
import time
import tempfile
import traceback
import tkinter as tk
import urllib.parse
import urllib.request
import webbrowser
import xml.etree.ElementTree as ET
from tkinter import filedialog, ttk
from PIL import Image, ImageDraw, ImageFont, ImageTk
import internet_connectivity

APP = "Time Server Tester"
APP_VERSION = "1.0"
DEFAULT_SERVER_LIST_URL = "https://gist.githubusercontent.com/mutin-sa/eea1c396b1e610a2da1e5550d94b0453/raw/3b49ddfb9d081682f551e3eaf04fc9a1b507d4e6/Top_Public_Time_Servers.md"
GITHACK_SERVER_LIST_URL = "https://gist.githack.com/mutin-sa/eea1c396b1e610a2da1e5550d94b0453/raw/3b49ddfb9d081682f551e3eaf04fc9a1b507d4e6/Top_Public_Time_Servers.md"
GISTCDN_SERVER_LIST_URL = "https://gistcdn.githack.com/mutin-sa/eea1c396b1e610a2da1e5550d94b0453/raw/3b49ddfb9d081682f551e3eaf04fc9a1b507d4e6/Top_Public_Time_Servers.md"
SERVER_LIST_SOURCE_URLS = {
    "builtin": DEFAULT_SERVER_LIST_URL,
    "githack": GITHACK_SERVER_LIST_URL,
    "gistcdn": GISTCDN_SERVER_LIST_URL,
}
MAX_REMOTE_LIST_BYTES = 4 * 1024 * 1024
REMOTE_FETCH_TIMEOUT = 15.0
NETWORK_PROBE_TIMEOUT = 3.0
NETWORK_PROBE_HOSTS = (
    "github.com", "gist.github.com", "gist.githubusercontent.com", "githubusercontent.com",
    "raw.githubusercontent.com", "api.github.com", "objects.githubusercontent.com",
    "codeload.github.com", "githubassets.com", "avatars.githubusercontent.com",
    "github.io", "github.blog", "githubstatus.com", "pkg.github.com",
    "gist.githack.com", "gistcdn.githack.com",
)
NETWORK_CORE_HOSTS = (
    "github.com", "gist.github.com", "gist.githubusercontent.com", "githubusercontent.com",
    "gist.githack.com", "gistcdn.githack.com",
)
# The raw Gist file is the authoritative indicator for the green/red status.
# Remaining destinations are tested one by one in this exact order in the dialog.
NETWORK_TEST_HOSTS = ("www.cloudflare.com",) + NETWORK_PROBE_HOSTS
NETWORK_PRIMARY_TARGET_ID = "__primary_server_list__"
EPOCH = 2_208_988_800
NTP_TIMEOUT = 2.5
COUNTRY_TIMEOUT = 3.5
MAX_TEST_WORKERS = 20
EVENT_QUEUE_SIZE = 512
POLL_INTERVAL_MS = 150
FILTER_DELAY_MS = 250
SYSTEM_THEME_CHECK_MS = 30_000
MAX_LOG_BYTES = 2 * 1024 * 1024
UPDATE_CHECK_INTERVAL_MS = 6 * 60 * 60 * 1000  # While the application process is running only.
UPDATE_RELEASES_URL = "https://github.com/MojtabaFaal/TimeServerTester/releases"
UPDATE_API_URL = "https://api.github.com/repos/MojtabaFaal/TimeServerTester/releases/latest"
UPDATE_TOAST_AUMID = "MojtabaFaal.TimeServerTester"
MAX_COUNTRY_CACHE_ENTRIES = 4096
AUTO_SYNC_TASK_NAME = "TimeServerTester_AutoSync"
AUTO_SYNC_STARTUP_VALUE = "TimeServerTester_AutoSync"
# SINGLE-INSTANCE POLICY: every interactive copy, regardless of its disk path,
# must acquire this same OS-wide mutex before creating the main application UI.
SINGLE_INSTANCE_MUTEX_NAME = r"Global\TimeServerTester.Singleton"
SINGLE_INSTANCE_ACTIVATION_EVENT_NAME = r"Global\TimeServerTester.Activate"

COLS = ("no", "server", "latency", "stratum", "flag", "country", "description", "sync")
# Tk renders Treeview columns left-to-right; reverse the logical order for Persian RTL.
RTL_DISPLAY_COLUMNS = tuple(reversed(COLS))
LTR_DISPLAY_COLUMNS = COLS

TEXT = {
    "window_title": {"fa": "آزمایش‌کننده سرور زمان", "en": "Time Server Tester"},
    "menu_file": {"fa": "فایل", "en": "File"},
    "menu_options": {"fa": "آپشن", "en": "Options"},
    "menu_help": {"fa": "راهنما", "en": "Help"},
    "menu_export": {"fa": "خروجی", "en": "Export"},
    "export_png": {"fa": "خروجی کل جدول نتایج به PNG", "en": "Export entire results table to PNG"},
    "export_jpg": {"fa": "خروجی کل جدول نتایج به JPG", "en": "Export entire results table to JPG"},
    "export_txt": {"fa": "خروجی کل جدول نتایج به TXT", "en": "Export entire results table to TXT"},
    "export_html": {"fa": "خروجی کل جدول نتایج به HTML", "en": "Export entire results table to HTML"},
    "export_pdf": {"fa": "خروجی کل جدول نتایج به PDF", "en": "Export entire results table to PDF"},
    "export_csv": {"fa": "خروجی کل جدول نتایج به CSV", "en": "Export entire results table to CSV"},
    "export_json": {"fa": "خروجی کل جدول نتایج به JSON", "en": "Export entire results table to JSON"},
    "export_jsonl": {"fa": "خروجی کل جدول نتایج به JSONL", "en": "Export entire results table to JSONL"},
    "export_xml": {"fa": "خروجی کل جدول نتایج به XML", "en": "Export entire results table to XML"},
    "export_yaml": {"fa": "خروجی کل جدول نتایج به YAML", "en": "Export entire results table to YAML"},
    "export_toml": {"fa": "خروجی کل جدول نتایج به TOML", "en": "Export entire results table to TOML"},
    "export_docx": {"fa": "خروجی کل جدول نتایج به DOCX", "en": "Export entire results table to DOCX"},
    "export_xlsx": {"fa": "خروجی کل جدول نتایج به XLSX", "en": "Export entire results table to XLSX"},
    "export_quality_title": {"fa": "کیفیت تصویر خروجی", "en": "Export Image Quality"},
    "export_quality_label": {"fa": "درصد کیفیت ذخیره تصویر", "en": "Image export quality (%)"},
    "export_quality_png_note": {"fa": "PNG بدون افت کیفیت است؛ این درصد میزان فشرده‌سازی فایل را تنظیم می‌کند.", "en": "PNG is lossless; this percentage controls file compression."},
    "export_quality_jpg_note": {"fa": "درصد بالاتر، کیفیت JPG بیشتر و حجم فایل بزرگ‌تر ایجاد می‌کند.", "en": "Higher percentages produce higher JPEG quality and usually larger files."},
    "export_delimiter_title": {"fa": "جداکننده فایل TXT", "en": "TXT Delimiter"},
    "export_delimiter_label": {"fa": "جداکننده ستون‌ها", "en": "Column delimiter"},
    "export_delimiter_tab": {"fa": "Tab (فاصله تب)", "en": "Tab"},
    "export_delimiter_comma": {"fa": "کاما (،)", "en": "Comma (,)"},
    "export_delimiter_semicolon": {"fa": "نقطه‌ویرگول (؛)", "en": "Semicolon (;)"},
    "export_delimiter_pipe": {"fa": "خط عمودی (|)", "en": "Vertical bar (|)"},
    "export_save": {"fa": "ذخیره خروجی", "en": "Save Export"},
    "export_cancel": {"fa": "انصراف", "en": "Cancel"},
    "export_save_dialog": {"fa": "ذخیره جدول نتایج", "en": "Save Results Table"},
    "export_success": {"fa": "فایل خروجی با موفقیت ذخیره شد.\n{path}", "en": "The export file was saved successfully.\n{path}"},
    "export_failed": {"fa": "ذخیره خروجی انجام نشد: {detail}", "en": "Could not export the results: {detail}"},
    "export_empty": {"fa": "جدولی برای خروجی گرفتن وجود ندارد. ابتدا سرورها را بارگذاری و تست کنید.", "en": "There are no result rows to export. Import and test a server list first."},
    "export_pdf_font_missing": {"fa": "فونت مناسب ویندوز برای ساخت PDF پیدا نشد. فونت Tahoma یا Arial باید روی سیستم نصب باشد.", "en": "A suitable Windows font for PDF export was not found. Tahoma or Arial must be installed."},
    "export_image_too_large": {"fa": "تعداد ردیف‌ها برای ساخت یک تصویر واحد بسیار زیاد است. لطفاً از CSV یا XLSX استفاده کنید.", "en": "Too many rows for a single image. Please use CSV or XLSX export instead."},
    "menu_import_link": {"fa": "ورود از لینک", "en": "Import from URL"},
    "menu_import_file": {"fa": "ورود از فایل", "en": "Import from File"},
    "menu_exit": {"fa": "خروج", "en": "Exit"},
    "menu_test_internet": {"fa": "تست وجود اینترنت", "en": "Test Internet Connection"},
    "menu_gridlines": {"fa": "نمایش خطوط جدول", "en": "Show Table Gridlines"},
    "menu_settings": {"fa": "تنظیمات", "en": "Settings"},
    "menu_country_filter": {"fa": "انتخاب / ممنوع", "en": "Country Allow / Block"},
    "country_filter_title": {"fa": "انتخاب / ممنوع کشورها", "en": "Country Allow / Block"},
    "country_filter_intro": {"fa": "فقط کشورهایی نمایش داده می‌شوند که در فهرست سرورهای فعلی، حداقل یک سرور زمان دارند. سرورهای کشورهای ممنوع پیش از ارسال درخواست NTP کنار گذاشته می‌شوند.", "en": "Only countries represented by at least one server in the currently loaded list are shown. Servers in blocked countries are skipped before any NTP test request is sent."},
    "country_filter_loading": {"fa": "در حال تشخیص کشور سرورهای فهرست فعلی... {done} از {total}", "en": "Discovering countries for the current server list... {done} of {total}"},
    "country_filter_ready": {"fa": "{count} کشور دارای سرور زمان پیدا شد.", "en": "Found {count} countries with time servers."},
    "country_filter_empty": {"fa": "برای سرورهای این فهرست کشور قابل تشخیصی پیدا نشد.", "en": "No country could be identified for the servers in this list."},
    "country_filter_import_first": {"fa": "ابتدا فهرست سرورهای زمان را از فایل یا اینترنت دریافت کنید.", "en": "Import a time-server list from a file or the Internet first."},
    "country_filter_busy": {"fa": "برای تغییر فیلتر کشورها، ابتدا صبر کنید تا تست جاری تمام شود.", "en": "Wait for the current test to finish before changing country filters."},
    "country_filter_allowed": {"fa": "مجاز", "en": "Allowed"},
    "country_filter_blocked": {"fa": "ممنوع", "en": "Blocked"},
    "country_filter_save": {"fa": "ذخیره", "en": "Save"},
    "country_filter_close": {"fa": "بستن", "en": "Close"},
    "country_filter_none_allowed": {"fa": "همه سرورهای فهرست مربوط به کشورهای ممنوع بودند؛ هیچ سروری برای تست باقی نماند.", "en": "All servers in the list belong to blocked countries; no servers were left to test."},
    "country_filter_military": {"fa": "نظامی و انتظامی", "en": "Military & Law Enforcement"},
    "country_filter_military_hint": {"fa": "دامنه .mil یا نام میزبان دارای بخش مستقل mod، defence/defense، army، navy یا police", "en": "The .mil namespace or a hostname with a standalone mod, defence/defense, army, navy, or police label"},
    "menu_auto_sync": {"fa": "سینک اتوماتیک", "en": "Automatic Sync"},
    "menu_update": {"fa": "آپدیت", "en": "Update"},
    "menu_about": {"fa": "درباره من", "en": "About me"},
    "update_title": {"fa": "به‌روزرسانی نرم‌افزار", "en": "Software Update"},
    "update_notify": {"fa": "اطلاع از آپدیت نرم‌افزار", "en": "Notify me about software updates"},
    "update_now": {"fa": "آپدیت نرم‌افزار", "en": "Update Software"},
    "update_checking": {"fa": "در حال بررسی نسخه‌های منتشرشده در GitHub...", "en": "Checking GitHub releases..."},
    "update_latest": {"fa": "نرم‌افزار به‌روز است. نسخه فعلی: {version}", "en": "You are up to date. Current version: {version}"},
    "update_available": {"fa": "نسخه جدید {version} منتشر شده است.", "en": "A new version {version} is available."},
    "update_no_asset": {"fa": "برای این نسخه فایل EXE در بخش Releases پیدا نشد.", "en": "No EXE asset was found in this release."},
    "update_failed": {"fa": "به‌روزرسانی انجام نشد: {detail}", "en": "Update failed: {detail}"},
    "update_confirm": {"fa": "نسخه {version} دریافت و نصب شود؟", "en": "Download and install version {version}?"},
    "update_source_mode": {"fa": "این اجرا از فایل Python است. برای دریافت فایل EXE جدید، صفحه دانلود باز می‌شود.", "en": "You are running the Python source version. The EXE download page will open."},
    "update_downloaded": {"fa": "فایل به‌روزرسانی دریافت شد. برنامه بسته می‌شود تا نسخه جدید نصب و اجرا شود.", "en": "The update is downloaded. The application will close so the new version can be installed and launched."},
    "update_offer_current": {"fa": "نسخه فعلی: {version}", "en": "Current version: {version}"},
    "update_offer_new": {"fa": "نسخه جدید: {version}", "en": "New version: {version}"},
    "update_release_notes": {"fa": "تغییرات منتشرشده در این نسخه", "en": "What's new in this release"},
    "update_release_page": {"fa": "مشاهده صفحه رسمی Releases در GitHub", "en": "View the official GitHub Releases page"},
    "update_install": {"fa": "دانلود و نصب", "en": "Download and Install"},
    "update_download_page": {"fa": "باز کردن صفحه دریافت نسخه", "en": "Open download page"},
    "update_later": {"fa": "بعداً یادآوری کن", "en": "Remind me later"},
    "update_notification_title": {"fa": "TimeServerTester – نسخه جدید", "en": "TimeServerTester – New version"},
    "update_notification_body": {"fa": "نسخه {version} منتشر شده است. برای مشاهده تغییرات و نصب کلیک کنید.", "en": "Version {version} is available. Click to view the changes and install."},
    "update_notification_click": {"fa": "برای باز کردن پنجره به‌روزرسانی کلیک کنید.", "en": "Click to open the update window."},
    "update_downloading": {"fa": "در حال دریافت فایل نسخه {version} از GitHub...", "en": "Downloading version {version} from GitHub..."},
    "update_verifying": {"fa": "در حال بررسی صحت فایل با SHA-256...", "en": "Verifying the file with SHA-256..."},
    "update_installing": {"fa": "دانلود و بررسی با موفقیت انجام شد. برنامه برای جایگزینی و اجرای نسخه جدید بسته می‌شود. در صورت نیاز پنجره UAC ویندوز را تأیید کنید.", "en": "Download and verification succeeded. The app will close so the new version can replace and relaunch it. Approve the Windows UAC prompt if required."},
    "update_no_checksum": {"fa": "فایل بررسی SHA-256 برای این نسخه در GitHub موجود نیست؛ برای امنیت، نصب خودکار انجام نمی‌شود. می‌توانید صفحه Releases را باز کنید.", "en": "The SHA-256 checksum file is missing from this GitHub release. Automatic installation is disabled for safety; you can open the Releases page."},
    "update_checksum_failed": {"fa": "صحت فایل دانلودشده تأیید نشد. نصب متوقف شد و فایل دریافت‌شده حذف شد.", "en": "The downloaded file failed SHA-256 verification. Installation was stopped and the downloaded file was deleted."},
    "update_uac_cancelled": {"fa": "درخواست دسترسی مدیر لغو شد؛ نسخه فعلی برنامه تغییری نکرد.", "en": "The administrator permission request was cancelled. The current application was not changed."},
    "update_install_failed_reverted": {"fa": "نصب نسخه جدید موفق نبود و نسخه قبلی بازیابی شد. جزئیات خطا:\n{detail}", "en": "The update could not be installed and the previous version was restored. Details:\n{detail}"},
    "update_check_interval": {"fa": "هنگامی که برنامه باز یا در Tray باشد، هر ۶ ساعت نسخه جدید بررسی می‌شود. پس از خروج کامل، هیچ بررسی پس‌زمینه‌ای انجام نمی‌شود.", "en": "While the app is open or in the system tray, updates are checked every 6 hours. No background check runs after the app fully exits."},
    "about_summary": {"fa": "ابزاری برای دریافت، آزمایش و مقایسه سرورهای عمومی زمان (NTP)، نمایش سرعت پاسخ و همگام‌سازی ساعت ویندوز.", "en": "A utility to import, test and compare public Network Time Protocol (NTP) servers, measure response time and synchronize the Windows clock."},
    "about_author": {"fa": "نویسنده: آقای مجتبی فعال", "en": "Author: Mr. Mojtaba Faal"},
    "about_chatgpt": {"fa": "همکاری هوش مصنوعی: ChatGPT در طراحی، برنامه‌نویسی، عیب‌یابی و بهبود رابط کاربری و قابلیت‌های نرم‌افزار کمک کرده است.", "en": "AI contribution: ChatGPT assisted with software design, implementation, debugging, and improvements to the user interface and features."},
    "about_version": {"fa": "نسخه: {version}", "en": "Version: {version}"},
    "import": {"fa": "بارگذاری فایل", "en": "Import TXT"},
    "download_servers": {"fa": "دریافت لیست سرورها از اینترنت", "en": "Get Server List from Internet"},
    "download_dialog_title": {"fa": "دریافت فهرست سرورها از اینترنت", "en": "Download Server List from Internet"},
    "download_builtin_option": {"fa": "Top_Public_Time_Servers.md (فهرست عمومی)", "en": "Top_Public_Time_Servers.md (Public list)"},
    "download_builtin_url": {"fa": "منبع پیش‌فرض GitHub Gist", "en": "Default GitHub Gist source"},
    "download_githack_option": {"fa": "منبع جایگزین اول (gist.githack.com)", "en": "Alternative source 1 (gist.githack.com)"},
    "download_githack_url": {"fa": "آینه اول Githack", "en": "Githack mirror 1"},
    "download_gistcdn_option": {"fa": "منبع جایگزین دوم (gistcdn.githack.com)", "en": "Alternative source 2 (gistcdn.githack.com)"},
    "download_gistcdn_url": {"fa": "آینه دوم Githack", "en": "Githack mirror 2"},
    "download_custom_option": {"fa": "استفاده از لینک دلخواه", "en": "Use a custom URL"},
    "download_custom_url": {"fa": "لینک مستقیم فایل متنی فهرست (Raw / TXT / MD)", "en": "Direct raw text server-list URL (Raw / TXT / MD)"},
    "download_start": {"fa": "دریافت و شروع تست", "en": "Download and Start Test"},
    "download_close": {"fa": "بستن", "en": "Close"},
    "download_fetching": {"fa": "در حال دریافت فهرست سرورها از اینترنت...", "en": "Downloading the server list..."},
    "download_loaded": {"fa": "تعداد {count} سرور دریافت شد؛ تست به‌صورت خودکار آغاز می‌شود.", "en": "Downloaded {count} servers; testing will start automatically."},
    "download_busy": {"fa": "اکنون عملیات دیگری در حال اجراست. پس از پایان آن دوباره تلاش کنید.", "en": "Another operation is running. Try again after it finishes."},
    "network_checking": {"fa": "در حال بررسی اتصال اینترنت و GitHub...", "en": "Checking Internet and GitHub connectivity..."},
    "network_ok": {"fa": "به اینترنت دسترسی دارید", "en": "Internet access is available"},
    "network_bad": {"fa": "به اینترنت دسترسی ندارید", "en": "No Internet access"},
    "network_details_title": {"fa": "وضعیت اتصال اینترنت", "en": "Internet Connectivity Status"},
    "network_dialog_intro": {"fa": "مقصدهای موجود در فایل اینترنت به‌صورت هم‌زمان بررسی می‌شوند. «پاسخ HTTP» به معنی پاسخ‌دادن سرور است؛ «پاسخ معتبر» یعنی وضعیت و محتوای مورد انتظار نیز تأیید شده است. تعداد تست هم‌زمان از تنظیمات قابل تغییر است.", "en": "The configured Internet endpoints are checked concurrently. ‘HTTP responded’ means the server answered; ‘Validated’ means the expected status and content also matched. Concurrency is configurable in Settings."},
    "network_col_server": {"fa": "سرور / مقصد", "en": "Server / Destination"},
    "network_col_no": {"fa": "ردیف", "en": "No."},
    "network_col_provider": {"fa": "ارائه‌دهنده", "en": "Provider"},
    "network_col_name": {"fa": "نام مقصد", "en": "Endpoint"},
    "network_col_url": {"fa": "نشانی اینترنتی", "en": "URL"},
    "network_col_category": {"fa": "دسته‌بندی", "en": "Category"},
    "network_col_result": {"fa": "نتیجه بررسی", "en": "Check Result"},
    "network_col_http": {"fa": "وضعیت HTTP", "en": "HTTP Status"},
    "network_col_elapsed": {"fa": "زمان پاسخ", "en": "Response Time"},
    "network_col_detail": {"fa": "جزئیات", "en": "Details"},
    "network_passed": {"fa": "✓ پاسخ معتبر", "en": "✓ Validated"},
    "network_http_reached": {"fa": "⚠ پاسخ HTTP؛ بررسی محتوا ناموفق", "en": "⚠ HTTP responded; validation failed"},
    "network_failed": {"fa": "✕ بدون پاسخ HTTP", "en": "✕ No HTTP response"},
    "network_ipv6_unavailable": {"fa": "— IPv6 در این شبکه در دسترس نیست", "en": "— IPv6 not available on this network"},
    "network_pending": {"fa": "در انتظار تست", "en": "Pending"},
    "network_summary_detailed": {"fa": "نتیجه: {verified} پاسخ معتبر، {reached} پاسخ HTTP از {checked} مقصد بررسی‌شده ({percent:.1f}٪). مقصدهای IPv6 غیرقابل‌دسترس مستثنا: {ignored_ipv6}. گروه‌های مستقل تأییدشده: {groups}. {status}", "en": "Result: {verified} validated responses, {reached} HTTP responses from {checked} checked destinations ({percent:.1f}%). Unavailable IPv6-only endpoints excluded: {ignored_ipv6}. Independently verified groups: {groups}. {status}"},
    "network_partial_summary": {"fa": "تست متوقف شد: {checked} از {total} مقصد بررسی شد؛ {verified} پاسخ معتبر و {reached} پاسخ HTTP دریافت شد. مقصدهای IPv6 غیرقابل‌دسترس: {ignored_ipv6}.", "en": "Test stopped: {checked} of {total} destinations checked; {verified} validated and {reached} HTTP responses received. Unavailable IPv6-only endpoints: {ignored_ipv6}."},
    "network_not_tested": {"fa": "تست نشده", "en": "Not tested"},
    "network_connected": {"fa": "✓ متصل", "en": "✓ Connected"},
    "network_disconnected": {"fa": "✕ نامتصل", "en": "✕ Not connected"},
    "network_test_button": {"fa": "تست", "en": "Test"},
    "network_test_stop": {"fa": "توقف تست", "en": "Stop Test"},
    "network_test_stopping": {"fa": "در حال توقف...", "en": "Stopping..."},
    "network_test_again": {"fa": "تست دوباره", "en": "Test Again"},
    "network_exit": {"fa": "خروج", "en": "Exit"},
    "network_progress": {"fa": "در حال تست: {done} از {total}", "en": "Testing: {done} of {total}"},
    "network_summary": {"fa": "اتصال موفق: {ok} از {total} مقصد ({percent:.1f}٪)", "en": "Connected: {ok} of {total} destinations ({percent:.1f}%)"},
    "network_primary_source": {"fa": "فایل اصلی Top_Public_Time_Servers.md", "en": "Primary Top_Public_Time_Servers.md file"},
    "network_primary_source_detail": {"fa": "برای مشاهده وضعیت همه مقصدها، دکمه «تست» را بزنید. نتیجه دریافت پاسخ HTTP از تأیید محتوای مورد انتظار جداگانه نمایش داده می‌شود.", "en": "Select Test to check all configured destinations. HTTP reachability is reported separately from expected-content validation."},
    "version": {"fa": "نسخه {version}", "en": "Version {version}"},
    "sync_action": {"fa": "↻ همگام‌سازی", "en": "↻ Sync"},
    "start_test": {"fa": "شروع تست", "en": "Start Test"},
    "force_stop_test": {"fa": "اتمام اجباری تست", "en": "Force Stop Test"},
    "force_stop_stopping": {"fa": "در حال اتمام تست...", "en": "Stopping test..."},
    "test_stopped": {"fa": "تست سرورها به درخواست کاربر متوقف شد.", "en": "Server testing was stopped by the user."},
    "language_target": {"fa": "English", "en": "فارسی"},
    "theme_button": {"fa": "قالب: {mode}", "en": "Theme: {mode}"},
    "theme_system": {"fa": "سیستم ویندوز", "en": "Windows System"},
    "theme_light": {"fa": "روشن", "en": "Light"},
    "theme_dark": {"fa": "تاریک", "en": "Dark"},
    "need_import": {"fa": "برای شروع، ابتدا فایل فهرست سرورها را Import کنید.", "en": "To begin, import a server list first."},
    "file_not_loaded": {"fa": "هنوز فایلی بارگذاری نشده است.", "en": "No file has been imported yet."},
    "admin": {"fa": "دسترسی Administrator فعال است", "en": "Administrator privileges enabled"},
    "not_admin": {"fa": "بدون دسترسی Administrator", "en": "Not running as Administrator"},
    "stats": {"fa": "کل: {total} | تست‌شده: {done} | پیشرفت: {percent:.1f}% | سالم: {good} | ناسالم: {bad}", "en": "Total: {total} | Tested: {done} | Progress: {percent:.1f}% | Online: {good} | Failed: {bad}"},
    "filter_title": {"fa": "فیلتر", "en": "Filter"},
    "filter_clear": {"fa": "پاک کردن فیلترها", "en": "Clear filters"},
    "filter_count": {"fa": "نمایش: {visible} از {total}", "en": "Showing: {visible} of {total}"},
    "col_no": {"fa": "ردیف", "en": "#"},
    "col_server": {"fa": "سرور زمان", "en": "Time Server"},
    "col_latency": {"fa": "سرعت اتصال (ms)", "en": "Response Time (ms)"},
    "col_stratum": {"fa": "لایه (Stratum)", "en": "Stratum"},
    "col_country": {"fa": "کشور", "en": "Country"},
    "col_flag": {"fa": "پرچم", "en": "Flag"},
    "col_description": {"fa": "توضیحات", "en": "Description"},
    "col_sync": {"fa": "عملیات", "en": "Action"},
    "footer_sync": {"fa": "برای همگام‌سازی ساعت ویندوز، برنامه را با دسترسی مدیر سیستم اجرا کنید.", "en": "Run this application as Administrator to synchronize Windows time."},
    "settings": {"fa": "تنظیمات", "en": "Settings"},
    "settings_title": {"fa": "تنظیمات برنامه", "en": "Application Settings"},
    "setting_language": {"fa": "زبان برنامه", "en": "Application language"},
    "language_fa": {"fa": "فارسی", "en": "Persian"},
    "language_en": {"fa": "انگلیسی", "en": "English"},
    "setting_theme": {"fa": "قالب ظاهری", "en": "Appearance"},
    "setting_concurrency": {"fa": "تعداد تست هم‌زمان سرورها", "en": "Simultaneous time-server tests"},
    "setting_internet_concurrency": {"fa": "تعداد تست هم‌زمان اتصال اینترنت", "en": "Simultaneous Internet connectivity tests"},
    "internet_concurrency_hint": {"fa": "این مقدار تعداد مقصدهایی را مشخص می‌کند که در تست وضعیت اتصال اینترنت هم‌زمان بررسی می‌شوند (۱ تا ۲۰؛ پیش‌فرض ۲۰).", "en": "Number of Internet connectivity endpoints checked at the same time (1–20; default 20)."},
    "concurrency_hint": {"fa": "این مقدار فقط برای تست سرورهای زمان است؛ عدد بالاتر ممکن است سرعت را افزایش دهد و منابع بیشتری مصرف کند.", "en": "This setting applies only to time-server tests. Higher values may be faster but use more resources."},
    "setting_main_window_percent": {"fa": "اندازه پنجره اصلی (%)", "en": "Main window size (%)"},
    "setting_internet_window_percent": {"fa": "اندازه پنجره تست اینترنت (%)", "en": "Internet test window size (%)"},
    "main_window_percent_hint": {"fa": "درصدی از عرض و ارتفاع فضای قابل استفاده نمایشگر (بدون نوار وظیفه ویندوز) که پنجره اصلی اشغال می‌کند. مقدار پیش‌فرض ۷۵٪ است.", "en": "Percentage of the usable display width and height (excluding the Windows taskbar) used by the main window. Default: 75%."},
    "internet_window_percent_hint": {"fa": "درصدی از عرض و ارتفاع فضای قابل استفاده نمایشگر (بدون نوار وظیفه ویندوز) که پنجره وضعیت اتصال اینترنت اشغال می‌کند. مقدار پیش‌فرض ۸۰٪ است.", "en": "Percentage of the usable display width and height (excluding the Windows taskbar) used by the Internet status window. Default: 80%."},
    "settings_save": {"fa": "ذخیره و اعمال", "en": "Save and Apply"},
    "settings_cancel": {"fa": "بستن", "en": "Close"},
    "settings_saved": {"fa": "تنظیمات ذخیره و اعمال شد.", "en": "Settings saved and applied."},
    "auto_sync_title": {"fa": "تنظیمات سینک اتوماتیک", "en": "Automatic Sync Settings"},
    "auto_sync_enabled": {"fa": "سینک اتوماتیک", "en": "Automatic Sync"},
    "auto_sync_minute": {"fa": "دقیقه", "en": "Minute"},
    "auto_sync_hour": {"fa": "ساعت", "en": "Hour"},
    "auto_sync_day": {"fa": "روز", "en": "Day"},
    "auto_sync_frequency": {"fa": "نوع زمان‌بندی", "en": "Schedule frequency"},
    "auto_sync_once": {"fa": "یک بار", "en": "Once"},
    "auto_sync_daily": {"fa": "روزانه", "en": "Daily"},
    "auto_sync_weekly": {"fa": "هفتگی", "en": "Weekly"},
    "auto_sync_monthly": {"fa": "ماهانه", "en": "Monthly"},
    "auto_sync_start_datetime": {"fa": "شروع در تاریخ و ساعت", "en": "Start date and time"},
    "auto_sync_start_short": {"fa": "شروع:", "en": "Start:"},
    "auto_sync_recur_every": {"fa": "تکرار هر", "en": "Recur every"},
    "auto_sync_days_unit": {"fa": "روز", "en": "day(s)"},
    "auto_sync_weeks_unit": {"fa": "هفته", "en": "week(s)"},
    "auto_sync_on": {"fa": "در روزهای", "en": "on"},
    "auto_sync_of_month": {"fa": "از ماه", "en": "of"},
    "auto_sync_start_date": {"fa": "تاریخ شروع (شمسی YYYY/MM/DD)", "en": "Start date (Gregorian YYYY-MM-DD)"},
    "auto_sync_start_time": {"fa": "ساعت شروع (HH:MM)", "en": "Start time (HH:MM)"},
    "auto_sync_weekdays": {"fa": "ایام هفته", "en": "Days of week"},
    "auto_sync_monday": {"fa": "دوشنبه", "en": "Monday"},
    "auto_sync_tuesday": {"fa": "سه‌شنبه", "en": "Tuesday"},
    "auto_sync_wednesday": {"fa": "چهارشنبه", "en": "Wednesday"},
    "auto_sync_thursday": {"fa": "پنجشنبه", "en": "Thursday"},
    "auto_sync_friday": {"fa": "جمعه", "en": "Friday"},
    "auto_sync_saturday": {"fa": "شنبه", "en": "Saturday"},
    "auto_sync_sunday": {"fa": "یکشنبه", "en": "Sunday"},
    "auto_sync_month": {"fa": "ماه", "en": "Month"},
    "auto_sync_month_day": {"fa": "روز ماه", "en": "Day of month"},
    "auto_sync_expiry": {"fa": "تاریخ انقضاء", "en": "Expiration date"},
    "auto_sync_expiry_enable": {"fa": "فعال‌سازی تاریخ انقضاء", "en": "Set an expiration date"},
    "auto_sync_repeat_count": {"fa": "تعداد تکرار", "en": "Repeat count"},
    "auto_sync_repeat_hint": {"fa": "عدد صفر یعنی بدون محدودیت؛ عددهای دیگر حداکثر تعداد دفعات اجرای سینک هستند.", "en": "Zero means unlimited. Any other value is the maximum total number of sync attempts."},
    "auto_sync_perform_when": {"fa": "وظیفه انجام شود در", "en": "Run task"},
    "auto_sync_advanced": {"fa": "تنظیمات پیشرفته", "en": "Advanced settings"},
    "auto_sync_trigger_schedule": {"fa": "توسط برنامه‌ریزی", "en": "On schedule"},
    "auto_sync_trigger_boot": {"fa": "هنگام راه‌اندازی ویندوز", "en": "When Windows starts"},
    "auto_sync_trigger_logon": {"fa": "در استارتاپ ویندوز (ورود کاربر)", "en": "At Windows startup (user sign-in)"},
    "auto_sync_trigger_idle": {"fa": "موقعی که سیستم بیکار است", "en": "When the system is idle"},
    "auto_sync_date_hint": {"fa": "در رابط فارسی تاریخ‌ها با تقویم جلالی و قالب YYYY/MM/DD و در رابط انگلیسی با تقویم میلادی نمایش داده می‌شوند؛ ساعت ۲۴ ساعته HH:MM است. برای اجرای یک‌باره، زمان شروع باید در آینده باشد.", "en": "Persian mode displays Jalali dates (YYYY/MM/DD); English mode displays Gregorian dates (YYYY-MM-DD). Time uses 24-hour HH:MM. A one-time task must start in the future."},
    "auto_sync_mode_hint": {"fa": "در حالت برنامه‌ریزی، تناوب یک‌باره/روزانه/هفتگی/ماهانه اعمال می‌شود. در سه حالت دیگر، رویداد ویندوز محرک اجراست و تاریخ شروع و انقضاء همچنان اعمال می‌شوند.", "en": "In On schedule mode, Once/Daily/Weekly/Monthly controls the recurrence. The other modes use the selected Windows event; start and expiration dates still apply."},
    "auto_sync_invalid_date": {"fa": "تاریخ واردشده در تقویم جلالی معتبر نیست؛ تاریخ را با قالب سال/ماه/روز وارد کنید.", "en": "Invalid Gregorian date. Use YYYY-MM-DD."},
    "auto_sync_invalid_time": {"fa": "ساعت نامعتبر است؛ از قالب ۲۴ ساعته HH:MM استفاده کنید.", "en": "Invalid time. Use 24-hour HH:MM."},
    "auto_sync_expiry_before_start": {"fa": "تاریخ انقضاء نمی‌تواند قبل از تاریخ شروع باشد.", "en": "The expiration date cannot be earlier than the start date."},
    "auto_sync_weekday_required": {"fa": "برای زمان‌بندی هفتگی حداقل یک روز هفته را انتخاب کنید.", "en": "Select at least one weekday for a weekly schedule."},
    "auto_sync_month_day_invalid": {"fa": "روز انتخاب‌شده در ماه موردنظر وجود ندارد.", "en": "The selected day does not exist in the chosen month."},
    "auto_sync_count_invalid": {"fa": "تعداد تکرار باید عددی بین صفر تا ۹۹۹۹۹ باشد.", "en": "Repeat count must be a number between 0 and 99999."},
    "auto_sync_expired": {"fa": "تاریخ انقضاء سینک اتوماتیک به پایان رسیده است.", "en": "The automatic-sync expiration date has passed."},
    "auto_sync_count_complete": {"fa": "تعداد اجرای تعیین‌شده سینک اتوماتیک به پایان رسیده است.", "en": "The configured automatic-sync run count has been reached."},
    "reset_cleanup_wait": {"fa": "در حال حذف کامل وظایف زمان‌بندی‌شده و راه‌اندازی خودکار ویندوز...", "en": "Removing scheduled tasks and Windows startup entries..."},
    "reset_cleanup_failed": {"fa": "بازنشانی انجام نشد؛ حذف وظایف سینک اتوماتیک کامل نشد: {detail}", "en": "Settings were not reset because automatic-sync task cleanup failed: {detail}"},
    "auto_sync_schedule_summary": {"fa": "{mode}؛ شروع: {start}", "en": "{mode}; starts: {start}"},
    "auto_sync_save": {"fa": "ذخیره", "en": "Save"},
    "auto_sync_calendar_title": {"fa": "انتخاب تاریخ", "en": "Select Date"},
    "auto_sync_hint": {"fa": "برای فعال‌سازی یا تغییر وظیفه زمان‌بندی‌شده، برنامه را با دسترسی مدیر اجرا کنید. Task Scheduler ویندوز اجرای وظیفه را مدیریت می‌کند.", "en": "Run the app as Administrator to create or change the scheduled task. Windows Task Scheduler manages execution."},
    "auto_sync_status_on": {"fa": "سینک اتوماتیک: روشن | هر {interval}", "en": "Automatic Sync: ON | every {interval}"},
    "auto_sync_status_off": {"fa": "سینک اتوماتیک: خاموش | هر {interval}", "en": "Automatic Sync: OFF | every {interval}"},
    "auto_sync_tray_on": {"fa": "سینک اتوماتیک: روشن | هر {interval}", "en": "Automatic Sync: ON | every {interval}"},
    "auto_sync_tray_off": {"fa": "سینک اتوماتیک: خاموش | هر {interval}", "en": "Automatic Sync: OFF | every {interval}"},
    "auto_sync_interval": {"fa": "{days} روز، {hours} ساعت، {minutes} دقیقه", "en": "{days} day(s), {hours} hour(s), {minutes} minute(s)"},
    "auto_sync_setup_wait": {"fa": "در حال ثبت زمان‌بندی در Windows Task Scheduler...", "en": "Registering the schedule in Windows Task Scheduler..."},
    "auto_sync_wait_before_exit": {"fa": "لطفاً تا پایان ثبت یا حذف زمان‌بندی سینک اتوماتیک صبر کنید؛ سپس برنامه را ببندید.", "en": "Please wait for automatic-sync schedule registration or removal to finish before exiting."},
    "auto_sync_setup_failed": {"fa": "تنظیم سینک اتوماتیک انجام نشد: {detail}", "en": "Could not configure automatic sync: {detail}"},
    "auto_sync_admin_required": {"fa": "برای فعال‌سازی سینک اتوماتیک، ابتدا اجرای عادی برنامه را از Tray به‌طور کامل Exit کنید؛ سپس برنامه را با Run as administrator و با همان حساب ویندوز اجرا کنید تا Task برای همان حساب ثبت شود.", "en": "To enable automatic sync, first fully Exit the normal app instance from the Tray, then relaunch it as Administrator under the same Windows account so the scheduled task is registered for that account."},
    "auto_sync_invalid_interval": {"fa": "فاصله زمانی باید حداقل یک دقیقه و حداکثر ۳۱ روز باشد.", "en": "The interval must be at least 1 minute and no more than 31 days."},
    "auto_sync_success_notification": {"fa": "سینک ساعت با سرور {host} با موفقیت انجام شد.", "en": "Time synchronization with {host} completed successfully."},
    "auto_sync_failure_notification": {"fa": "سینک اتوماتیک با سرور {host} ناموفق بود: {detail}", "en": "Automatic sync with {host} failed: {detail}"},
    "auto_sync_no_server": {"fa": "در Control Panel هیچ سرور زمان معتبری انتخاب نشده است.", "en": "No valid Windows Internet Time server is selected in Control Panel."},
    "reset_settings": {"fa": "بازنشانی تنظیمات", "en": "Reset Settings"},
    "reset_confirm": {"fa": "تنظیمات ذخیره‌شده حذف و برنامه به حالت اولیه بازگردد؟ زبان بر اساس تنظیمات منطقه‌ای ویندوز انتخاب می‌شود؛ قالب سیستم و ۲۰ تست هم‌زمان برای هر دو نوع تست فعال خواهد بود.", "en": "Delete saved settings and restore defaults? The app language will be detected from Windows regional settings; System theme and 20 concurrent workers for both test types will be used."},
    "reset_done": {"fa": "تنظیمات به حالت اولیه بازگشت. فایل تنظیمات حذف شد و در اجرای بعدی دوباره ساخته می‌شود.", "en": "Settings were reset. The settings file was removed and will be recreated on the next launch."},
    "tray_open": {"fa": "باز شدن", "en": "Open"},
    "tray_language": {"fa": "تغییر زبان", "en": "Change language"},
    "tray_exit": {"fa": "خروج", "en": "Exit"},
    "tray_unavailable_keep_open": {"fa": "آیکون System Tray در دسترس نیست؛ برای جلوگیری از پنهان‌شدن برنامه، پنجره باز می‌ماند.", "en": "The system tray is unavailable, so the main window will remain open."},
    "already_running": {"fa": "برنامه از قبل در حال اجراست. لطفاً آیکون آن را در System Tray بررسی کنید.", "en": "Time Server Tester is already running. Check the system tray."},
    "exit": {"fa": "خروج", "en": "Exit"},
    "text_files": {"fa": "فایل‌های متنی", "en": "Text files"},
    "all_files": {"fa": "همه فایل‌ها", "en": "All files"},
    "choose_server_file": {"fa": "انتخاب فایل فهرست سرورها", "en": "Select server list file"},
    "loaded_file": {"fa": "{name} | {count} سرور", "en": "{name} | {count} servers"},
    "ok": {"fa": "OK", "en": "OK"},
    "unknown_country": {"fa": "نامشخص", "en": "Unknown"},
    "pending_country": {"fa": "در حال تشخیص...", "en": "Looking up..."},
    "sync_menu": {"fa": "همگام‌سازی با این سرور", "en": "Sync with this server"},
    "copy_one_menu": {"fa": "کپی آدرس این سرور", "en": "Copy this server address"},
    "copy_healthy_menu": {"fa": "کپی آدرس سرورهای سالم", "en": "Copy healthy server addresses"},
    "copy_table_menu": {"fa": "کپی کل جدول", "en": "Copy entire table"},
    "sync_title": {"fa": "همگام‌سازی ساعت ویندوز", "en": "Windows Time Sync"},
    "sync_running": {"fa": "در حال همگام‌سازی با {host} ...", "en": "Synchronizing with {host} ..."},
    "cancel": {"fa": "لغو عملیات", "en": "Cancel"},
    "cancel_running": {"fa": "در حال لغو عملیات و توقف فرمان جاری...", "en": "Cancelling and stopping the current command..."},
    "sync_result_title": {"fa": "نتیجه همگام‌سازی", "en": "Synchronization Result"},
    "sync_failed_title": {"fa": "همگام‌سازی انجام نشد", "en": "Synchronization Failed"},
    "sync_success_title": {"fa": "همگام‌سازی با موفقیت انجام شد", "en": "Synchronization Completed Successfully"},
    "time_before": {"fa": "زمان سیستم قبل از همگام‌سازی: {value}", "en": "System time before sync: {value}"},
    "time_after": {"fa": "زمان سیستم پس از همگام‌سازی: {value}", "en": "System time after sync: {value}"},
    "time_diff": {"fa": "میزان اصلاح ساعت سیستم: {value}", "en": "System clock adjustment: {value}"},
    "server_label": {"fa": "سرور: {host}", "en": "Server: {host}"},
    "control_panel_updated": {"fa": "فیلد سرور در پنل کنترل نیز به‌روزرسانی شد.", "en": "The Internet Time Server field in Control Panel was also updated."},
    "control_panel_warning": {"fa": "همگام‌سازی موفق بود، اما تغییر فیلد سرور در پنل کنترل تأیید نشد: {detail}", "en": "Time sync succeeded, but the Control Panel Server field could not be verified: {detail}"},
    "file_loaded_info": {"fa": "فایل بارگذاری شد. اکنون دکمه شروع تست را بزنید.", "en": "File imported. Select Start Test to continue."},
    "healthy_copied": {"fa": "آدرس {count} سرور سالم کپی شد.", "en": "Copied {count} healthy server address(es)."},
    "table_copied": {"fa": "اطلاعات جدول کپی شد.", "en": "Table data copied."},
    "select_server": {"fa": "ابتدا یک سرور را انتخاب کنید.", "en": "Select a server first."},
    "right_click_row": {"fa": "ابتدا روی ردیف یک سرور راست‌کلیک کنید.", "en": "Right-click a server row first."},
    "busy_import": {"fa": "ابتدا اجازه دهید عملیات جاری تمام شود.", "en": "Wait for the current operation to finish first."},
    "busy_test": {"fa": "یک عملیات قبلی هنوز در حال اجراست.", "en": "Another operation is still running."},
    "confirm_failed_server": {"fa": "این سرور در تست اولیه پاسخ نداده است. با این حال Sync امتحان شود؟", "en": "This server did not respond during the initial test. Try synchronization anyway?"},
    "yes": {"fa": "بله", "en": "Yes"},
    "no": {"fa": "خیر", "en": "No"},
    "file_loaded_title": {"fa": "فایل بارگذاری شد", "en": "File Imported"},
    "error_title": {"fa": "خطا", "en": "Error"},
    "warning_title": {"fa": "هشدار", "en": "Warning"},
    "info_title": {"fa": "اطلاعات", "en": "Information"},
}

COUNTRY_NAMES_FA = {
    "IR": "ایران", "US": "ایالات متحده آمریکا", "GB": "بریتانیا", "DE": "آلمان",
    "FR": "فرانسه", "IT": "ایتالیا", "ES": "اسپانیا", "NL": "هلند", "BE": "بلژیک",
    "CH": "سوئیس", "AT": "اتریش", "SE": "سوئد", "NO": "نروژ", "FI": "فنلاند",
    "DK": "دانمارک", "PL": "لهستان", "CZ": "چک", "RU": "روسیه", "TR": "ترکیه",
    "AE": "امارات متحده عربی", "SA": "عربستان سعودی", "QA": "قطر", "IN": "هند",
    "PK": "پاکستان", "BD": "بنگلادش", "JP": "ژاپن", "CN": "چین", "KR": "کره جنوبی",
    "SG": "سنگاپور", "HK": "هنگ‌کنگ", "AU": "استرالیا", "NZ": "نیوزیلند",
    "CA": "کانادا", "BR": "برزیل", "MX": "مکزیک", "ZA": "آفریقای جنوبی", "EG": "مصر",
    "IL": "اسرائیل", "UA": "اوکراین", "RO": "رومانی", "BG": "بلغارستان", "GR": "یونان",
    "PT": "پرتغال", "IE": "ایرلند", "IS": "ایسلند", "LU": "لوکزامبورگ", "TH": "تایلند",
    "MY": "مالزی", "ID": "اندونزی", "VN": "ویتنام",
    "AM": "ارمنستان", "CL": "شیلی", "MD": "مولداوی", "TW": "تایوان",
    "AL": "آلبانی", "AR": "آرژانتین", "AZ": "جمهوری آذربایجان", "BY": "بلاروس",
    "CY": "قبرس", "EE": "استونی", "GE": "گرجستان", "GH": "غنا", "KE": "کنیا",
    "KZ": "قزاقستان", "LT": "لیتوانی", "LV": "لتونی", "NG": "نیجریه",
    "PE": "پرو", "RS": "صربستان", "SI": "اسلوونی", "SK": "اسلواکی",
    "CO": "کلمبیا", "HR": "کرواسی", "HU": "مجارستان",
}

DEFAULT_ERROR_CATALOG = {
    "schema_version": 1,
    "errors": {
        "file_read_failed": {"fa": "خواندن فایل ناموفق بود: {detail}", "en": "Could not read the file: {detail}"},
        "remote_invalid_url": {"fa": "لینک واردشده معتبر نیست. فقط نشانی‌های HTTP و HTTPS پذیرفته می‌شوند.", "en": "The supplied URL is invalid. Only HTTP and HTTPS URLs are supported."},
        "remote_fetch_failed": {"fa": "دریافت فهرست از اینترنت ناموفق بود: {detail}", "en": "Could not download the server list: {detail}"},
        "remote_fetch_timeout": {"fa": "مهلت دریافت فایل از اینترنت به پایان رسید.", "en": "The remote download timed out."},
        "remote_too_large": {"fa": "حجم صفحه یا فایل بیشتر از حد مجاز ۴ مگابایت است.", "en": "The remote page or file exceeds the 4 MB limit."},
        "remote_no_servers": {"fa": "در فایل متنی دریافت‌شده هیچ آدرس سرور زمان معتبری پیدا نشد.", "en": "No valid time-server addresses were found in the downloaded text file."},
        "remote_not_text": {"fa": "این نشانی نسخه متنی خام نیست یا پاسخ HTML/فایل غیرمتنی دریافت شد. لینک مستقیم Raw یا فایل TXT/MD را وارد کنید.", "en": "This URL did not return raw text. HTML pages and non-text files are rejected. Use a direct Raw, TXT, or MD URL."},
        "remote_text_decode_failed": {"fa": "محتوای دریافتی متن قابل‌خواندن نیست یا رمزگذاری آن پشتیبانی نمی‌شود.", "en": "The downloaded content is not readable text or uses an unsupported encoding."},
        "network_primary_source_failed": {"fa": "دریافت فایل اصلی فهرست سرورها برای تأیید اینترنت ناموفق بود: {detail}", "en": "Could not download the primary server-list file to verify Internet access: {detail}"},
        "network_probe_failed": {"fa": "بررسی اتصال مقصد ناموفق بود: {detail}", "en": "The destination connectivity check failed: {detail}"},
        "network_config_failed": {"fa": "خواندن فهرست مقصدهای تست اینترنت ناموفق بود: {detail}", "en": "Could not load the Internet test endpoint list: {detail}"},
        "github_connectivity_failed": {"fa": "اتصال به اینترنت یا بعضی از دامنه‌های اصلی GitHub برقرار نیست: {detail}", "en": "Internet or access to one or more important GitHub domains is unavailable: {detail}"},
        "file_empty": {"fa": "هیچ آدرس سروری در فایل پیدا نشد.", "en": "No server addresses were found in the file."},
        "file_import_needed": {"fa": "ابتدا یک فایل TXT حاوی سرورها را بارگذاری کنید.", "en": "Import a TXT file containing server addresses first."},
        "dns_error": {"fa": "نام میزبان یا پاسخ DNS معتبر نیست: {detail}", "en": "Invalid host name or DNS lookup failed: {detail}"},
        "network_timeout": {"fa": "در مهلت مقرر پاسخی از سرور دریافت نشد (Timeout).", "en": "No response was received from the server before the timeout."},
        "network_error": {"fa": "خطای شبکه یا ارتباط UDP روی پورت 123: {detail}", "en": "Network or UDP port 123 error: {detail}"},
        "short_ntp_response": {"fa": "پاسخ NTP ناقص است.", "en": "The NTP response is incomplete."},
        "invalid_ntp_response": {"fa": "پاسخ معتبر NTP دریافت نشد.", "en": "The server returned an invalid NTP response."},
        "unsynchronized": {"fa": "سرور در وضعیت همگام‌نشده (Unsynchronized) است.", "en": "The server is in an unsynchronized state."},
        "kiss_death": {"fa": "سرور درخواست را رد کرد (Kiss-o'-Death: {detail}).", "en": "The server rejected the request (Kiss-o'-Death: {detail})."},
        "invalid_stratum": {"fa": "مقدار Stratum نامعتبر است: {detail}", "en": "Invalid Stratum value: {detail}"},
        "unknown_test_error": {"fa": "خطای پیش‌بینی‌نشده هنگام تست سرور: {detail}", "en": "Unexpected error while testing the server: {detail}"},
        "sync_windows_only": {"fa": "همگام‌سازی ساعت فقط در ویندوز پشتیبانی می‌شود.", "en": "Time synchronization is supported on Windows only."},
        "admin_required": {"fa": "دسترسی Administrator لازم است. برنامه را با Run as administrator اجرا کنید.", "en": "Administrator privileges are required. Run the application as Administrator."},
        "command_timeout": {"fa": "فرمان ویندوز پس از پایان مهلت متوقف شد.", "en": "The Windows command timed out and was stopped."},
        "sync_cancelled": {"fa": "عملیات همگام‌سازی توسط کاربر لغو شد.", "en": "Synchronization was cancelled by the user."},
        "w32tm_config_failed": {"fa": "تنظیم سرور در Windows Time ناموفق بود: {detail}", "en": "Could not configure the Windows Time server: {detail}"},
        "service_config_failed": {"fa": "تنظیم سرویس Windows Time ناموفق بود: {detail}", "en": "Could not configure the Windows Time service: {detail}"},
        "service_query_failed": {"fa": "بررسی وضعیت سرویس Windows Time ناموفق بود: {detail}", "en": "Could not query the Windows Time service: {detail}"},
        "service_start_failed": {"fa": "شروع سرویس Windows Time ناموفق بود: {detail}", "en": "Could not start the Windows Time service: {detail}"},
        "service_start_timeout": {"fa": "سرویس Windows Time در مهلت مقرر اجرا نشد.", "en": "The Windows Time service did not start before the deadline."},
        "resync_failed": {"fa": "Windows Time همگام‌سازی را نپذیرفت: {detail}", "en": "Windows Time rejected the synchronization request: {detail}"},
        "sync_verify_failed": {"fa": "فرمان همگام‌سازی اجرا شد، اما منبع فعال Windows Time با سرور انتخاب‌شده تأیید نشد: {detail}", "en": "The resync command ran, but the active Windows Time source could not be verified against the selected server: {detail}"},
        "control_panel_failed": {"fa": "همگام‌سازی انجام شد، اما فیلد Server در Control Panel به‌روزرسانی نشد: {detail}", "en": "Synchronization completed, but the Control Panel Server field was not updated: {detail}"},
        "settings_read_failed": {"fa": "خواندن تنظیمات ناموفق بود؛ تنظیمات پیش‌فرض استفاده می‌شود: {detail}", "en": "Could not read settings; defaults will be used: {detail}"},
        "settings_write_failed": {"fa": "ذخیره تنظیمات ناموفق بود: {detail}", "en": "Could not save settings: {detail}"},
        "error_catalog_failed": {"fa": "خواندن فایل پیام‌های خطا ناموفق بود؛ پیام‌های پیش‌فرض استفاده می‌شوند: {detail}", "en": "Could not read the error catalog; built-in messages will be used: {detail}"},
        "worker_failed": {"fa": "خطای داخلی در Thread پردازش: {detail}", "en": "Internal worker-thread error: {detail}"},
        "ui_event_failed": {"fa": "خطا هنگام به‌روزرسانی رابط برنامه: {detail}", "en": "An error occurred while updating the user interface: {detail}"},
        "sync_worker_failed": {"fa": "خطای اجرای Thread همگام‌سازی: {detail}", "en": "Synchronization worker-thread error: {detail}"},
        "country_lookup_failed": {"fa": "تشخیص کشور سرور انجام نشد؛ مقدار نامشخص نمایش داده می‌شود.", "en": "Country lookup failed; the country will be shown as Unknown."},
        "clipboard_failed": {"fa": "کپی اطلاعات در حافظه موقت ویندوز ناموفق بود: {detail}", "en": "Could not copy the data to the clipboard: {detail}"},
        "app_unexpected": {"fa": "خطای پیش‌بینی‌نشده برنامه: {detail}", "en": "Unexpected application error: {detail}"},
        "app_crash": {"fa": "برنامه با خطای پیش‌بینی‌نشده مواجه شد: {detail}", "en": "The application encountered an unexpected crash: {detail}"},
        "shutdown_thread_timeout": {"fa": "بعضی پردازه‌های پس‌زمینه تا پایان مهلت خروج متوقف نشدند: {detail}", "en": "Some background workers did not stop before the shutdown deadline: {detail}"},
    },
}

_ACTIVE_PROCESSES: set[subprocess.Popen] = set()
_ACTIVE_PROCESSES_LOCK = threading.Lock()
_COUNTRY_CACHE: dict[str, dict[str, str]] = {}
_COUNTRY_HOST_CACHE: dict[str, dict[str, str]] = {}
_COUNTRY_CACHE_LOCK = threading.Lock()
ERROR_CATALOG = DEFAULT_ERROR_CATALOG


def app_directory() -> str:
    """Return the directory beside the EXE, or beside the Python source file."""
    if getattr(sys, "frozen", False):
        return os.path.dirname(os.path.abspath(sys.executable))
    return os.path.dirname(os.path.abspath(__file__))


def resource_path(filename: str) -> str:
    root = getattr(sys, "_MEIPASS", app_directory())
    return os.path.join(root, filename)


APP_DIR = app_directory()
SETTINGS_PATH = os.path.join(APP_DIR, "settings.json")
ERROR_CATALOG_PATH = os.path.join(APP_DIR, "error_messages.json")
ERROR_LOG_PATH = os.path.join(APP_DIR, "error_log.txt")
CRASH_TRACEBACK_PATH = os.path.join(APP_DIR, "crash_traceback.txt")
AUTO_SYNC_RESULT_PATH = os.path.join(APP_DIR, "auto_sync_result.json")
_SETTINGS_RECOVERY_ERROR: str | None = None
_CRASH_TRACEBACK_HANDLE = None


def _raw_log(code: str, detail: str = "") -> None:
    """Append a timestamped bilingual diagnostic with a bounded log size."""
    try:
        os.makedirs(APP_DIR, exist_ok=True)
        if os.path.isfile(ERROR_LOG_PATH) and os.path.getsize(ERROR_LOG_PATH) > MAX_LOG_BYTES:
            backup = ERROR_LOG_PATH + ".1"
            try:
                if os.path.exists(backup):
                    os.remove(backup)
                os.replace(ERROR_LOG_PATH, backup)
            except OSError:
                with open(ERROR_LOG_PATH, "w", encoding="utf-8") as reset_file:
                    reset_file.write("Time Server Tester - Error Log\n")
        errors = DEFAULT_ERROR_CATALOG["errors"]
        item = errors.get(code, errors["app_unexpected"])
        safe_detail = str(detail).replace("\r", " ").replace("\n", " | ")[:3000]
        try:
            fa = item["fa"].format(detail=safe_detail or "-")
            en = item["en"].format(detail=safe_detail or "-")
        except Exception:
            fa, en = str(item.get("fa", code)), str(item.get("en", code))
        stamp = dt.datetime.now().astimezone().isoformat(timespec="seconds")
        line = f"[{stamp}] [{code}] FA: {fa} | EN: {en}"
        with open(ERROR_LOG_PATH, "a", encoding="utf-8") as log_file:
            log_file.write(line + "\n")
    except Exception:
        # Logging must never crash the application or its worker threads.
        pass


def _ensure_log_file() -> None:
    try:
        os.makedirs(APP_DIR, exist_ok=True)
        if not os.path.exists(ERROR_LOG_PATH):
            with open(ERROR_LOG_PATH, "w", encoding="utf-8") as log_file:
                log_file.write("Time Server Tester - Error Log\n")
    except Exception:
        pass


def _install_crash_logging() -> None:
    """Persist uncaught Python/thread exceptions and native fatal tracebacks."""
    global _CRASH_TRACEBACK_HANDLE

    def main_exception_hook(exc_type, exc_value, exc_tb):
        details = "".join(traceback.format_exception(exc_type, exc_value, exc_tb))
        _raw_log("app_crash", details)

    def thread_exception_hook(args):
        details = "".join(traceback.format_exception(args.exc_type, args.exc_value, args.exc_traceback))
        _raw_log("app_crash", f"Background thread {args.thread.name if args.thread else 'unknown'}\n{details}")

    sys.excepthook = main_exception_hook
    if hasattr(threading, "excepthook"):
        threading.excepthook = thread_exception_hook

    try:
        os.makedirs(APP_DIR, exist_ok=True)
        _CRASH_TRACEBACK_HANDLE = open(CRASH_TRACEBACK_PATH, "a", encoding="utf-8", buffering=1)
        faulthandler.enable(file=_CRASH_TRACEBACK_HANDLE, all_threads=True)
    except Exception as exc:
        _raw_log("app_crash", f"Could not enable faulthandler: {exc}")


def _close_crash_logging() -> None:
    global _CRASH_TRACEBACK_HANDLE
    try:
        if faulthandler.is_enabled():
            faulthandler.disable()
    except Exception:
        pass
    try:
        if _CRASH_TRACEBACK_HANDLE is not None:
            _CRASH_TRACEBACK_HANDLE.flush()
            _CRASH_TRACEBACK_HANDLE.close()
    except Exception:
        pass
    _CRASH_TRACEBACK_HANDLE = None


atexit.register(_close_crash_logging)


def ensure_error_catalog_file() -> None:
    if os.path.exists(ERROR_CATALOG_PATH):
        return
    try:
        os.makedirs(APP_DIR, exist_ok=True)
        packaged_template = resource_path("error_messages.json")
        if os.path.isfile(packaged_template) and os.path.abspath(packaged_template) != os.path.abspath(ERROR_CATALOG_PATH):
            shutil.copyfile(packaged_template, ERROR_CATALOG_PATH)
        else:
            with open(ERROR_CATALOG_PATH, "w", encoding="utf-8") as catalog_file:
                json.dump(DEFAULT_ERROR_CATALOG, catalog_file, ensure_ascii=False, indent=2)
    except Exception as exc:
        _raw_log("error_catalog_failed", str(exc))


def load_error_catalog() -> dict:
    ensure_error_catalog_file()
    merged = json.loads(json.dumps(DEFAULT_ERROR_CATALOG))
    try:
        with open(ERROR_CATALOG_PATH, "r", encoding="utf-8-sig") as catalog_file:
            user_catalog = json.load(catalog_file)
        user_errors = user_catalog.get("errors", {}) if isinstance(user_catalog, dict) else {}
        if isinstance(user_errors, dict):
            for key, translations in user_errors.items():
                if key in merged["errors"] and isinstance(translations, dict):
                    for lang in ("fa", "en"):
                        if isinstance(translations.get(lang), str) and translations[lang].strip():
                            merged["errors"][key][lang] = translations[lang]
                elif isinstance(translations, dict) and all(isinstance(translations.get(lang), str) for lang in ("fa", "en")):
                    merged["errors"][key] = {"fa": translations["fa"], "en": translations["en"]}
    except FileNotFoundError:
        pass
    except Exception as exc:
        _raw_log("error_catalog_failed", str(exc))
    return merged


def error_text(key: str, language: str, **values) -> str:
    language = language if language in ("fa", "en") else "fa"
    entry = ERROR_CATALOG.get("errors", {}).get(key) or DEFAULT_ERROR_CATALOG["errors"]["app_unexpected"]
    template = entry.get(language) or entry.get("en") or key
    payload = {"detail": "-"}
    payload.update(values)
    try:
        rendered = template.format(**payload)
    except Exception:
        rendered = f"{template} ({values})" if values else template
    return ("\u200f" + rendered) if language == "fa" and rendered else rendered


def save_settings(settings: dict) -> bool:
    """Persist user preferences beside the executable using atomic replacement."""
    temp_path = SETTINGS_PATH + ".tmp"
    try:
        os.makedirs(APP_DIR, exist_ok=True)
        with open(temp_path, "w", encoding="utf-8") as settings_file:
            json.dump(settings, settings_file, ensure_ascii=False, indent=2)
            settings_file.flush()
            os.fsync(settings_file.fileno())
        os.replace(temp_path, SETTINGS_PATH)
        return True
    except Exception as exc:
        _raw_log("settings_write_failed", str(exc))
        try:
            if os.path.exists(temp_path):
                os.remove(temp_path)
        except OSError:
            pass
        return False


def _is_persian_or_iran_locale(value: object) -> bool:
    """Return True for Persian locales or any locale configured for Iran."""
    text = str(value or "").strip().replace("_", "-").casefold()
    if not text:
        return False
    parts = [part for part in text.split("-") if part]
    return bool(parts and (parts[0] == "fa" or "ir" in parts[1:]))


def detect_system_language() -> str:
    """Choose the first-run UI language from Windows Region and system locale.

    GetUserDefaultLocaleName represents the user's Region > Format selection.
    GetSystemDefaultLocaleName represents the system locale used by legacy,
    non-Unicode programs (Administrative > Change system locale).
    """
    if os.name != "nt":
        return "en"

    locale_names: list[str] = []
    locale_ids: list[int] = []
    try:
        import ctypes

        kernel32 = ctypes.WinDLL("kernel32", use_last_error=True)
        for api_name in ("GetUserDefaultLocaleName", "GetSystemDefaultLocaleName"):
            api = getattr(kernel32, api_name, None)
            if api is None:
                continue
            try:
                api.argtypes = [ctypes.POINTER(ctypes.c_wchar), ctypes.c_int]
                api.restype = ctypes.c_int
                buffer = ctypes.create_unicode_buffer(85)
                if api(buffer, len(buffer)) > 0 and buffer.value:
                    locale_names.append(buffer.value)
            except Exception:
                pass

        for api_name in ("GetUserDefaultLCID", "GetSystemDefaultLCID"):
            api = getattr(kernel32, api_name, None)
            if api is not None:
                try:
                    api.argtypes = []
                    api.restype = ctypes.c_uint
                    locale_ids.append(int(api()))
                except Exception:
                    pass
    except Exception as exc:
        _raw_log("app_unexpected", f"Windows locale API detection failed: {exc}")

    # Registry fallbacks cover Windows editions where a locale API is unavailable.
    try:
        import winreg

        with winreg.OpenKey(winreg.HKEY_CURRENT_USER, r"Control Panel\International") as key:
            for value_name in ("LocaleName", "Locale"):
                try:
                    value, _kind = winreg.QueryValueEx(key, value_name)
                    if value_name == "LocaleName":
                        locale_names.append(str(value))
                    else:
                        try:
                            locale_ids.append(int(str(value), 16))
                        except ValueError:
                            pass
                except OSError:
                    pass

        with winreg.OpenKey(winreg.HKEY_LOCAL_MACHINE, r"SYSTEM\CurrentControlSet\Control\Nls\Language") as key:
            # "Default" is the active non-Unicode system locale.
            # "InstallLanguage" is only the original installation language,
            # so it must not override the user's current Control Panel choice.
            try:
                value, _kind = winreg.QueryValueEx(key, "Default")
                locale_ids.append(int(str(value), 16))
            except (OSError, ValueError):
                pass
    except Exception as exc:
        _raw_log("app_unexpected", f"Windows locale registry detection failed: {exc}")

    if any(_is_persian_or_iran_locale(value) for value in locale_names):
        return "fa"
    # 0x29 is the Windows primary language ID for Persian.
    if any((value & 0x03FF) == 0x0029 for value in locale_ids):
        return "fa"
    return "en"



JALALI_MONTH_NAMES = (
    "فروردین", "اردیبهشت", "خرداد", "تیر", "مرداد", "شهریور",
    "مهر", "آبان", "آذر", "دی", "بهمن", "اسفند",
)
PERSIAN_WEEKDAY_NAMES = ("شنبه", "یکشنبه", "دوشنبه", "سه‌شنبه", "چهارشنبه", "پنجشنبه", "جمعه")
ENGLISH_WEEKDAY_NAMES = ("Monday", "Tuesday", "Wednesday", "Thursday", "Friday", "Saturday", "Sunday")
GREGORIAN_MONTH_NAMES = (
    "January", "February", "March", "April", "May", "June",
    "July", "August", "September", "October", "November", "December",
)
_JALALI_BREAKS = (-61, 9, 38, 199, 426, 686, 756, 818, 1111, 1181,
                  1210, 1635, 2060, 2097, 2192, 2262, 2324, 2394, 2456, 3178)
_PERSIAN_DIGIT_TRANS = str.maketrans("0123456789", "۰۱۲۳۴۵۶۷۸۹")
_ASCII_DIGIT_TRANS = str.maketrans("۰۱۲۳۴۵۶۷۸۹٠١٢٣٤٥٦٧٨٩", "01234567890123456789")


def _jdiv(a: int, b: int) -> int:
    """Truncating integer division, matching the reference Borkowski algorithm."""
    return int(a / b)


def _jmod(a: int, b: int) -> int:
    return a - _jdiv(a, b) * b


def _jalali_core(jy: int) -> tuple[int, int, int, int]:
    if not -61 <= int(jy) <= 3177:
        raise ValueError("Jalali year is outside the supported range (-61..3177).")
    jy = int(jy)
    gy = jy + 621
    leap_j = -14
    jp = _JALALI_BREAKS[0]
    jump = 0
    jm = 0
    for jm in _JALALI_BREAKS[1:]:
        jump = jm - jp
        if jy < jm:
            break
        leap_j += _jdiv(jump, 33) * 8 + _jdiv(_jmod(jump, 33), 4)
        jp = jm
    n = jy - jp
    leap_j += _jdiv(n, 33) * 8 + _jdiv(_jmod(n, 33) + 3, 4)
    if _jmod(jump, 33) == 4 and jump - n == 4:
        leap_j += 1
    leap_g = _jdiv(gy, 4) - _jdiv((_jdiv(gy, 100) + 1) * 3, 4) - 150
    march = 20 + leap_j - leap_g
    adjusted = n
    if jump - n < 6:
        adjusted = n - jump + _jdiv(jump + 4, 33) * 33
    leap = _jmod(_jmod(adjusted + 1, 33) - 1, 4)
    if leap == -1:
        leap = 4
    return gy, march, leap, jump


def _gregorian_to_jdn(gy: int, gm: int, gd: int) -> int:
    d = _jdiv((gy + _jdiv(gm - 8, 6) + 100100) * 1461, 4)
    d += _jdiv(153 * _jmod(gm + 9, 12) + 2, 5) + gd - 34840408
    d = d - _jdiv(_jdiv(gy + 100100 + _jdiv(gm - 8, 6), 100) * 3, 4) + 752
    return d


def _jdn_to_gregorian(jdn: int) -> tuple[int, int, int]:
    j = 4 * int(jdn) + 139361631
    j += _jdiv(_jdiv(4 * int(jdn) + 183187720, 146097) * 3, 4) * 4 - 3908
    i = _jdiv(_jmod(j, 1461), 4) * 5 + 308
    gd = _jdiv(_jmod(i, 153), 5) + 1
    gm = _jmod(_jdiv(i, 153), 12) + 1
    gy = _jdiv(j, 1461) - 100100 + _jdiv(8 - gm, 6)
    return gy, gm, gd


def _jalali_to_jdn(jy: int, jm: int, jd: int) -> int:
    gy, march, _leap, _jump = _jalali_core(jy)
    if not 1 <= jm <= 12:
        raise ValueError("Invalid Jalali month.")
    month_length = _jalali_month_length(jy, jm)
    if not 1 <= jd <= month_length:
        raise ValueError("Invalid Jalali day.")
    return _gregorian_to_jdn(gy, 3, march) + (jm - 1) * 31 - _jdiv(jm, 7) * (jm - 7) + jd - 1


def _jdn_to_jalali(jdn: int) -> tuple[int, int, int]:
    gy, _gm, _gd = _jdn_to_gregorian(jdn)
    jy = gy - 621
    _gy, march, leap, _jump = _jalali_core(jy)
    jdn1f = _gregorian_to_jdn(gy, 3, march)
    k = int(jdn) - jdn1f
    if k >= 0:
        if k <= 185:
            return jy, 1 + _jdiv(k, 31), _jmod(k, 31) + 1
        k -= 186
    else:
        jy -= 1
        k += 179
        if leap == 1:
            k += 1
    return jy, 7 + _jdiv(k, 30), _jmod(k, 30) + 1


def _jalali_month_length(jy: int, jm: int) -> int:
    if jm <= 6:
        return 31
    if jm <= 11:
        return 30
    return 30 if _jalali_core(jy)[2] == 0 else 29


def _gregorian_date_to_jalali(value: dt.date) -> tuple[int, int, int]:
    return _jdn_to_jalali(_gregorian_to_jdn(value.year, value.month, value.day))


def _jalali_date_to_gregorian(jy: int, jm: int, jd: int) -> dt.date:
    gy, gm, gd = _jdn_to_gregorian(_jalali_to_jdn(int(jy), int(jm), int(jd)))
    return dt.date(gy, gm, gd)


def _auto_sync_monthly_date_matches(today: dt.date, settings: dict) -> bool:
    """Return whether today is the configured annual month/day in its chosen calendar."""
    target_month = int(settings.get("auto_sync_month", 1))
    target_day = int(settings.get("auto_sync_month_day", 1))
    if settings.get("auto_sync_month_calendar", "gregorian") == "jalali":
        _year, current_month, current_day = _gregorian_date_to_jalali(today)
    else:
        current_month, current_day = today.month, today.day
    return current_month == target_month and current_day == target_day


def _jalali_monthly_gregorian_pairs(start_date: str, jalali_month: int, jalali_day: int) -> list[tuple[int, int]]:
    """Return every Gregorian (month, day) candidate for this Jalali date after start.

    A fixed Jalali annual date can map to several Gregorian day/month pairs over
    the remaining supported calendar range. Task Scheduler stores those Gregorian
    pairs as monthly triggers; the helper filters the candidates against today's
    exact Jalali date, so only the correct day runs the synchronization.
    """
    anchor = dt.date.fromisoformat(start_date)
    first_jalali_year = _gregorian_date_to_jalali(anchor)[0]
    candidates: set[tuple[int, int]] = set()
    for jalali_year in range(first_jalali_year, 3177):
        try:
            gregorian_date = _jalali_date_to_gregorian(jalali_year, int(jalali_month), int(jalali_day))
            # Ignore the final edge cases that cross beyond the documented algorithm range.
            if _gregorian_date_to_jalali(gregorian_date) != (jalali_year, int(jalali_month), int(jalali_day)):
                continue
        except ValueError:
            continue
        if gregorian_date >= anchor:
            candidates.add((gregorian_date.month, gregorian_date.day))
    if not candidates:
        raise ValueError("No future Gregorian occurrence exists for this Jalali month/day.")
    return sorted(candidates)


def _calendar_ascii_digits(value: str) -> str:
    return str(value).translate(_ASCII_DIGIT_TRANS)


def _calendar_persian_digits(value: str) -> str:
    return str(value).translate(_PERSIAN_DIGIT_TRANS)


def _default_auto_sync_start_values() -> tuple[str, str]:
    start = (dt.datetime.now().astimezone() + dt.timedelta(minutes=5)).replace(second=0, microsecond=0)
    return start.date().isoformat(), start.strftime("%H:%M")


def current_windows_user_sid() -> str:
    """Resolve the current interactive account SID for Task Scheduler XML."""
    if os.name != "nt":
        return "S-1-5-18"  # deterministic placeholder for cross-platform XML tests
    result = subprocess.run([_system_exe("whoami.exe"), "/user", "/fo", "csv", "/nh"],
                            capture_output=True, text=True, timeout=8,
                            creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0))
    if result.returncode != 0:
        raise OSError(result.stderr.strip() or result.stdout.strip() or "Could not read current Windows user SID")
    match = re.search(r"S-1-[0-9-]+", result.stdout)
    if not match:
        raise ValueError("The current Windows user SID could not be parsed")
    return match.group(0)


def build_auto_sync_task_xml(config: dict, executable: str, arguments: str, working_directory: str, user_sid: str | None = None) -> bytes:
    """Build Task Scheduler 1.3 XML (supported by Windows 10 and 11)."""
    namespace = "http://schemas.microsoft.com/windows/2004/02/mit/task"
    ET.register_namespace("", namespace)
    q = lambda tag: f"{{{namespace}}}{tag}"
    root = ET.Element(q("Task"), {"version": "1.3"})
    reg = ET.SubElement(root, q("RegistrationInfo"))
    ET.SubElement(reg, q("Author")).text = "TimeServerTester"

    mode = config.get("trigger_mode", "schedule")
    frequency = config.get("frequency", "daily")
    jalali_monthly = mode == "schedule" and frequency == "monthly" and config.get("month_calendar", "gregorian") == "jalali"
    if jalali_monthly:
        jalali_month = int(config["month"])
        jalali_day = int(config["month_day"])
        gregorian_pairs = _jalali_monthly_gregorian_pairs(config["start_date"], jalali_month, jalali_day)
        pairs_text = ", ".join(f"{GREGORIAN_MONTH_NAMES[month - 1]} {day}" for month, day in gregorian_pairs)
        description = (
            f"Jalali yearly date {JALALI_MONTH_NAMES[jalali_month - 1]} {jalali_day}; "
            f"Gregorian Task Scheduler candidates: {pairs_text}. Exact Jalali date is verified by the helper."
        )
    else:
        gregorian_pairs = []
        description = "Automatic Windows Time synchronization configured by TimeServerTester"
    ET.SubElement(reg, q("Description")).text = description

    triggers = ET.SubElement(root, q("Triggers"))
    interactive_sid = user_sid or "S-1-5-18"
    start_boundary = f"{config['start_date']}T{config['start_time']}:00"
    expiry = config.get("expiry_date", "")
    end_boundary = f"{expiry}T23:59:59" if expiry else ""

    def add_trigger(trigger_name: str):
        item = ET.SubElement(triggers, q(trigger_name))
        # Task Scheduler triggerBaseType XML order is Enabled, StartBoundary, EndBoundary.
        ET.SubElement(item, q("Enabled")).text = "true"
        ET.SubElement(item, q("StartBoundary")).text = start_boundary
        if end_boundary:
            ET.SubElement(item, q("EndBoundary")).text = end_boundary
        return item

    if jalali_monthly:
        # Windows stores only Gregorian calendar dates. Generate the small set of
        # Gregorian month/day candidates for the selected Jalali annual date over
        # the supported Jalaali range. The helper verifies the exact Jalali date,
        # so this stays a real Monthly trigger without a daily background wake-up.
        for gregorian_month, gregorian_day in gregorian_pairs:
            trigger = add_trigger("CalendarTrigger")
            schedule = ET.SubElement(trigger, q("ScheduleByMonth"))
            days = ET.SubElement(schedule, q("DaysOfMonth"))
            ET.SubElement(days, q("Day")).text = str(gregorian_day)
            months = ET.SubElement(schedule, q("Months"))
            ET.SubElement(months, q(GREGORIAN_MONTH_NAMES[gregorian_month - 1]))
    else:
        if mode == "schedule" and frequency == "once":
            trigger_name = "TimeTrigger"
        elif mode == "schedule":
            trigger_name = "CalendarTrigger"
        elif mode == "boot":
            trigger_name = "BootTrigger"
        elif mode == "logon":
            trigger_name = "LogonTrigger"
        elif mode == "idle":
            trigger_name = "IdleTrigger"
        else:
            raise ValueError("Unknown automatic-sync trigger mode")

        trigger = add_trigger(trigger_name)
        if mode == "logon":
            ET.SubElement(trigger, q("UserId")).text = interactive_sid

        if mode == "schedule" and frequency == "daily":
            schedule = ET.SubElement(trigger, q("ScheduleByDay"))
            ET.SubElement(schedule, q("DaysInterval")).text = str(max(1, min(365, int(config.get("days_interval", 1)))))
        elif mode == "schedule" and frequency == "weekly":
            schedule = ET.SubElement(trigger, q("ScheduleByWeek"))
            ET.SubElement(schedule, q("WeeksInterval")).text = str(max(1, min(52, int(config.get("weeks_interval", 1)))))
            days = ET.SubElement(schedule, q("DaysOfWeek"))
            allowed = {"Monday", "Tuesday", "Wednesday", "Thursday", "Friday", "Saturday", "Sunday"}
            selected = [day for day in config.get("weekdays", []) if day in allowed]
            if not selected:
                raise ValueError("At least one weekday is required")
            order = ["Monday", "Tuesday", "Wednesday", "Thursday", "Friday", "Saturday", "Sunday"]
            for day in order:
                if day in selected:
                    ET.SubElement(days, q(day))
        elif mode == "schedule" and frequency == "monthly":
            schedule = ET.SubElement(trigger, q("ScheduleByMonth"))
            days = ET.SubElement(schedule, q("DaysOfMonth"))
            ET.SubElement(days, q("Day")).text = str(int(config["month_day"]))
            months = ET.SubElement(schedule, q("Months"))
            ET.SubElement(months, q(GREGORIAN_MONTH_NAMES[int(config["month"]) - 1]))
        elif mode == "boot":
            ET.SubElement(trigger, q("Delay")).text = "PT30S"
        elif mode == "logon":
            ET.SubElement(trigger, q("Delay")).text = "PT10S"

    principals = ET.SubElement(root, q("Principals"))
    principal = ET.SubElement(principals, q("Principal"), {"id": "Author"})
    run_as_system = mode == "boot" and bool(config.get("run_as_system", True))
    if run_as_system:
        # Local System is inferred from its well-known SID; omitting LogonType
        # keeps the XML within the documented schema enumeration.
        ET.SubElement(principal, q("UserId")).text = "S-1-5-18"
    else:
        # Interactive tasks can deliver notifications into the signed-in user's session.
        ET.SubElement(principal, q("UserId")).text = interactive_sid
        ET.SubElement(principal, q("LogonType")).text = "InteractiveToken"
    ET.SubElement(principal, q("RunLevel")).text = "HighestAvailable"

    settings = ET.SubElement(root, q("Settings"))
    for tag, value in (
        ("MultipleInstancesPolicy", "IgnoreNew"),
        ("DisallowStartIfOnBatteries", "false"),
        ("StopIfGoingOnBatteries", "false"),
        ("AllowHardTerminate", "true"),
        ("StartWhenAvailable", "true"),
        ("RunOnlyIfNetworkAvailable", "false"),
    ):
        ET.SubElement(settings, q(tag)).text = value
    idle_settings = ET.SubElement(settings, q("IdleSettings"))
    ET.SubElement(idle_settings, q("StopOnIdleEnd")).text = "false"
    ET.SubElement(idle_settings, q("RestartOnIdle")).text = "false"
    for tag, value in (
        ("AllowStartOnDemand", "true"),
        ("Enabled", "true"),
        ("Hidden", "true"),
        ("RunOnlyIfIdle", "false"),
        ("WakeToRun", "false"),
        ("ExecutionTimeLimit", "PT5M"),
        ("Priority", "7"),
    ):
        ET.SubElement(settings, q(tag)).text = value

    actions = ET.SubElement(root, q("Actions"), {"Context": "Author"})
    action = ET.SubElement(actions, q("Exec"))
    ET.SubElement(action, q("Command")).text = executable
    if arguments:
        ET.SubElement(action, q("Arguments")).text = arguments
    ET.SubElement(action, q("WorkingDirectory")).text = working_directory
    return ET.tostring(root, encoding="utf-16", xml_declaration=True)


def delete_auto_sync_scheduled_task(timeout: int = 15) -> tuple[bool, str]:
    """Delete the named task; missing task is a successful cleanup result."""
    if os.name != "nt":
        return True, ""
    exe = _system_exe("schtasks.exe")
    query = subprocess.run([exe, "/Query", "/TN", AUTO_SYNC_TASK_NAME], capture_output=True,
                           text=True, timeout=timeout, creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0))
    if query.returncode != 0:
        query_text = (query.stderr or query.stdout or "").casefold()
        missing_markers = ("cannot find", "does not exist", "not found", "no scheduled task", "specified task name is not valid")
        if any(marker in query_text for marker in missing_markers):
            return True, ""
        return False, (query.stderr or query.stdout or f"Task Scheduler query exit code {query.returncode}").strip()
    deleted = subprocess.run([exe, "/Delete", "/TN", AUTO_SYNC_TASK_NAME, "/F"], capture_output=True,
                             text=True, timeout=timeout, creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0))
    if deleted.returncode == 0:
        return True, ""
    return False, (deleted.stderr or deleted.stdout or f"schtasks exit code {deleted.returncode}").strip()

def load_settings() -> dict:
    detected_language = detect_system_language()
    start_date_default, start_time_default = _default_auto_sync_start_values()
    default = {"language": detected_language, "theme": "system", "concurrency": 20, "internet_concurrency": 20, "main_window_percent": 75, "internet_window_percent": 80, "monitor_work_area_x": 0, "monitor_work_area_y": 0, "monitor_work_area_width": 0, "monitor_work_area_height": 0, "remote_source": "builtin", "custom_server_url": "", "auto_update": True, "update_last_notified_version": "", "show_gridlines": True, "auto_sync_enabled": False, "auto_sync_minutes": 0, "auto_sync_hours": 0, "auto_sync_days": 1, "auto_sync_frequency": "daily", "auto_sync_trigger_mode": "schedule", "auto_sync_start_date": start_date_default, "auto_sync_start_time": start_time_default, "auto_sync_weekdays": ["Monday"], "auto_sync_month": 1, "auto_sync_month_day": 1, "auto_sync_month_calendar": ("jalali" if detected_language == "fa" else "gregorian"), "auto_sync_days_interval": 1, "auto_sync_weeks_interval": 1, "auto_sync_expiry_date": "", "auto_sync_repeat_count": 0, "auto_sync_run_count": 0, "auto_sync_last_notice_id": "", "country_allowed": {}, "settings_version": 6}
    if not os.path.exists(SETTINGS_PATH):
        save_settings(default)
        # A missing settings file means the feature is at defaults; remove any
        # stale per-user autorun entry left by a manual file deletion/reset.
        if os.name == "nt":
            try:
                set_auto_sync_startup(False)
            except Exception as cleanup_exc:
                _raw_log("app_unexpected", f"Auto-sync startup cleanup after missing settings: {cleanup_exc}")
        return default
    try:
        with open(SETTINGS_PATH, "r", encoding="utf-8-sig") as settings_file:
            loaded = json.load(settings_file)
        if not isinstance(loaded, dict):
            raise ValueError("settings.json must contain a JSON object")
        # A valid saved language always wins over Windows locale detection.
        # Detection is used only for a fresh/legacy settings file with no valid choice.
        language = loaded.get("language", detected_language)
        theme = loaded.get("theme", "system")
        if language not in ("fa", "en"):
            language = detected_language
        if theme not in ("system", "light", "dark"):
            theme = "system"
        try:
            concurrency = int(loaded.get("concurrency", 20))
        except (TypeError, ValueError):
            concurrency = 20
        concurrency = min(20, max(1, concurrency))
        try:
            internet_concurrency = int(loaded.get("internet_concurrency", 20))
        except (TypeError, ValueError):
            internet_concurrency = 20
        internet_concurrency = min(20, max(1, internet_concurrency))
        def bounded_int(key: str, fallback: int, minimum: int, maximum: int) -> int:
            try:
                return min(maximum, max(minimum, int(loaded.get(key, fallback))))
            except (TypeError, ValueError):
                return fallback

        main_window_percent = bounded_int("main_window_percent", 75, 50, 100)
        internet_window_percent = bounded_int("internet_window_percent", 80, 50, 100)
        work_area_x = bounded_int("monitor_work_area_x", 0, -100000, 100000)
        work_area_y = bounded_int("monitor_work_area_y", 0, -100000, 100000)
        work_area_width = bounded_int("monitor_work_area_width", 0, 0, 100000)
        work_area_height = bounded_int("monitor_work_area_height", 0, 0, 100000)
        remote_source = loaded.get("remote_source", "builtin")
        if remote_source not in ("builtin", "githack", "gistcdn", "custom"):
            remote_source = "builtin"
        custom_server_url = str(loaded.get("custom_server_url", "")).strip()[:2048]
        auto_sync_enabled = bool(loaded.get("auto_sync_enabled", False))
        auto_sync_minutes = bounded_int("auto_sync_minutes", 0, 0, 59)
        auto_sync_hours = bounded_int("auto_sync_hours", 0, 0, 23)
        auto_sync_days = bounded_int("auto_sync_days", 1, 0, 31)
        auto_sync_total = auto_sync_days * 1440 + auto_sync_hours * 60 + auto_sync_minutes
        if auto_sync_enabled and not 1 <= auto_sync_total <= 31 * 1440:
            auto_sync_enabled = False
        frequency = loaded.get("auto_sync_frequency", "daily")
        if frequency not in ("once", "daily", "weekly", "monthly"):
            frequency = "daily"
        trigger_mode = loaded.get("auto_sync_trigger_mode", "schedule")
        if trigger_mode not in ("schedule", "boot", "logon", "idle"):
            trigger_mode = "schedule"
        start_date = str(loaded.get("auto_sync_start_date", start_date_default))[:10]
        start_time = str(loaded.get("auto_sync_start_time", start_time_default))[:5]
        try:
            dt.date.fromisoformat(start_date)
        except ValueError:
            start_date = start_date_default
        try:
            dt.datetime.strptime(start_time, "%H:%M")
        except ValueError:
            start_time = start_time_default
        expiry_date = str(loaded.get("auto_sync_expiry_date", ""))[:10]
        if expiry_date:
            try:
                dt.date.fromisoformat(expiry_date)
            except ValueError:
                expiry_date = ""
        weekdays = loaded.get("auto_sync_weekdays", ["Monday"])
        valid_weekdays = ("Monday", "Tuesday", "Wednesday", "Thursday", "Friday", "Saturday", "Sunday")
        if not isinstance(weekdays, list):
            weekdays = ["Monday"]
        weekdays = [day for day in valid_weekdays if day in weekdays] or ["Monday"]
        auto_sync_month = bounded_int("auto_sync_month", 1, 1, 12)
        auto_sync_month_day = bounded_int("auto_sync_month_day", 1, 1, 31)
        auto_sync_month_calendar = loaded.get("auto_sync_month_calendar", "gregorian")
        if auto_sync_month_calendar not in ("jalali", "gregorian"):
            auto_sync_month_calendar = "gregorian"
        auto_sync_days_interval = bounded_int("auto_sync_days_interval", 1, 1, 365)
        auto_sync_weeks_interval = bounded_int("auto_sync_weeks_interval", 1, 1, 52)
        auto_sync_repeat_count = bounded_int("auto_sync_repeat_count", 0, 0, 99999)
        auto_sync_run_count = bounded_int("auto_sync_run_count", 0, 0, 99999)
        auto_sync_last_notice_id = str(loaded.get("auto_sync_last_notice_id", ""))[:80]
        raw_country_allowed = loaded.get("country_allowed", {})
        country_allowed = {}
        if isinstance(raw_country_allowed, dict):
            for raw_code, raw_allowed in raw_country_allowed.items():
                code = str(raw_code).strip().upper()
                if code == "MIL" or (len(code) == 2 and code.isascii() and code.isalpha()):
                    country_allowed[code] = bool(raw_allowed)
        normalized = {
            "language": language, "theme": theme, "concurrency": concurrency,
            "internet_concurrency": internet_concurrency,
            "main_window_percent": main_window_percent,
            "internet_window_percent": internet_window_percent,
            "monitor_work_area_x": work_area_x, "monitor_work_area_y": work_area_y,
            "monitor_work_area_width": work_area_width, "monitor_work_area_height": work_area_height,
            "remote_source": remote_source, "custom_server_url": custom_server_url,
            "auto_update": bool(loaded.get("auto_update", True)),
            "update_last_notified_version": str(loaded.get("update_last_notified_version", ""))[:40],
            "show_gridlines": bool(loaded.get("show_gridlines", True)),
            "auto_sync_enabled": auto_sync_enabled,
            "auto_sync_minutes": auto_sync_minutes,
            "auto_sync_hours": auto_sync_hours,
            "auto_sync_days": auto_sync_days,
            "auto_sync_frequency": frequency,
            "auto_sync_trigger_mode": trigger_mode,
            "auto_sync_start_date": start_date,
            "auto_sync_start_time": start_time,
            "auto_sync_weekdays": weekdays,
            "auto_sync_month": auto_sync_month,
            "auto_sync_month_day": auto_sync_month_day,
            "auto_sync_month_calendar": auto_sync_month_calendar,
            "auto_sync_days_interval": auto_sync_days_interval,
            "auto_sync_weeks_interval": auto_sync_weeks_interval,
            "auto_sync_expiry_date": expiry_date,
            "auto_sync_repeat_count": auto_sync_repeat_count,
            "auto_sync_run_count": auto_sync_run_count,
            "auto_sync_last_notice_id": auto_sync_last_notice_id,
            "country_allowed": country_allowed,
            "settings_version": 6,
        }
        if loaded != normalized:
            # Migrate older settings.json files and normalize unsupported values.
            save_settings(normalized)
        return normalized
    except Exception as exc:
        global _SETTINGS_RECOVERY_ERROR
        _SETTINGS_RECOVERY_ERROR = f"{type(exc).__name__}: {exc}"
        _raw_log("settings_read_failed", _SETTINGS_RECOVERY_ERROR)
        # Remove the corrupt preferences and any interrupted atomic-write file.
        for broken_path in (SETTINGS_PATH, SETTINGS_PATH + ".tmp"):
            try:
                if os.path.exists(broken_path):
                    os.remove(broken_path)
            except OSError as remove_exc:
                _raw_log("settings_read_failed", f"Could not delete {broken_path}: {remove_exc}")
        if not save_settings(default):
            _raw_log("settings_write_failed", "Could not recreate default settings.json after recovery")
        if os.name == "nt":
            try:
                set_auto_sync_startup(False)
            except Exception as cleanup_exc:
                _raw_log("app_unexpected", f"Auto-sync startup cleanup after settings recovery: {cleanup_exc}")
        return default


def tr(key: str, language: str, **values) -> str:
    entry = TEXT.get(key, {"fa": key, "en": key})
    template = entry.get(language, entry.get("en", key))
    try:
        rendered = template.format(**values)
    except Exception:
        rendered = template
    return ("\u200f" + rendered) if language == "fa" and rendered else rendered


def admin() -> bool:
    if os.name != "nt":
        return False
    try:
        import ctypes
        return bool(ctypes.windll.shell32.IsUserAnAdmin())
    except Exception:
        return False


def detect_windows_theme() -> str:
    """Return the Windows AppsUseLightTheme preference, with a safe light fallback."""
    if os.name == "nt":
        try:
            import winreg
            path = r"Software\Microsoft\Windows\CurrentVersion\Themes\Personalize"
            with winreg.OpenKey(winreg.HKEY_CURRENT_USER, path) as key:
                value, _kind = winreg.QueryValueEx(key, "AppsUseLightTheme")
            return "light" if int(value) == 1 else "dark"
        except Exception:
            return "light"
    return "light"


def parse_file(path: str) -> list[str]:
    hosts: list[str] = []
    seen: set[str] = set()
    with open(path, encoding="utf-8-sig", errors="replace") as file:
        for line in file:
            value = line.strip()
            if not value or value.startswith(("#", ";", "//")):
                continue
            value = value.split()[0].strip(",;")
            if "://" in value:
                value = value.split("://", 1)[1].split("/", 1)[0]
            if value.startswith("[") and "]" in value:
                value = value[1:value.index("]")]
            elif value.count(":") == 1:
                host, port = value.rsplit(":", 1)
                if port.isdigit() and int(port) == 123:
                    value = host
            if value and value not in seen:
                seen.add(value)
                hosts.append(value)
    return hosts


_HOST_TOKEN_RE = re.compile(r"(?i)(?<![A-Z0-9_-])(?:[A-Z0-9](?:[A-Z0-9-]{0,61}[A-Z0-9])?\.)+[A-Z]{2,63}(?![A-Z0-9_-])")
_IPV4_TOKEN_RE = re.compile(r"(?<![0-9.])(?:[0-9]{1,3}\.){3}[0-9]{1,3}(?![0-9.])")


def _normalize_host_candidate(candidate: str) -> str | None:
    token = candidate.strip().strip("`'\"<>[]{}(),;|:").rstrip(".,;:")
    if not token:
        return None
    if token.startswith(("http://", "https://")):
        try:
            token = urllib.parse.urlsplit(token).hostname or ""
        except ValueError:
            return None
    if token.startswith("[") and "]" in token:
        token = token[1:token.index("]")]
    if token.count(":") == 1:
        name, port = token.rsplit(":", 1)
        if port.isdigit() and int(port) in (80, 123, 443):
            token = name
    if not token or len(token) > 253:
        return None
    try:
        return ipaddress.ip_address(token).compressed
    except ValueError:
        pass
    try:
        ascii_host = token.encode("idna").decode("ascii").lower().rstrip(".")
    except UnicodeError:
        return None
    if len(ascii_host) > 253 or "." not in ascii_host:
        return None
    labels = ascii_host.split(".")
    if any(not label or len(label) > 63 or label.startswith("-") or label.endswith("-") for label in labels):
        return None
    if any(not re.fullmatch(r"[a-z0-9-]+", label) for label in labels):
        return None
    if ascii_host in {
        "github.com", "gist.github.com", "gist.githubusercontent.com", "githubusercontent.com",
        "raw.githubusercontent.com", "www.github.com", "example.com", "localhost",
    }:
        return None
    return ascii_host


def extract_server_hosts(content: str) -> list[str]:
    """Extract server hosts from plain text or Markdown, including slash/table lists."""
    if not isinstance(content, str) or not content.strip():
        return []
    text = content.lstrip("\ufeff")
    sample = text[:4096].lstrip().lower()
    # Never scrape rendered GitHub pages or any other HTML document as a server list.
    if (sample.startswith(("<!doctype html", "<html", "<head", "<body", "<?xml"))
            or "<html" in sample[:2048] or "<body" in sample[:2048]):
        return []
    text = text.replace("\r", "\n")
    hosts: list[str] = []
    seen: set[str] = set()
    table_mode = False
    for raw_line in text.splitlines():
        line = raw_line.strip()
        if not line:
            table_mode = False
            continue
        if line.startswith(("#", "<!--", "```", "~~~")):
            continue
        is_bullet = bool(re.match(r"^\s*(?:[-*+]\s+|>\s*)", line))
        if re.fullmatch(r"[|\s:=-]+", line):
            continue
        if "|" in line and re.search(r"(?i)\b(server|host|address|ntp|time)\b", line):
            table_mode = True
            continue
        line = re.sub(r"^\s*(?:[-*+]\s+|>\s*)", "", line).replace("`", " ").strip()
        if not line:
            continue
        candidates = [m.group(0) for m in _HOST_TOKEN_RE.finditer(line)]
        candidates.extend(m.group(0) for m in _IPV4_TOKEN_RE.finditer(line))
        stripped = line
        for candidate in sorted(set(candidates), key=len, reverse=True):
            stripped = re.sub(re.escape(candidate), " ", stripped, flags=re.IGNORECASE)
        residue = re.sub(r"[|/,:;()\[\]{}<>*_\-–—\s]", "", stripped)
        words = re.findall(r"[^\W\d_]+", residue, flags=re.UNICODE)
        host_line = len(residue) <= 28 and len(words) <= 2
        if not (host_line or table_mode or is_bullet):
            continue
        for candidate in candidates:
            host = _normalize_host_candidate(candidate)
            if host and host not in seen:
                seen.add(host)
                hosts.append(host)
    return hosts


def _download_plain_text(url: str, timeout: float = REMOTE_FETCH_TIMEOUT) -> str:
    """Fetch only a raw text/Markdown response. HTML and binary payloads are rejected."""
    try:
        parsed = urllib.parse.urlsplit(url.strip())
    except ValueError as exc:
        raise ValueError("remote_invalid_url") from exc
    if parsed.scheme not in ("http", "https") or not parsed.hostname or parsed.username or parsed.password:
        raise ValueError("remote_invalid_url")

    request = urllib.request.Request(
        url.strip(),
        headers={
            "User-Agent": f"{APP}/{APP_VERSION}",
            "Accept": "text/plain, text/markdown;q=0.95, text/x-markdown;q=0.9, text/csv;q=0.8",
            "Accept-Encoding": "identity",
            "Connection": "close",
        },
        method="GET",
    )
    try:
        with urllib.request.urlopen(request, timeout=timeout) as response:
            status = int(getattr(response, "status", 200))
            if status < 200 or status >= 400:
                raise OSError(f"HTTP {status}")
            content_type = response.headers.get_content_type().lower()
            allowed_types = {
                "text/plain", "text/markdown", "text/x-markdown", "text/csv",
            }
            if content_type not in allowed_types:
                raise ValueError("remote_not_text")
            length = response.headers.get("Content-Length")
            if length:
                try:
                    content_length = int(length)
                except (TypeError, ValueError):
                    content_length = -1
                if content_length > MAX_REMOTE_LIST_BYTES:
                    raise OverflowError("remote_too_large")
            payload = response.read(MAX_REMOTE_LIST_BYTES + 1)
            if len(payload) > MAX_REMOTE_LIST_BYTES:
                raise OverflowError("remote_too_large")
            charset = response.headers.get_content_charset() or "utf-8"
    except TimeoutError as exc:
        raise TimeoutError("remote_fetch_timeout") from exc
    except urllib.error.HTTPError as exc:
        raise OSError(f"HTTP {exc.code}") from exc

    if not payload or b"\x00" in payload:
        raise ValueError("remote_text_decode_failed")
    sample = payload[:4096].lstrip(b"\xef\xbb\xbf \t\r\n").lower()
    if (sample.startswith((b"<!doctype html", b"<html", b"<head", b"<body", b"<?xml"))
            or b"<html" in sample[:2048] or b"<body" in sample[:2048]):
        raise ValueError("remote_not_text")
    try:
        text = payload.decode(charset, errors="strict")
    except LookupError:
        try:
            text = payload.decode("utf-8-sig", errors="strict")
        except UnicodeDecodeError as exc:
            raise ValueError("remote_text_decode_failed") from exc
    except UnicodeDecodeError as exc:
        try:
            text = payload.decode("utf-8-sig", errors="strict")
        except UnicodeDecodeError:
            raise ValueError("remote_text_decode_failed") from exc
    if not text.strip():
        raise ValueError("remote_text_decode_failed")
    return text


def fetch_remote_server_list(url: str) -> list[str]:
    """Download a maximum 4 MiB raw text/Markdown list and parse NTP hosts."""
    content = _download_plain_text(url)
    hosts = extract_server_hosts(content)
    if not hosts:
        raise ValueError("remote_no_servers")
    return hosts


def _probe_https_host(host: str, timeout: float = NETWORK_PROBE_TIMEOUT) -> tuple[str, bool, str]:
    """Check whether an HTTPS endpoint can be reached, using GET (not HEAD).

    Any HTTP response, including 403/404/429/5xx, proves that DNS, TCP and TLS
    reached the host. A transport/DNS/TLS/timeout error is marked disconnected.
    Only a tiny range is requested and at most 128 bytes are read.
    """
    request = urllib.request.Request(
        f"https://{host}/",
        headers={
            "User-Agent": f"{APP}/{APP_VERSION}",
            "Range": "bytes=0-127",
            "Accept": "text/html, text/plain, */*;q=0.1",
            "Connection": "close",
        },
        method="GET",
    )
    try:
        with urllib.request.urlopen(request, timeout=timeout) as response:
            code = int(getattr(response, "status", 200))
            try:
                response.read(128)
            except Exception:
                pass
        return host, True, f"HTTP {code}"
    except urllib.error.HTTPError as exc:
        # Receiving an HTTP status is a successful connectivity probe.
        return host, True, f"HTTP {exc.code}"
    except Exception as exc:
        return host, False, (str(exc) or type(exc).__name__)[:250]


def check_primary_server_list(timeout: float = REMOTE_FETCH_TIMEOUT) -> dict:
    """The green/red status is based on retrieving the raw main text file successfully."""
    try:
        raw_text = _download_plain_text(DEFAULT_SERVER_LIST_URL, timeout=timeout)
        host_count = len(extract_server_hosts(raw_text))
        return {"ok": True, "host_count": host_count, "detail": f"Downloaded raw text file ({host_count} host entries detected)"}
    except Exception as exc:
        detail = str(exc) or type(exc).__name__
        return {"ok": False, "host_count": 0, "detail": detail}


def test_ntp(host: str, stop_event: threading.Event | None = None) -> dict:
    """Send one NTP request; poll the UDP socket so a forced stop is responsive."""
    packet = bytearray(48)
    packet[0] = 0x23
    started = time.perf_counter()
    try:
        addresses = socket.getaddrinfo(host, 123, type=socket.SOCK_DGRAM)
        if not addresses:
            raise OSError("No address returned by DNS")
        response = None
        last_error: Exception | None = None
        deadline = time.perf_counter() + NTP_TIMEOUT
        for family, socktype, proto, _canonname, address in addresses:
            if stop_event is not None and stop_event.is_set():
                break
            remaining = deadline - time.perf_counter()
            if remaining <= 0:
                break
            try:
                with socket.socket(family, socktype, proto) as udp_socket:
                    udp_socket.sendto(packet, address)
                    while time.perf_counter() < deadline:
                        if stop_event is not None and stop_event.is_set():
                            break
                        remaining = deadline - time.perf_counter()
                        udp_socket.settimeout(min(0.15, remaining))
                        try:
                            response, _peer = udp_socket.recvfrom(512)
                            break
                        except socket.timeout as exc:
                            last_error = exc
                            if time.perf_counter() >= deadline:
                                break
                    if response is not None:
                        break
            except OSError as exc:
                last_error = exc
            if stop_event is not None and stop_event.is_set():
                break
        if response is None:
            if stop_event is not None and stop_event.is_set():
                raise socket.timeout("NTP request cancelled")
            if time.perf_counter() >= deadline:
                raise socket.timeout()
            raise last_error or OSError("No response from server")
        if len(response) < 48:
            return {"server": host, "ok": False, "latency": None, "stratum": "", "server_time": None, "country": None, "error_key": "short_ntp_response", "error_detail": ""}
        mode = response[0] & 0x07
        leap = response[0] >> 6
        stratum = response[1]
        if mode not in (4, 5):
            return {"server": host, "ok": False, "latency": None, "stratum": "", "server_time": None, "country": None, "error_key": "invalid_ntp_response", "error_detail": ""}
        if leap == 3:
            return {"server": host, "ok": False, "latency": None, "stratum": "", "server_time": None, "country": None, "error_key": "unsynchronized", "error_detail": ""}
        if stratum == 0:
            kiss_code = response[12:16].decode("ascii", "replace")
            return {"server": host, "ok": False, "latency": None, "stratum": "", "server_time": None, "country": None, "error_key": "kiss_death", "error_detail": kiss_code}
        if stratum > 15:
            return {"server": host, "ok": False, "latency": None, "stratum": "", "server_time": None, "country": None, "error_key": "invalid_stratum", "error_detail": str(stratum)}
        seconds, fraction = struct.unpack("!II", response[40:48])
        server_time = dt.datetime.fromtimestamp(seconds - EPOCH + fraction / 2**32, dt.timezone.utc)
        return {
            "server": host, "ok": True,
            "latency": (time.perf_counter() - started) * 1000,
            "stratum": stratum, "server_time": server_time, "country": None,
            "error_key": "", "error_detail": "",
        }
    except socket.gaierror as exc:
        key, detail = "dns_error", str(exc)
    except socket.timeout:
        key, detail = "network_timeout", ""
    except OSError as exc:
        key, detail = "network_error", str(exc)
    except Exception as exc:
        key, detail = "unknown_test_error", str(exc) or type(exc).__name__
    return {
        "server": host, "ok": False, "latency": None, "stratum": "",
        "server_time": None, "country": None, "error_key": key, "error_detail": detail,
    }


def _get_public_ip(host: str) -> str | None:
    try:
        direct = ipaddress.ip_address(host)
        return str(direct) if direct.is_global else None
    except ValueError:
        pass
    addresses = socket.getaddrinfo(host, 123, type=socket.SOCK_DGRAM)
    for _family, _socktype, _proto, _canonname, sockaddr in addresses:
        try:
            address = ipaddress.ip_address(sockaddr[0].split("%", 1)[0])
            if address.is_global:
                return str(address)
        except ValueError:
            continue
    return None


def render_country_flag(code: str, width: int = 36, height: int = 24) -> Image.Image | None:
    """Render a small real flag bitmap for common ISO-3166 country codes.

    The image is generated locally with Pillow (no network requests and no
    country-code letters/emoji are rendered). Unknown codes return None.
    """
    code = (code or "").strip().upper()
    if code == "MIL":
        # The virtual Military & Law Enforcement marker is intentionally monochrome.
        # Generate it from vector-like Pillow drawing so it remains crisp at table size.
        return render_military_flag(width, height)
    if len(code) != 2 or not code.isascii() or not code.isalpha():
        return None

    # Prefer bundled local PNG artwork. This path performs no network request.
    try:
        bundled_path = resource_path(os.path.join("flags", f"{code.lower()}.png"))
        if os.path.isfile(bundled_path):
            with Image.open(bundled_path) as source:
                image = source.convert("RGB")
                if image.size != (width, height):
                    resample = getattr(Image, "Resampling", Image).LANCZOS
                    image = image.resize((width, height), resample)
                return image.copy()
    except Exception as exc:
        _raw_log("flag_icon_failed", f"Bundled flag {code}: {exc}")

    # Local drawing fallback remains available for an unusual code not bundled.
    # Draw at 3x resolution then downsample for crisp table icons.
    w, h = width * 3, height * 3
    x0, y0, x1, y1 = 3, 3, w - 4, h - 4
    iw, ih = x1 - x0 + 1, y1 - y0 + 1
    image = Image.new("RGB", (w, h), "#f7f8fa")
    d = ImageDraw.Draw(image)
    d.rectangle((x0, y0, x1, y1), fill="#ffffff")

    def hstripes(colors, ratios=None):
        ratios = ratios or [1] * len(colors)
        total = float(sum(ratios))
        y = y0
        for index, (color, ratio) in enumerate(zip(colors, ratios)):
            bottom = y0 + round(ih * sum(ratios[: index + 1]) / total) - 1
            d.rectangle((x0, y, x1, bottom), fill=color)
            y = bottom + 1

    def vstripes(colors, ratios=None):
        ratios = ratios or [1] * len(colors)
        total = float(sum(ratios))
        x = x0
        for index, (color, ratio) in enumerate(zip(colors, ratios)):
            right = x0 + round(iw * sum(ratios[: index + 1]) / total) - 1
            d.rectangle((x, y0, right, y1), fill=color)
            x = right + 1

    def star(cx, cy, radius, color, points=5, rotation=-90):
        coords = []
        for i in range(points * 2):
            r = radius if i % 2 == 0 else radius * 0.42
            angle = math.radians(rotation + i * 180 / points)
            coords.append((cx + math.cos(angle) * r, cy + math.sin(angle) * r))
        d.polygon(coords, fill=color)

    def nordic(bg, cross, inner=None):
        d.rectangle((x0, y0, x1, y1), fill=bg)
        # Scandinavian off-centre cross.
        cx = x0 + int(iw * 0.37)
        d.rectangle((cx - int(iw * 0.075), y0, cx + int(iw * 0.075), y1), fill=inner or cross)
        d.rectangle((x0, y0 + int(ih * 0.40), x1, y0 + int(ih * 0.60)), fill=inner or cross)
        if inner:
            d.rectangle((cx - int(iw * 0.035), y0, cx + int(iw * 0.035), y1), fill=cross)
            d.rectangle((x0, y0 + int(ih * 0.455), x1, y0 + int(ih * 0.545)), fill=cross)

    if code == "IR":
        hstripes(["#239f40", "#ffffff", "#da0000"])
        cx, cy = (x0 + x1) // 2, (y0 + y1) // 2
        d.polygon([(cx, cy - 7), (cx + 4, cy), (cx, cy + 7), (cx - 4, cy)], fill="#da0000")
        d.rectangle((x0 + 2, y0 + 2, x1 - 2, y0 + 3), fill="#ffffff")
        d.rectangle((x0 + 2, y1 - 3, x1 - 2, y1 - 2), fill="#ffffff")
    elif code == "US":
        stripe_h = ih / 13
        for i in range(13):
            d.rectangle((x0, y0 + round(i * stripe_h), x1,
                         y0 + round((i + 1) * stripe_h) - 1), fill="#b22234" if i % 2 == 0 else "#ffffff")
        canton_w, canton_h = int(iw * 0.44), int(ih * 0.54)
        d.rectangle((x0, y0, x0 + canton_w, y0 + canton_h), fill="#3c3b6e")
        for row in range(5):
            for col in range(6):
                px = x0 + 4 + col * max(3, (canton_w - 8) // 6)
                py = y0 + 3 + row * max(3, (canton_h - 6) // 5)
                d.ellipse((px, py, px + 1, py + 1), fill="#ffffff")
    elif code == "GB":
        d.rectangle((x0, y0, x1, y1), fill="#012169")
        d.line((x0, y0, x1, y1), fill="#ffffff", width=9)
        d.line((x1, y0, x0, y1), fill="#ffffff", width=9)
        d.line((x0, y0, x1, y1), fill="#c8102e", width=4)
        d.line((x1, y0, x0, y1), fill="#c8102e", width=4)
        d.rectangle((x0, y0 + int(ih * .37), x1, y0 + int(ih * .63)), fill="#ffffff")
        d.rectangle((x0 + int(iw * .39), y0, x0 + int(iw * .61), y1), fill="#ffffff")
        d.rectangle((x0, y0 + int(ih * .43), x1, y0 + int(ih * .57)), fill="#c8102e")
        d.rectangle((x0 + int(iw * .44), y0, x0 + int(iw * .56), y1), fill="#c8102e")
    elif code == "DE": hstripes(["#000000", "#dd0000", "#ffce00"])
    elif code == "FR": vstripes(["#0055a4", "#ffffff", "#ef4135"])
    elif code == "IT": vstripes(["#009246", "#ffffff", "#ce2b37"])
    elif code == "ES": hstripes(["#aa151b", "#f1bf00", "#aa151b"], [1, 2, 1])
    elif code == "NL": hstripes(["#ae1c28", "#ffffff", "#21468b"])
    elif code == "BE": vstripes(["#000000", "#fae042", "#ed2939"])
    elif code == "CH":
        d.rectangle((x0, y0, x1, y1), fill="#d52b1e")
        d.rectangle((x0 + int(iw*.42), y0 + int(ih*.18), x0 + int(iw*.58), y1 - int(ih*.18)), fill="#ffffff")
        d.rectangle((x0 + int(iw*.25), y0 + int(ih*.40), x1 - int(iw*.25), y0 + int(ih*.60)), fill="#ffffff")
    elif code == "AT": hstripes(["#ed2939", "#ffffff", "#ed2939"])
    elif code == "SE": nordic("#006aa7", "#fecc00")
    elif code == "NO": nordic("#ba0c2f", "#00205b", "#ffffff")
    elif code == "FI": nordic("#ffffff", "#003580")
    elif code == "DK": nordic("#c60c30", "#ffffff")
    elif code == "PL": hstripes(["#ffffff", "#dc143c"])
    elif code == "CZ":
        hstripes(["#ffffff", "#d7141a"])
        d.polygon([(x0, y0), (x0 + int(iw*.48), (y0+y1)//2), (x0, y1)], fill="#11457e")
    elif code == "RU": hstripes(["#ffffff", "#0039a6", "#d52b1e"])
    elif code == "TR":
        d.rectangle((x0, y0, x1, y1), fill="#e30a17")
        cx, cy = x0 + int(iw*.43), (y0+y1)//2
        r = int(ih*.31)
        d.ellipse((cx-r, cy-r, cx+r, cy+r), fill="#ffffff")
        d.ellipse((cx-r+int(r*.34), cy-r, cx+r+int(r*.34), cy+r), fill="#e30a17")
        star(x0 + int(iw*.68), cy, int(ih*.19), "#ffffff")
    elif code == "AE":
        hstripes(["#00732f", "#ffffff", "#000000"])
        d.rectangle((x0, y0, x0 + int(iw*.24), y1), fill="#ff0000")
    elif code == "SA":
        d.rectangle((x0, y0, x1, y1), fill="#006c35")
        d.line((x0 + int(iw*.27), y1 - 4, x1 - int(iw*.17), y1 - 4), fill="#ffffff", width=2)
        d.line((x0 + int(iw*.27), y1 - 2, x1 - int(iw*.17), y1 - 2), fill="#ffffff", width=1)
    elif code == "QA":
        d.rectangle((x0, y0, x1, y1), fill="#8a1538")
        right = x0 + int(iw*.34)
        d.rectangle((x0, y0, right, y1), fill="#ffffff")
        step = ih / 9
        for i in range(9):
            yy = y0 + i * step
            d.polygon([(right, yy), (right + int(iw*.09), yy + step/2), (right, yy + step)], fill="#8a1538")
    elif code == "IN":
        hstripes(["#ff9933", "#ffffff", "#138808"])
        cx, cy = (x0+x1)//2, (y0+y1)//2
        r = int(ih*.23)
        d.ellipse((cx-r, cy-r, cx+r, cy+r), outline="#000080", width=2)
        for a in range(0, 180, 30):
            rad = math.radians(a)
            d.line((cx-math.cos(rad)*r, cy-math.sin(rad)*r, cx+math.cos(rad)*r, cy+math.sin(rad)*r), fill="#000080", width=1)
    elif code == "PK":
        d.rectangle((x0, y0, x1, y1), fill="#01411c")
        d.rectangle((x0, y0, x0 + int(iw*.22), y1), fill="#ffffff")
        cx, cy = x0 + int(iw*.61), (y0+y1)//2
        r = int(ih*.27)
        d.ellipse((cx-r, cy-r, cx+r, cy+r), fill="#ffffff")
        d.ellipse((cx-r+4, cy-r-2, cx+r+4, cy+r-2), fill="#01411c")
        star(cx + int(iw*.17), cy - 2, int(ih*.12), "#ffffff")
    elif code == "BD":
        d.rectangle((x0, y0, x1, y1), fill="#006a4e")
        r = int(ih*.32); cx=x0+int(iw*.46); cy=(y0+y1)//2
        d.ellipse((cx-r,cy-r,cx+r,cy+r), fill="#f42a41")
    elif code == "JP":
        d.rectangle((x0,y0,x1,y1), fill="#ffffff")
        r=int(ih*.31); cx=(x0+x1)//2; cy=(y0+y1)//2
        d.ellipse((cx-r,cy-r,cx+r,cy+r), fill="#bc002d")
    elif code == "CN":
        d.rectangle((x0,y0,x1,y1), fill="#de2910")
        star(x0+int(iw*.22), y0+int(ih*.32), int(ih*.25), "#ffde00")
        for px,py in ((.42,.17),(.48,.34),(.47,.55),(.40,.70)):
            star(x0+int(iw*px),y0+int(ih*py),int(ih*.09),"#ffde00")
    elif code == "KR":
        d.rectangle((x0,y0,x1,y1), fill="#ffffff")
        cx=(x0+x1)//2; cy=(y0+y1)//2; r=int(ih*.31)
        d.pieslice((cx-r,cy-r,cx+r,cy+r), 0, 180, fill="#cd2e3a")
        d.pieslice((cx-r,cy-r,cx+r,cy+r), 180, 360, fill="#0047a0")
        d.ellipse((cx-r,cy-r,cx+r,cy+r), outline="#333333", width=1)
    elif code == "SG":
        hstripes(["#ef3340", "#ffffff"])
        cx=x0+int(iw*.28); cy=y0+int(ih*.47); r=int(ih*.23)
        d.ellipse((cx-r,cy-r,cx+r,cy+r), fill="#ffffff")
        d.ellipse((cx-r+4,cy-r-1,cx+r+4,cy+r-1), fill="#ef3340")
        for a in range(0,360,72):
            star(cx+int(math.cos(math.radians(a))*r*.9),cy+int(math.sin(math.radians(a))*r*.9),int(ih*.06),"#ffffff")
    elif code == "HK":
        d.rectangle((x0,y0,x1,y1), fill="#de2910")
        cx=(x0+x1)//2; cy=(y0+y1)//2; r=int(ih*.22)
        for a in range(0,360,72):
            px=cx+math.cos(math.radians(a))*r*.85; py=cy+math.sin(math.radians(a))*r*.85
            d.ellipse((px-3,py-3,px+3,py+3),fill="#ffffff")
        d.ellipse((cx-2,cy-2,cx+2,cy+2),fill="#ffffff")
    elif code == "AU" or code == "NZ":
        d.rectangle((x0,y0,x1,y1), fill="#012169")
        # Simplified Union Jack canton and Southern Cross stars.
        cw=int(iw*.48); ch=int(ih*.55)
        d.line((x0,y0,x0+cw,y0+ch),fill="#ffffff",width=5)
        d.line((x0+cw,y0,x0,y0+ch),fill="#ffffff",width=5)
        d.rectangle((x0,y0+int(ch*.39),x0+cw,y0+int(ch*.61)),fill="#ffffff")
        d.rectangle((x0+int(cw*.42),y0,x0+int(cw*.58),y0+ch),fill="#ffffff")
        d.rectangle((x0,y0+int(ch*.44),x0+cw,y0+int(ch*.56)),fill="#c8102e")
        d.rectangle((x0+int(cw*.46),y0,x0+int(cw*.54),y0+ch),fill="#c8102e")
        points=[(.76,.28),(.87,.51),(.70,.69),(.91,.77)]
        for px,py in points:
            star(x0+int(iw*px),y0+int(ih*py),int(ih*.10),"#ffffff" if code=="AU" else "#cc142b")
    elif code == "CA":
        vstripes(["#d80621", "#ffffff", "#d80621"], [1,2,1])
        cx=(x0+x1)//2; cy=(y0+y1)//2
        leaf=[(cx,cy-9),(cx+2,cy-4),(cx+7,cy-6),(cx+5,cy),(cx+8,cy+2),(cx+2,cy+2),(cx+3,cy+8),(cx-3,cy+8),(cx-2,cy+2),(cx-8,cy+2),(cx-5,cy),(cx-7,cy-6),(cx-2,cy-4)]
        d.polygon(leaf, fill="#d80621")
    elif code == "BR":
        d.rectangle((x0,y0,x1,y1), fill="#009739")
        cx=(x0+x1)//2; cy=(y0+y1)//2
        d.polygon([(cx,y0+3),(x1-3,cy),(cx,y1-3),(x0+3,cy)], fill="#ffdf00")
        r=int(ih*.29); d.ellipse((cx-r,cy-r,cx+r,cy+r),fill="#002776")
    elif code == "MX":
        vstripes(["#006847", "#ffffff", "#ce1126"])
        cx=(x0+x1)//2; cy=(y0+y1)//2
        d.ellipse((cx-3,cy-3,cx+3,cy+3),fill="#8b6f47")
    elif code == "ZA":
        d.rectangle((x0,y0,x1,y1), fill="#002395")
        d.rectangle((x0,y0,x1,y0+int(ih*.42)),fill="#de3831")
        d.polygon([(x0,y0+int(ih*.34)),(x0+int(iw*.36),y0+int(ih*.34)),(x0+int(iw*.60),cy if False else y0+int(ih*.5)),(x0+int(iw*.36),y0+int(ih*.66)),(x0,y0+int(ih*.66))],fill="#ffffff")
        d.polygon([(x0,y0+int(ih*.40)),(x0+int(iw*.35),y0+int(ih*.40)),(x0+int(iw*.58),y0+int(ih*.5)),(x0+int(iw*.35),y0+int(ih*.60)),(x0,y0+int(ih*.60))],fill="#ffb81c")
        d.polygon([(x0,y0+int(ih*.46)),(x0+int(iw*.34),y0+int(ih*.46)),(x0+int(iw*.55),y0+int(ih*.5)),(x0+int(iw*.34),y0+int(ih*.54)),(x0,y0+int(ih*.54))],fill="#007749")
        d.polygon([(x0,y0+int(ih*.5)),(x0+int(iw*.30),y0+int(ih*.5)),(x0,y0+int(ih*.72))],fill="#000000")
    elif code == "EG": hstripes(["#ce1126", "#ffffff", "#000000"])
    elif code == "IL":
        d.rectangle((x0,y0,x1,y1),fill="#ffffff")
        d.rectangle((x0,y0+int(ih*.18),x1,y0+int(ih*.28)),fill="#0038b8")
        d.rectangle((x0,y1-int(ih*.28),x1,y1-int(ih*.18)),fill="#0038b8")
        cx=(x0+x1)//2; cy=(y0+y1)//2
        d.polygon([(cx,cy-6),(cx+6,cy+4),(cx-6,cy+4)],outline="#0038b8",fill=None)
        d.polygon([(cx,cy+6),(cx+6,cy-4),(cx-6,cy-4)],outline="#0038b8",fill=None)
    elif code == "UA": hstripes(["#0057b7", "#ffd700"])
    elif code == "RO": vstripes(["#002b7f", "#fcd116", "#ce1126"])
    elif code == "BG": hstripes(["#ffffff", "#00966e", "#d62612"])
    elif code == "GR":
        hstripes(["#0d5eaf", "#ffffff", "#0d5eaf", "#ffffff", "#0d5eaf", "#ffffff", "#0d5eaf", "#ffffff", "#0d5eaf"])
        cw=int(iw*.42); ch=int(ih*.56)
        d.rectangle((x0,y0,x0+cw,y0+ch),fill="#0d5eaf")
        d.rectangle((x0+int(cw*.4),y0,x0+int(cw*.6),y0+ch),fill="#ffffff")
        d.rectangle((x0,y0+int(ch*.42),x0+cw,y0+int(ch*.58)),fill="#ffffff")
    elif code == "PT":
        vstripes(["#006600", "#ff0000"], [2,3])
        cx=x0+int(iw*.4); cy=(y0+y1)//2
        d.ellipse((cx-4,cy-5,cx+4,cy+5),fill="#ffcc00",outline="#ffffff")
    elif code == "IE": vstripes(["#169b62", "#ffffff", "#ff883e"])
    elif code == "IS": nordic("#003897", "#d72828", "#ffffff")
    elif code == "LU": hstripes(["#ed2939", "#ffffff", "#00a1de"])
    elif code == "TH": hstripes(["#a51931", "#f4f5f8", "#2d2a4a", "#f4f5f8", "#a51931"], [1,1,2,1,1])
    elif code == "MY":
        stripe_h=ih/14
        for i in range(14):
            d.rectangle((x0,y0+round(i*stripe_h),x1,y0+round((i+1)*stripe_h)-1),fill="#cc0001" if i%2==0 else "#ffffff")
        d.rectangle((x0,y0,x0+int(iw*.48),y0+int(ih*.55)),fill="#010066")
        cx=x0+int(iw*.22); cy=y0+int(ih*.27); r=int(ih*.20)
        d.ellipse((cx-r,cy-r,cx+r,cy+r),fill="#ffcc00")
        d.ellipse((cx-r+3,cy-r-1,cx+r+3,cy+r-1),fill="#010066")
        star(x0+int(iw*.39),cy,int(ih*.12),"#ffcc00",points=10)
    elif code == "ID": hstripes(["#ce1126", "#ffffff"])
    elif code == "VN":
        d.rectangle((x0,y0,x1,y1),fill="#da251d")
        star((x0+x1)//2,(y0+y1)//2,int(ih*.34),"#ffdf00")
    elif code == "AR": hstripes(["#74acdf", "#ffffff", "#74acdf"])
    elif code == "CO": hstripes(["#fcd116", "#003893", "#ce1126"], [2,1,1])
    elif code == "PE": vstripes(["#d91023", "#ffffff", "#d91023"])
    elif code == "CL":
        hstripes(["#ffffff", "#d52b1e"], [1,1])
        d.rectangle((x0,y0,x0+int(iw*.34),y0+int(ih*.5)),fill="#0039a6")
        star(x0+int(iw*.17),y0+int(ih*.25),int(ih*.15),"#ffffff")
    elif code == "NG": vstripes(["#008751", "#ffffff", "#008751"])
    elif code == "GH":
        hstripes(["#ce1126", "#fcd116", "#006b3f"])
        star((x0+x1)//2,y0+int(ih*.5),int(ih*.23),"#000000")
    elif code == "KE":
        hstripes(["#000000", "#ffffff", "#bb0000", "#ffffff", "#006600"], [2,0.5,3,0.5,2])
    elif code == "KZ":
        d.rectangle((x0,y0,x1,y1),fill="#00afca")
        cx=(x0+x1)//2; cy=(y0+y1)//2
        d.ellipse((cx-4,cy-4,cx+4,cy+4),outline="#ffcc00",width=2)
        d.line((cx-10,cy,cx+10,cy),fill="#ffcc00",width=1)
        star(x0+int(iw*.82),cy,int(ih*.20),"#ffcc00")
    elif code == "AM": hstripes(["#d90012", "#0033a0", "#f2a800"])
    elif code == "MD":
        vstripes(["#0046ae", "#ffd200", "#cc092f"])
        cx, cy = x0 + int(iw * .5), (y0 + y1) // 2
        sw, sh = int(iw * .18), int(ih * .48)
        d.rectangle((cx-sw//2, cy-sh//2, cx+sw//2, cy+sh//2), fill="#c8102e", outline="#f4d03f", width=2)
        d.line((cx, cy-sh//2+2, cx, cy+sh//2-2), fill="#f4d03f", width=1)
        d.line((cx-sw//2+2, cy, cx+sw//2-2, cy), fill="#f4d03f", width=1)
    elif code == "TW":
        d.rectangle((x0, y0, x1, y1), fill="#fe0000")
        cw, ch = int(iw * .48), int(ih * .58)
        d.rectangle((x0, y0, x0+cw, y0+ch), fill="#000095")
        cx, cy, radius = x0 + cw//2, y0 + ch//2, int(min(cw, ch)*.26)
        d.ellipse((cx-radius, cy-radius, cx+radius, cy+radius), fill="#ffffff")
        for angle in range(0, 360, 30):
            rad = math.radians(angle)
            ex = cx + int(math.cos(rad) * radius * 1.45)
            ey = cy + int(math.sin(rad) * radius * 1.45)
            d.line((cx, cy, ex, ey), fill="#ffffff", width=1)
    elif code == "GE":
        d.rectangle((x0,y0,x1,y1),fill="#ffffff")
        d.rectangle((x0+int(iw*.44),y0,x0+int(iw*.56),y1),fill="#ff0000")
        d.rectangle((x0,y0+int(ih*.42),x1,y0+int(ih*.58)),fill="#ff0000")
        for cx,cy in ((x0+int(iw*.22),y0+int(ih*.22)),(x0+int(iw*.78),y0+int(ih*.22)),(x0+int(iw*.22),y0+int(ih*.78)),(x0+int(iw*.78),y0+int(ih*.78))):
            star(cx,cy,int(ih*.09),"#ff0000")
    elif code == "BY": hstripes(["#d22730", "#009739"], [2,1])
    elif code == "HU": hstripes(["#ce2939", "#ffffff", "#477050"])
    elif code == "EE": hstripes(["#4891d9", "#000000", "#ffffff"])
    elif code == "LT": hstripes(["#fdb913", "#006a44", "#c1272d"])
    elif code == "LV": hstripes(["#9e3039", "#ffffff", "#9e3039"], [2,1,2])
    elif code == "HR": hstripes(["#ff0000", "#ffffff", "#171796"])
    elif code == "RS": hstripes(["#c6363c", "#0c4076", "#ffffff"])
    elif code == "SK": hstripes(["#ffffff", "#0b4ea2", "#ee1c25"])
    elif code == "SI": hstripes(["#ffffff", "#005da4", "#ed1c24"])
    elif code == "AL":
        d.rectangle((x0,y0,x1,y1),fill="#e41e20")
        # Small black double-headed eagle silhouette.
        cx=(x0+x1)//2; cy=(y0+y1)//2
        d.ellipse((cx-5,cy-3,cx+5,cy+4),fill="#111111")
        d.polygon([(cx,cy),(cx-12,cy-6),(cx-5,cy+2),(cx-11,cy+6),(cx,cy+3),(cx+11,cy+6),(cx+5,cy+2),(cx+12,cy-6)],fill="#111111")
    elif code == "AZ":
        hstripes(["#00b5e2", "#ef3340", "#509e2f"])
        cx=(x0+x1)//2; cy=(y0+y1)//2
        d.ellipse((cx-4,cy-4,cx+4,cy+4),fill="#ffffff")
        d.ellipse((cx-2,cy-4,cx+6,cy+4),fill="#ef3340")
        star(cx+7,cy,3,"#ffffff")
    elif code == "JP":
        d.rectangle((x0,y0,x1,y1),fill="#ffffff")
        r=int(ih*.31); cx=(x0+x1)//2; cy=(y0+y1)//2
        d.ellipse((cx-r,cy-r,cx+r,cy+r),fill="#bc002d")
    else:
        # No fabricated national flag: countries without a local artwork are
        # left without an icon instead of showing a misleading flag.
        return None

    # Light border keeps white flags visible on both table themes.
    d.rectangle((x0, y0, x1, y1), outline="#7d8790", width=1)
    resample = getattr(Image, "Resampling", Image).LANCZOS
    return image.resize((width, height), resample)

# Hostname-only heuristics for the virtual Military & Law Enforcement category.
# Tokens are matched as complete DNS labels or hyphen-delimited components, so
# names such as "modem.example.net" and "navyblue.example.net" do not match.
PROTECTED_SERVICE_HOST_TOKENS = frozenset({
    "mod", "defence", "defense", "army", "navy", "military",
    "police", "gendarmerie", "constabulary",
})


def is_military_host(host: str) -> bool:
    """Classify .mil hosts and explicit military/law-enforcement name tokens.

    A final .mil suffix is a strong namespace signal. Other terms (MOD,
    defence/defense, army, navy, police, etc.) are heuristic indicators and
    must appear as a complete DNS label or a hyphen-delimited token. IP
    literals are never classified from their address alone.
    """
    value = str(host or "").strip().casefold().rstrip(".")
    if not value:
        return False
    if "://" in value or value.startswith("//"):
        try:
            parsed = urllib.parse.urlsplit(value if "://" in value else "https:" + value)
            value = (parsed.hostname or "").casefold().rstrip(".")
        except ValueError:
            return False
    if value.startswith("[") and "]" in value:
        value = value[1:value.index("]")]
    elif value.count(":") == 1:
        value, port = value.rsplit(":", 1)
        if not port.isdigit():
            return False
    try:
        ipaddress.ip_address(value)
        return False
    except ValueError:
        pass

    # The official .mil namespace is checked before keyword heuristics.
    if value == "mil" or value.endswith(".mil"):
        return True

    # Exact tokens only: dot-separated labels and hyphen-separated components.
    # This intentionally avoids loose substring checks such as "navyblue".
    tokens = {token for token in re.split(r"[.\-]+", value) if token}
    return bool(tokens.intersection(PROTECTED_SERVICE_HOST_TOKENS))


def military_country() -> dict[str, str]:
    """Localized virtual category for military and law-enforcement hosts."""
    return {"code": "MIL", "fa": "نظامی و انتظامی", "en": "Military & Law Enforcement"}


def render_military_flag(width: int = 36, height: int = 24) -> Image.Image:
    """Draw a compact monochrome police-officer emblem locally (black and white only)."""
    # Draw against a normalized 36x24 canvas so this also works at the flag-column ratio.
    scale = max(2, int(round(min(width / 36.0, height / 24.0) * 6)))
    canvas_w, canvas_h = 36 * scale, 24 * scale
    image = Image.new("RGB", (canvas_w, canvas_h), "#ffffff")
    draw = ImageDraw.Draw(image)
    black, white = "#000000", "#ffffff"
    border = max(1, scale // 2)
    draw.rounded_rectangle((border, border, canvas_w-border-1, canvas_h-border-1),
                           radius=2*scale, fill=white, outline=black, width=border)
    cx = canvas_w // 2
    # Uniform shoulders and chest, sized to remain inside the 3:2 flag cell.
    draw.polygon([
        (7*scale, 23*scale), (8*scale, 19*scale), (11*scale, 17*scale),
        (14*scale, 16*scale), (22*scale, 16*scale), (25*scale, 17*scale),
        (28*scale, 19*scale), (29*scale, 23*scale),
    ], fill=black)
    # Neck and white shirt collar.
    draw.rectangle((16*scale, 14*scale, 20*scale, 19*scale), fill=white, outline=black, width=max(1, scale//3))
    draw.polygon([(14*scale, 16*scale), (18*scale, 19*scale), (22*scale, 16*scale),
                  (20*scale, 22*scale), (18*scale, 23*scale), (16*scale, 22*scale)],
                 fill=white, outline=black)
    draw.polygon([(17*scale, 18*scale), (19*scale, 18*scale), (19*scale, 22*scale),
                  (18*scale, 23*scale), (17*scale, 22*scale)], fill=black)
    # Face and ears.
    draw.ellipse((13*scale, 6*scale, 23*scale, 18*scale), fill=white, outline=black, width=max(1, scale//2))
    draw.ellipse((11*scale, 10*scale, 14*scale, 14*scale), fill=white, outline=black, width=max(1, scale//3))
    draw.ellipse((22*scale, 10*scale, 25*scale, 14*scale), fill=white, outline=black, width=max(1, scale//3))
    # Police cap with a clear black brim and small white badge.
    draw.pieslice((11*scale, 2*scale, 25*scale, 13*scale), 180, 360,
                  fill=black, outline=black, width=max(1, scale//2))
    draw.rectangle((11*scale, 8*scale, 25*scale, 10*scale), fill=black)
    draw.line((12*scale, 10*scale, 24*scale, 10*scale), fill=white, width=max(1, scale//2))
    draw.ellipse((17*scale, 5*scale, 19*scale, 7*scale), fill=white, outline=black, width=max(1, scale//3))
    # A couple of small black facial details give the icon definition at 36x24.
    draw.point((16*scale, 12*scale), fill=black)
    draw.point((20*scale, 12*scale), fill=black)
    draw.arc((16*scale, 12*scale, 20*scale, 16*scale), 10, 170, fill=black, width=max(1, scale//3))
    resample = getattr(Image, "Resampling", Image).LANCZOS
    return image.resize((max(1, width), max(1, height)), resample)


def unknown_country() -> dict[str, str]:
    return {"fa": "نامشخص", "en": "Unknown", "code": ""}


def resolve_country(host: str, stop_event: threading.Event | None = None) -> dict[str, str]:
    """Resolve approximate country from public IP; classify protected hosts locally."""
    if is_military_host(host):
        return military_country()
    host_key = host.casefold()
    with _COUNTRY_CACHE_LOCK:
        cached = _COUNTRY_HOST_CACHE.get(host_key)
        if cached is not None:
            return cached.copy()
    if stop_event and stop_event.is_set():
        return unknown_country()
    try:
        public_ip = _get_public_ip(host)
        if not public_ip:
            country_data = unknown_country()
        else:
            with _COUNTRY_CACHE_LOCK:
                country_data = _COUNTRY_CACHE.get(public_ip)
            if country_data is None:
                if stop_event and stop_event.is_set():
                    return unknown_country()
                url = "https://ipwho.is/" + urllib.parse.quote(public_ip, safe="")
                request = urllib.request.Request(
                    url,
                    headers={"User-Agent": "TimeServerTester/5.0", "Accept": "application/json"},
                )
                with urllib.request.urlopen(request, timeout=COUNTRY_TIMEOUT) as response:
                    payload = response.read(32_768)
                data = json.loads(payload.decode("utf-8", "replace"))
                if data.get("success") is True:
                    code = str(data.get("country_code", "")).strip().upper()
                    english = str(data.get("country", "")).strip() or code or "Unknown"
                    country_data = {
                        "code": code,
                        "en": english,
                        "fa": COUNTRY_NAMES_FA.get(code, english),
                    }
                else:
                    country_data = unknown_country()
                with _COUNTRY_CACHE_LOCK:
                    _COUNTRY_CACHE[public_ip] = country_data.copy()
                    if len(_COUNTRY_CACHE) > MAX_COUNTRY_CACHE_ENTRIES:
                        _COUNTRY_CACHE.pop(next(iter(_COUNTRY_CACHE)))
        with _COUNTRY_CACHE_LOCK:
            _COUNTRY_HOST_CACHE[host_key] = country_data.copy()
            if len(_COUNTRY_HOST_CACHE) > MAX_COUNTRY_CACHE_ENTRIES:
                _COUNTRY_HOST_CACHE.pop(next(iter(_COUNTRY_HOST_CACHE)))
        return country_data
    except Exception:
        with _COUNTRY_CACHE_LOCK:
            _COUNTRY_HOST_CACHE[host_key] = unknown_country()
            if len(_COUNTRY_HOST_CACHE) > MAX_COUNTRY_CACHE_ENTRIES:
                _COUNTRY_HOST_CACHE.pop(next(iter(_COUNTRY_HOST_CACHE)))
        return unknown_country()


def _system_exe(name: str) -> str:
    windows_dir = os.environ.get("SystemRoot", r"C:\Windows")
    system_dir = os.path.join(windows_dir, "System32")
    candidate = os.path.join(system_dir, name)
    return candidate if os.path.isfile(candidate) else name


def kill_active_processes() -> None:
    with _ACTIVE_PROCESSES_LOCK:
        processes = list(_ACTIVE_PROCESSES)
    for process in processes:
        try:
            if process.poll() is None:
                process.kill()
            try:
                process.wait(timeout=1.0)
            except subprocess.TimeoutExpired:
                pass
        except (OSError, ProcessLookupError):
            pass


class CommandCancelled(RuntimeError):
    pass


def run_command(args: list[str], timeout: float = 25, cancel_event: threading.Event | None = None) -> subprocess.CompletedProcess:
    if os.name != "nt":
        raise OSError("Windows command unavailable on this operating system")
    creation_flags = getattr(subprocess, "CREATE_NO_WINDOW", 0)
    startup_info = subprocess.STARTUPINFO()
    startup_info.dwFlags |= subprocess.STARTF_USESHOWWINDOW
    process = subprocess.Popen(
        args, stdout=subprocess.PIPE, stderr=subprocess.PIPE, text=True,
        errors="replace", shell=False, creationflags=creation_flags,
        startupinfo=startup_info,
    )
    with _ACTIVE_PROCESSES_LOCK:
        _ACTIVE_PROCESSES.add(process)
    deadline = time.monotonic() + timeout
    try:
        while True:
            if cancel_event and cancel_event.is_set():
                try:
                    process.kill()
                except OSError:
                    pass
                process.communicate()
                raise CommandCancelled()
            remaining = deadline - time.monotonic()
            if remaining <= 0:
                try:
                    process.kill()
                except OSError:
                    pass
                stdout, stderr = process.communicate()
                raise subprocess.TimeoutExpired(args, timeout, output=stdout, stderr=stderr)
            try:
                stdout, stderr = process.communicate(timeout=min(0.25, remaining))
                return subprocess.CompletedProcess(args, process.returncode, stdout, stderr)
            except subprocess.TimeoutExpired:
                continue
    finally:
        if process.poll() is None:
            try:
                process.kill()
            except OSError:
                pass
            try:
                process.communicate(timeout=1)
            except Exception:
                pass
        with _ACTIVE_PROCESSES_LOCK:
            _ACTIVE_PROCESSES.discard(process)


def _command_output(result: subprocess.CompletedProcess) -> str:
    return (result.stdout or result.stderr or "").strip()


def _ensure_time_service_running(cancel_event: threading.Event | None = None) -> None:
    sc = _system_exe("sc.exe")
    config = run_command([sc, "config", "w32time", "start=", "auto"], 15, cancel_event)
    if config.returncode != 0:
        raise RuntimeError(_command_output(config) or f"Exit code {config.returncode}")
    query = run_command([sc, "query", "w32time"], 10, cancel_event)
    if query.returncode != 0:
        raise RuntimeError(_command_output(query) or f"Exit code {query.returncode}")
    if "RUNNING" not in (query.stdout or "").upper():
        start = run_command([sc, "start", "w32time"], 15, cancel_event)
        if start.returncode != 0:
            check = run_command([sc, "query", "w32time"], 10, cancel_event)
            if "RUNNING" not in (check.stdout or "").upper():
                raise RuntimeError(_command_output(start) or f"Exit code {start.returncode}")
    deadline = time.monotonic() + 12
    while time.monotonic() < deadline:
        if cancel_event and cancel_event.is_set():
            raise CommandCancelled()
        state = run_command([sc, "query", "w32time"], 10, cancel_event)
        if "RUNNING" in (state.stdout or "").upper():
            return
        if cancel_event:
            if cancel_event.wait(0.4):
                raise CommandCancelled()
        else:
            time.sleep(0.4)
    raise TimeoutError("Windows Time service did not enter RUNNING state")


def update_control_panel_server(host: str) -> None:
    if os.name != "nt":
        raise OSError("Windows Control Panel settings are only available on Windows")
    import winreg
    wow64 = getattr(winreg, "KEY_WOW64_64KEY", 0) if sys.maxsize > 2**32 else 0
    access = winreg.KEY_READ | winreg.KEY_WRITE | wow64
    servers_path = r"SOFTWARE\Microsoft\Windows\CurrentVersion\DateTime\Servers"
    with winreg.CreateKeyEx(winreg.HKEY_LOCAL_MACHINE, servers_path, 0, access) as key:
        values: dict[str, str] = {}
        index = 0
        while True:
            try:
                name, value, _kind = winreg.EnumValue(key, index)
            except OSError:
                break
            values[str(name)] = str(value)
            index += 1
        selected_slot = next(
            (name for name, value in values.items() if name.isdigit() and value.strip().casefold() == host.casefold()),
            None,
        )
        if selected_slot is None:
            used = {name for name in values if name.isdigit()}
            slot_number = 1
            while str(slot_number) in used:
                slot_number += 1
            selected_slot = str(slot_number)
            winreg.SetValueEx(key, selected_slot, 0, winreg.REG_SZ, host)
        winreg.SetValueEx(key, "", 0, winreg.REG_SZ, selected_slot)
        default_value, _kind = winreg.QueryValueEx(key, "")
        displayed_value, _kind = winreg.QueryValueEx(key, str(default_value))
        if str(displayed_value).strip().casefold() != host.casefold():
            raise RuntimeError("Internet Time Server selection verification failed")
    parameters_path = r"SYSTEM\CurrentControlSet\Services\W32Time\Parameters"
    with winreg.OpenKey(winreg.HKEY_LOCAL_MACHINE, parameters_path, 0, access) as key:
        peer_value = f"{host},0x8"
        winreg.SetValueEx(key, "NtpServer", 0, winreg.REG_SZ, peer_value)
        stored_peer, _kind = winreg.QueryValueEx(key, "NtpServer")
        if str(stored_peer).strip().casefold() != peer_value.casefold():
            raise RuntimeError("Windows Time NtpServer value verification failed")


def sync_windows(host: str, cancel_event: threading.Event | None = None) -> dict:
    if os.name != "nt":
        return {"ok": False, "error_key": "sync_windows_only", "error_detail": ""}
    if not admin():
        return {"ok": False, "error_key": "admin_required", "error_detail": ""}
    before = dt.datetime.now().astimezone()
    monotonic_before = time.perf_counter()
    w32tm = _system_exe("w32tm.exe")
    try:
        if cancel_event and cancel_event.is_set():
            raise CommandCancelled()
        configured = run_command(
            [w32tm, "/config", f"/manualpeerlist:{host},0x8", "/syncfromflags:manual", "/update"],
            20, cancel_event,
        )
        if configured.returncode != 0:
            return {"ok": False, "error_key": "w32tm_config_failed", "error_detail": _command_output(configured) or f"Exit code {configured.returncode}"}
        try:
            _ensure_time_service_running(cancel_event)
        except CommandCancelled:
            raise
        except TimeoutError as exc:
            return {"ok": False, "error_key": "service_start_timeout", "error_detail": str(exc)}
        except RuntimeError as exc:
            detail = str(exc)
            if "Exit code" in detail:
                return {"ok": False, "error_key": "service_start_failed", "error_detail": detail}
            return {"ok": False, "error_key": "service_config_failed", "error_detail": detail}
        synchronized = run_command([w32tm, "/resync", "/rediscover"], 45, cancel_event)
        if synchronized.returncode != 0:
            return {"ok": False, "error_key": "resync_failed", "error_detail": _command_output(synchronized) or f"Exit code {synchronized.returncode}"}
        # A zero exit code only confirms that Windows accepted the request. Verify
        # that the active source is the Control Panel-selected peer, not Local CMOS Clock.
        source_check = run_command([w32tm, "/query", "/source"], 10, cancel_event)
        if source_check.returncode != 0:
            return {"ok": False, "error_key": "sync_verify_failed", "error_detail": _command_output(source_check) or f"Source query exit code {source_check.returncode}"}
        active_source = _command_output(source_check).strip()
        source_folded = active_source.casefold().rstrip(".")
        expected_folded = host.casefold().rstrip(".")
        source_matches = bool(active_source) and (
            expected_folded in source_folded or source_folded in expected_folded
        )
        if not source_matches:
            try:
                expected_ips = {item[4][0].casefold() for item in socket.getaddrinfo(host, 123, type=socket.SOCK_DGRAM)}
                source_matches = any(ip in source_folded for ip in expected_ips)
            except OSError:
                pass
        if not source_matches:
            return {"ok": False, "error_key": "sync_verify_failed", "error_detail": f"Selected server: {host}; active source: {active_source or 'unknown'}"}
        status_check = run_command([w32tm, "/query", "/status"], 10, cancel_event)
        if status_check.returncode != 0:
            return {"ok": False, "error_key": "sync_verify_failed", "error_detail": _command_output(status_check) or f"Status query exit code {status_check.returncode}"}
        cp_warning = ""
        try:
            update_control_panel_server(host)
        except Exception as exc:
            cp_warning = str(exc) or type(exc).__name__
            _raw_log("control_panel_failed", f"{host}: {cp_warning}")
        after = dt.datetime.now().astimezone()
        elapsed = time.perf_counter() - monotonic_before
        correction = after - before - dt.timedelta(seconds=elapsed)
        return {
            "ok": True, "before": before, "after": after, "diff": correction,
            "message": _command_output(synchronized), "active_source": active_source,
            "control_panel_updated": not bool(cp_warning), "control_panel_warning": cp_warning,
        }
    except CommandCancelled:
        return {"ok": False, "error_key": "sync_cancelled", "error_detail": ""}
    except subprocess.TimeoutExpired:
        return {"ok": False, "error_key": "command_timeout", "error_detail": ""}
    except Exception as exc:
        return {"ok": False, "error_key": "app_unexpected", "error_detail": str(exc) or type(exc).__name__}


def _windows_pythonw_executable() -> str:
    """Return pythonw.exe for source-mode background startup."""
    executable = os.path.abspath(sys.executable)
    if os.path.basename(executable).lower() in ("python.exe", "python3.exe"):
        candidate = os.path.join(os.path.dirname(executable), "pythonw.exe")
        if os.path.isfile(candidate):
            return candidate
    return executable


def _startup_command() -> str:
    if getattr(sys, "frozen", False):
        return subprocess.list2cmdline([os.path.abspath(sys.executable), "--tray-start"])
    return subprocess.list2cmdline([_windows_pythonw_executable(), os.path.abspath(__file__), "--tray-start"])


def set_auto_sync_startup(enabled: bool) -> None:
    """Register/remove current-user logon startup without requiring machine-wide changes."""
    if os.name != "nt":
        raise OSError("Windows startup registration is only available on Windows")
    import winreg
    run_key = r"Software\Microsoft\Windows\CurrentVersion\Run"
    with winreg.CreateKeyEx(winreg.HKEY_CURRENT_USER, run_key, 0, winreg.KEY_SET_VALUE | winreg.KEY_QUERY_VALUE) as key:
        if enabled:
            command = _startup_command()
            # Windows documents a 260-character command-line limit for Run entries.
            if len(command) > 250:
                raise ValueError("Application startup command is too long for the Windows Run registry value")
            winreg.SetValueEx(key, AUTO_SYNC_STARTUP_VALUE, 0, winreg.REG_SZ, command)
        else:
            try:
                winreg.DeleteValue(key, AUTO_SYNC_STARTUP_VALUE)
            except FileNotFoundError:
                pass


def read_control_panel_time_server() -> str | None:
    """Read the currently selected Control Panel > Internet Time server."""
    if os.name != "nt":
        return None
    import winreg
    wow64 = getattr(winreg, "KEY_WOW64_64KEY", 0) if sys.maxsize > 2**32 else 0
    access = winreg.KEY_READ | wow64
    servers_path = r"SOFTWARE\Microsoft\Windows\CurrentVersion\DateTime\Servers"
    try:
        with winreg.OpenKey(winreg.HKEY_LOCAL_MACHINE, servers_path, 0, access) as key:
            slot, _kind = winreg.QueryValueEx(key, "")
            host, _kind = winreg.QueryValueEx(key, str(slot))
            host = str(host).strip()
            if host and re.fullmatch(r"[A-Za-z0-9._:-]+", host):
                return host
    except OSError:
        pass
    parameters_path = r"SYSTEM\CurrentControlSet\Services\W32Time\Parameters"
    try:
        with winreg.OpenKey(winreg.HKEY_LOCAL_MACHINE, parameters_path, 0, access) as key:
            value, _kind = winreg.QueryValueEx(key, "NtpServer")
        host = str(value).strip().split()[0].split(",")[0]
        return host if re.fullmatch(r"[A-Za-z0-9._:-]+", host) else None
    except (OSError, IndexError):
        return None


def _main_instance_is_running() -> bool:
    """Check the app mutex without attempting to take ownership of it."""
    if os.name != "nt":
        return False
    try:
        import ctypes
        kernel32 = ctypes.WinDLL("kernel32", use_last_error=True)
        kernel32.OpenMutexW.argtypes = [ctypes.c_uint, ctypes.c_bool, ctypes.c_wchar_p]
        kernel32.OpenMutexW.restype = ctypes.c_void_p
        handle = kernel32.OpenMutexW(0x00100000, False, SINGLE_INSTANCE_MUTEX_NAME)
        if handle:
            kernel32.CloseHandle.argtypes = [ctypes.c_void_p]
            kernel32.CloseHandle.restype = ctypes.c_bool
            kernel32.CloseHandle(handle)
            return True
    except Exception as exc:
        _raw_log("app_unexpected", f"Main instance mutex check failed: {exc}")
    return False


def _write_auto_sync_result(result: dict) -> None:
    """Atomically write result for the resident UI or the standalone notifier."""
    temp_path = AUTO_SYNC_RESULT_PATH + ".tmp"
    os.makedirs(APP_DIR, exist_ok=True)
    with open(temp_path, "w", encoding="utf-8") as output:
        json.dump(result, output, ensure_ascii=False, indent=2)
        output.flush()
        os.fsync(output.fileno())
    os.replace(temp_path, AUTO_SYNC_RESULT_PATH)


def _show_auto_sync_helper_notification(result: dict) -> bool:
    """Display a short tray notification when the resident UI is not running."""
    message = (tr("auto_sync_success_notification", result.get("language", "fa"), host=result.get("host", ""))
               if result.get("ok") else
               tr("auto_sync_failure_notification", result.get("language", "fa"),
                  host=result.get("host") or "-", detail=result.get("error_detail") or result.get("error_key") or "-"))
    icon = None
    try:
        import pystray
        with Image.open(resource_path("timeserver.ico")) as source:
            icon_image = source.convert("RGBA").resize((64, 64))
        icon = pystray.Icon("TimeServerTesterAutoSync", icon_image, APP)
        icon.run_detached()
        time.sleep(0.5)
        icon.notify(message, APP)
        time.sleep(8)
        icon.stop()
        return True
    except Exception as exc:
        if icon is not None:
            try: icon.stop()
            except Exception: pass
        _raw_log("app_unexpected", f"Automatic sync notification failed: {exc}")
        return False


def run_auto_sync_helper() -> int:
    """Task Scheduler entry point. Applies expiry and total-run limits before syncing."""
    running_as_system = False
    if os.name == "nt":
        try: running_as_system = current_windows_user_sid() == "S-1-5-18"
        except Exception as exc: _raw_log("app_unexpected", f"Could not identify auto-sync task identity: {exc}")
    language = "fa"
    result = {"id": str(time.time_ns()), "ok": False, "host": "", "error_key": "app_unexpected", "error_detail": "", "language": language}
    try:
        settings = load_settings()
        language = settings.get("language", "fa")
        result["language"] = language
        if not settings.get("auto_sync_enabled", False):
            delete_auto_sync_scheduled_task()
            if not running_as_system:
                try: set_auto_sync_startup(False)
                except Exception as cleanup_exc: _raw_log("app_unexpected", f"Auto-sync startup cleanup failed: {cleanup_exc}")
            return 0

        today = dt.datetime.now().astimezone().date()
        expiry = str(settings.get("auto_sync_expiry_date", "") or "").strip()
        if expiry and today > dt.date.fromisoformat(expiry):
            settings["auto_sync_enabled"] = False
            save_settings(settings)
            delete_auto_sync_scheduled_task()
            if not running_as_system:
                try: set_auto_sync_startup(False)
                except Exception as cleanup_exc: _raw_log("app_unexpected", f"Expired auto-sync startup cleanup failed: {cleanup_exc}")
            result.update(error_key="auto_sync_expired", error_detail=tr("auto_sync_expired", language), auto_sync_disabled_after_run=True)
            result["completed_at"] = dt.datetime.now().astimezone().isoformat(timespec="seconds")
            result["notified_by_helper"] = (not _main_instance_is_running() and not running_as_system)
            if result["notified_by_helper"] and not _show_auto_sync_helper_notification(result):
                result["notified_by_helper"] = False
            _write_auto_sync_result(result)
            return 0

        run_limit = int(settings.get("auto_sync_repeat_count", 0) or 0)
        run_count = int(settings.get("auto_sync_run_count", 0) or 0)
        if run_limit > 0 and run_count >= run_limit:
            settings["auto_sync_enabled"] = False
            save_settings(settings)
            delete_auto_sync_scheduled_task()
            if not running_as_system:
                try: set_auto_sync_startup(False)
                except Exception as cleanup_exc: _raw_log("app_unexpected", f"Run-limit auto-sync startup cleanup failed: {cleanup_exc}")
            return 0

        # Jalali monthly tasks contain Gregorian monthly candidate triggers for all
        # possible future date mappings. Filter each candidate against today's exact
        # Jalali date so annual drift and Esfand 30 are handled without false syncs.
        if settings.get("auto_sync_trigger_mode", "schedule") == "schedule" and settings.get("auto_sync_frequency", "daily") == "monthly":
            if not _auto_sync_monthly_date_matches(today, settings):
                return 0

        host = read_control_panel_time_server()
        result["host"] = host or ""
        settings["auto_sync_run_count"] = run_count + 1
        if not save_settings(settings):
            raise OSError("Could not persist the automatic-sync run counter")

        if not host:
            result.update(error_key="auto_sync_no_server", error_detail=tr("auto_sync_no_server", language))
        else:
            sync_result_data = sync_windows(host)
            result.update({
                "ok": bool(sync_result_data.get("ok")),
                "error_key": sync_result_data.get("error_key", ""),
                "error_detail": sync_result_data.get("error_detail", "") or (
                    error_text(sync_result_data.get("error_key", "app_unexpected"), language, detail="-")
                    if not sync_result_data.get("ok") else ""
                ),
                "before": fmt_time(sync_result_data["before"]) if sync_result_data.get("before") else "",
                "after": fmt_time(sync_result_data["after"]) if sync_result_data.get("after") else "",
                "active_source": sync_result_data.get("active_source", ""),
            })

        limit_reached = run_limit > 0 and (run_count + 1) >= run_limit
        one_shot = settings.get("trigger_mode", settings.get("auto_sync_trigger_mode", "schedule")) == "schedule" and settings.get("auto_sync_frequency", "daily") == "once"
        if limit_reached or one_shot:
            settings["auto_sync_enabled"] = False
            save_settings(settings)
            result["auto_sync_disabled_after_run"] = True
            result["auto_sync_disable_reason"] = "count" if limit_reached else "once"
            delete_auto_sync_scheduled_task()
            if not running_as_system:
                try: set_auto_sync_startup(False)
                except Exception as cleanup_exc: _raw_log("app_unexpected", f"Completed auto-sync startup cleanup failed: {cleanup_exc}")

        result["completed_at"] = dt.datetime.now().astimezone().isoformat(timespec="seconds")
        result["notified_by_helper"] = (not _main_instance_is_running() and not running_as_system)
        if result["notified_by_helper"] and not _show_auto_sync_helper_notification(result):
            result["notified_by_helper"] = False
        _write_auto_sync_result(result)
        return 0 if result.get("ok") else 1
    except Exception as exc:
        result.update(error_key="app_unexpected", error_detail=str(exc) or type(exc).__name__)
        result["completed_at"] = dt.datetime.now().astimezone().isoformat(timespec="seconds")
        result["notified_by_helper"] = (not _main_instance_is_running() and not running_as_system)
        if result["notified_by_helper"] and not _show_auto_sync_helper_notification(result):
            result["notified_by_helper"] = False
        try:
            _write_auto_sync_result(result)
        except Exception as write_exc:
            _raw_log("app_unexpected", f"Could not write automatic sync result: {write_exc}")
        _raw_log("app_unexpected", f"Automatic sync helper failed: {result['error_detail']}")
        return 1

def fmt_time(value: dt.datetime) -> str:
    return value.astimezone().strftime("%Y-%m-%d %H:%M:%S.%f")[:-3]


def fmt_diff(value: dt.timedelta) -> str:
    return f"{value.total_seconds() * 1000:+,.0f} ms"


class DirectionalProgressbar(tk.Canvas):
    """A compact progress bar whose fill direction follows the UI language.

    ttk.Progressbar is always filled from its leading left edge with the active
    Tk themes. This canvas implementation keeps the same simple value API used
    by the application while allowing Persian RTL progress to grow from right
    to left.
    """

    def __init__(self, master, maximum: float = 100.0, language: str = "en", **kwargs):
        kwargs.setdefault("height", 18)
        kwargs.setdefault("highlightthickness", 0)
        kwargs.setdefault("bd", 0)
        kwargs.setdefault("takefocus", 0)
        super().__init__(master, **kwargs)
        self.maximum = max(1.0, float(maximum))
        self.value = 0.0
        self.rtl = language == "fa"
        self.palette = {
            "background": "#f3f5f7",
            "trough": "#e9edf2",
            "fill": "#176b35",
            "border": "#d4d8dd",
        }
        self.bind("<Configure>", self._redraw, add="+")

    def __setitem__(self, key, value):
        if key == "value":
            try:
                self.value = max(0.0, min(self.maximum, float(value)))
            except (TypeError, ValueError):
                self.value = 0.0
            self._redraw()
            return
        if key == "maximum":
            try:
                self.maximum = max(1.0, float(value))
            except (TypeError, ValueError):
                self.maximum = 100.0
            self.value = min(self.value, self.maximum)
            self._redraw()
            return
        super().__setitem__(key, value)

    def __getitem__(self, key):
        if key == "value":
            return self.value
        if key == "maximum":
            return self.maximum
        return super().__getitem__(key)

    def set_direction(self, language: str) -> None:
        self.rtl = language == "fa"
        self._redraw()

    def set_palette(self, colors: dict[str, str]) -> None:
        self.palette = {
            "background": colors.get("bg", "#f3f5f7"),
            "trough": colors.get("heading", "#e9edf2"),
            "fill": colors.get("green", "#176b35"),
            "border": colors.get("border", "#d4d8dd"),
        }
        try:
            self.configure(background=self.palette["background"])
        except tk.TclError:
            pass
        self._redraw()

    def _redraw(self, _event=None) -> None:
        try:
            if not self.winfo_exists():
                return
            self.delete("all")
            width = max(1, self.winfo_width())
            height = max(1, self.winfo_height())
            border = self.palette["border"]
            trough = self.palette["trough"]
            self.create_rectangle(
                0.5, 0.5, max(1.5, width - 0.5), max(1.5, height - 0.5),
                fill=trough, outline=border, width=1,
            )
            left, right = 2, max(2, width - 2)
            top, bottom = 2, max(2, height - 2)
            available = max(0, right - left)
            filled = min(available, max(0, int(round(available * self.value / self.maximum))))
            if filled:
                x0 = right - filled if self.rtl else left
                x1 = right if self.rtl else left + filled
                self.create_rectangle(x0, top, max(x0, x1 - 1), max(top, bottom - 1),
                                      fill=self.palette["fill"], outline="")
        except tk.TclError:
            pass


class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self._tracked_after_ids: dict[str, set[str]] = {}
        _ensure_log_file()
        self.settings = load_settings()
        if os.name == "nt" and not self.settings.get("auto_sync_enabled", False):
            try:
                set_auto_sync_startup(False)
            except Exception as cleanup_exc:
                _raw_log("app_unexpected", f"Stale automatic-sync startup entry cleanup failed: {cleanup_exc}")
        self.auto_update_var = tk.BooleanVar(value=self.settings.get("auto_update", True))
        self.gridlines_var = tk.BooleanVar(value=self.settings.get("show_gridlines", True))
        self.language = self.settings["language"]
        self.theme_mode = self.settings["theme"]
        self.applied_theme = detect_windows_theme() if self.theme_mode == "system" else self.theme_mode

        self.title(f"{APP} v{APP_VERSION}")
        self.update_idletasks()
        self._work_area = self._get_monitor_work_area(self)
        self._store_work_area_settings(self._work_area, save=True)
        self._apply_main_window_size(center=True)

        self.servers: list[str] = []
        self.file_path: str | None = None
        self.results: dict[str, dict] = {}
        self.iid_server: dict[str, str] = {}
        self.iid_by_server: dict[str, str] = {}
        self.ordered_iids: list[str] = []
        self.events: queue.Queue = queue.Queue(maxsize=EVENT_QUEUE_SIZE)
        self.worker_threads: list[threading.Thread] = []
        self.background_threads: set[threading.Thread] = set()
        self.background_threads_lock = threading.Lock()
        self.shutdown_deadline = 0.0
        self.shutdown_poll_after_id: str | None = None
        self.activation_poll_after_id: str | None = None
        self.sync_dialog_dismissed = False
        self.update_download_in_progress = False
        self.update_download_cancel_event: threading.Event | None = None
        self.update_download_path: str | None = None
        self.settings_recovery_error = _SETTINGS_RECOVERY_ERROR
        self.worker_count = 0
        self.workers_finished = 0
        self.worker_running = False
        self.worker_stop_requested = False
        self.next_server_index = 0
        self.server_index_lock = threading.Lock()
        self.stop_event = threading.Event()
        self.total = self.done = self.good = self.bad = 0
        self.sort_reverse = {column: False for column in COLS}
        self.context_iid: str | None = None
        self.sync_in_progress = False
        self.sync_wait: tk.Toplevel | None = None
        self.sync_cancel_event: threading.Event | None = None
        self.sync_thread: threading.Thread | None = None
        self.test_finalized = False
        self.closing = False
        self.is_in_tray = False
        self.previous_window_state = "normal"
        self.tray_icon = None
        self.settings_dialog: tk.Toplevel | None = None
        self.auto_sync_dialog: tk.Toplevel | None = None
        self.country_filter_dialog: tk.Toplevel | None = None
        self.country_filter_vars: dict[str, tk.BooleanVar] = {}
        self.country_filter_photos: dict[str, ImageTk.PhotoImage] = {}
        self.country_filter_switches: dict[str, tuple[tk.Canvas, ttk.Label]] = {}
        self.country_filter_status_label: ttk.Label | None = None
        self.country_filter_save_button: ttk.Button | None = None
        self.country_filter_canvas: tk.Canvas | None = None
        self.country_filter_content: ttk.Frame | None = None
        self.country_catalog_by_code: dict[str, dict[str, str]] = {}
        self.country_by_host: dict[str, dict[str, str]] = {}
        self.country_catalog_in_progress = False
        self.worker_country_allowed_snapshot: dict[str, bool] = {}
        self.auto_sync_dialog_vars: dict[str, tk.Variable] = {}
        self.auto_sync_dialog_widgets: dict[str, tk.Widget] = {}
        self.auto_sync_weekday_vars: dict[str, tk.BooleanVar] = {}
        self.auto_sync_combo_maps: dict[str, dict[str, str]] = {}
        self.auto_sync_setup_pending: dict | None = None
        self.reset_cleanup_pending: dict | None = None
        self.auto_sync_watch_after_id: str | None = None
        self.auto_sync_last_result_id = str(self.settings.get("auto_sync_last_notice_id", ""))
        self.auto_sync_start_hidden = "--tray-start" in sys.argv
        self.update_dialog: tk.Toplevel | None = None
        self.update_dialog_widgets: dict[str, tk.Widget] = {}
        self.update_dialog_status: tuple[str, dict] = ("update_latest", {"version": APP_VERSION})
        self.update_offer_dialog: tk.Toplevel | None = None
        self.update_offer_widgets: dict[str, tk.Widget] = {}
        self.pending_update_release: dict | None = None
        self.pending_update_asset: dict | None = None
        self.pending_update_checksum_asset: dict | None = None
        self.last_notified_update_version = str(self.settings.get("update_last_notified_version", ""))
        self.update_check_after_id: str | None = None
        self.update_toaster = None
        self.update_toast_object = None
        self.update_toast_registered = False
        self.about_dialog: tk.Toplevel | None = None
        self.about_dialog_widgets: dict[str, tk.Widget] = {}
        self.settings_dialog_vars: dict[str, tk.StringVar] = {}
        self.settings_dialog_widgets: dict[str, tk.Widget] = {}
        self.settings_display_maps: dict[str, dict[str, str]] = {}
        self.poll_after_id: str | None = None
        self.filter_after_id: str | None = None
        self.pulse_after_id: str | None = None
        self.system_theme_after_id: str | None = None
        self.filter_vars: dict[str, tk.StringVar] = {}
        self.filter_entries: dict[str, ttk.Entry] = {}
        self.filter_groups: dict[str, ttk.Frame] = {}
        self.filter_labels: dict[str, ttk.Label] = {}
        self.view_dirty = False
        self.guide_target: str | None = "download"
        self.pulse_phase = False
        self.colors: dict[str, str] = {}
        self.flag_images: dict[str, ImageTk.PhotoImage | None] = {}
        self.flag_redraw_after_id: str | None = None
        self.gridline_redraw_after_id: str | None = None
        self.table_gridline_widgets: list[tk.Frame] = []
        self.remote_dialog: tk.Toplevel | None = None
        self.remote_dialog_vars: dict[str, tk.StringVar] = {}
        self.remote_dialog_widgets: dict[str, tk.Widget] = {}
        self.remote_download_in_progress = False
        self.remote_download_thread: threading.Thread | None = None
        self.network_check_in_progress = False
        self.network_status_ok: bool | None = None
        self.network_status_details: dict = {}
        self.network_check_thread: threading.Thread | None = None
        self.network_test_in_progress = False
        self.network_test_has_run = False
        self.network_test_thread: threading.Thread | None = None
        self.network_test_stop_event: threading.Event | None = None
        self.network_dialog: tk.Toplevel | None = None
        self.network_tree: ttk.Treeview | None = None
        self.network_dialog_language: str | None = None
        self.network_dialog_requested_size: tuple[int, int] | None = None
        self.network_progress_lbl: ttk.Label | None = None
        self.network_intro_lbl: ttk.Label | None = None
        self.network_exit_btn: ttk.Button | None = None
        self.network_progress_counts: tuple[int, int] = (0, 0)
        self.network_summary_data: dict | None = None
        self.network_endpoints: list[dict] = []
        self.network_summary_lbl: ttk.Label | None = None
        self.network_test_btn: ttk.Button | None = None
        self.network_dialog_rows: dict[str, dict | None] = {}
        self.network_dialog_iids: dict[str, str] = {}
        self.network_sort_column: str | None = None
        self.network_sort_descending = False
        self.network_gridline_widgets: list[tk.Frame] = []
        self.network_gridline_redraw_after_id: str | None = None
        self.network_y_scroll: ttk.Scrollbar | None = None
        self.network_x_scroll: ttk.Scrollbar | None = None

        self.style = ttk.Style(self)
        self.style_setup()
        self.set_icon()
        self._build_menu_bar()
        self.build()
        self.apply_theme(save=False)
        self.apply_language()
        self.update_guidance("download")
        self.protocol("WM_DELETE_WINDOW", self._send_main_to_tray)
        self.bind("<Alt-F4>", self._handle_main_alt_f4, add="+")
        self.bind("<Escape>", self._escape_main_to_tray, add="+")
        self.bind("<Unmap>", self._on_unmap, add="+")
        self.bind("<Configure>", self._remember_window_state, add="+")
        self._schedule_widget_after(self, 100, self._initialize_tray_icon)
        self.activation_poll_after_id = self.after(500, self._poll_activation_signal) if os.name == "nt" else None
        self._schedule_widget_after(self, 1200, self._start_auto_sync_runtime)
        self._main_center_passes = 0
        self._schedule_widget_after(self, 180, self._center_main_window)
        self._schedule_widget_after(self, 650, self._center_main_window)
        self._schedule_widget_after(self, 2500, self._poll_auto_sync_result)
        self._schedule_widget_after(self, 250, self.check_internet_connectivity)
        if self.settings_recovery_error:
            self._schedule_widget_after(self, 450, self._show_settings_recovery_notice)
        self._schedule_widget_after(self, 700, self._show_update_install_error_notice)
        if self.settings.get("auto_update", True):
            # Update checks live only inside this Tk process. This timer is cancelled by close().
            self._schedule_update_check(1800)
        self._schedule_system_theme_check()

    def _get_monitor_work_area(self, window=None) -> tuple[int, int, int, int]:
        """Return the monitor work area (taskbar excluded) for a Tk window."""
        target = window or self
        if os.name == "nt":
            try:
                import ctypes
                from ctypes import wintypes

                class RECT(ctypes.Structure):
                    _fields_ = [("left", wintypes.LONG), ("top", wintypes.LONG),
                                ("right", wintypes.LONG), ("bottom", wintypes.LONG)]

                class MONITORINFO(ctypes.Structure):
                    _fields_ = [("cbSize", wintypes.DWORD), ("rcMonitor", RECT),
                                ("rcWork", RECT), ("dwFlags", wintypes.DWORD)]

                user32 = ctypes.WinDLL("user32", use_last_error=True)
                hwnd = wintypes.HWND(target.winfo_id())
                user32.MonitorFromWindow.argtypes = [wintypes.HWND, wintypes.DWORD]
                user32.MonitorFromWindow.restype = wintypes.HANDLE
                monitor = user32.MonitorFromWindow(hwnd, 2)  # MONITOR_DEFAULTTONEAREST
                if monitor:
                    info = MONITORINFO()
                    info.cbSize = ctypes.sizeof(MONITORINFO)
                    user32.GetMonitorInfoW.argtypes = [wintypes.HANDLE, ctypes.POINTER(MONITORINFO)]
                    user32.GetMonitorInfoW.restype = wintypes.BOOL
                    if user32.GetMonitorInfoW(monitor, ctypes.byref(info)):
                        rect = info.rcWork
                        if rect.right > rect.left and rect.bottom > rect.top:
                            return int(rect.left), int(rect.top), int(rect.right), int(rect.bottom)

                # Fallback to primary monitor's work area if monitor lookup fails.
                rect = RECT()
                user32.SystemParametersInfoW(0x0030, 0, ctypes.byref(rect), 0)  # SPI_GETWORKAREA
                if rect.right > rect.left and rect.bottom > rect.top:
                    return int(rect.left), int(rect.top), int(rect.right), int(rect.bottom)
            except Exception as exc:
                _raw_log("app_unexpected", f"Monitor work-area detection failed: {exc}")

        try:
            width = max(1, int(target.winfo_screenwidth()))
            height = max(1, int(target.winfo_screenheight()))
        except Exception:
            width, height = 1280, 800
        return 0, 0, width, height

    def _store_work_area_settings(self, area: tuple[int, int, int, int], save: bool = False) -> None:
        left, top, right, bottom = area
        self._work_area = area
        self.settings.update({
            "monitor_work_area_x": int(left),
            "monitor_work_area_y": int(top),
            "monitor_work_area_width": max(1, int(right - left)),
            "monitor_work_area_height": max(1, int(bottom - top)),
        })
        if save:
            save_settings(self.settings)

    def _apply_main_window_size(self, center: bool = True) -> None:
        """Apply configured percentage of the current monitor's usable area."""
        area = self._get_monitor_work_area(self)
        self._store_work_area_settings(area, save=False)
        left, top, right, bottom = area
        usable_width, usable_height = max(1, right - left), max(1, bottom - top)
        try:
            percent = min(100, max(50, int(self.settings.get("main_window_percent", 75))))
        except (TypeError, ValueError):
            percent = 75
        width = max(1, min(usable_width, round(usable_width * percent / 100)))
        height = max(1, min(usable_height, round(usable_height * percent / 100)))
        self._initial_window_size = (width, height)
        try:
            self.minsize(min(640, width), min(480, height))
            if percent >= 100:
                # Native maximize uses the Windows work area and keeps the Taskbar visible.
                self.state("zoomed")
            else:
                if self.state() == "zoomed":
                    self.state("normal")
                x = left + (usable_width - width) // 2 if center else self.winfo_x()
                y = top + (usable_height - height) // 2 if center else self.winfo_y()
                self.geometry(f"{width}x{height}+{max(0, x)}+{max(0, y)}")
        except tk.TclError:
            # Fallback geometry is still constrained to the Taskbar-excluded work area.
            try:
                self.state("normal")
                x = left + (usable_width - width) // 2 if center else self.winfo_x()
                y = top + (usable_height - height) // 2 if center else self.winfo_y()
                self.geometry(f"{width}x{height}+{max(0, x)}+{max(0, y)}")
            except tk.TclError:
                pass

    def _set_window_icon(self, window) -> None:
        """Apply the application icon consistently to every regular dialog."""
        try:
            icon_path = resource_path("timeserver.ico")
            if os.path.isfile(icon_path):
                window.iconbitmap(icon_path)
        except Exception as exc:
            _raw_log("app_unexpected", f"Dialog icon load: {exc}")

    def _start_background_thread(self, target, *, name: str, daemon: bool = True) -> threading.Thread:
        """Start a tracked worker so normal application exit can wait for cleanup."""
        def runner():
            try:
                target()
            except BaseException as exc:
                details = "".join(traceback.format_exception(type(exc), exc, exc.__traceback__))
                _raw_log("app_crash", f"Background thread {name} failed\n{details}")
            finally:
                current = threading.current_thread()
                with self.background_threads_lock:
                    self.background_threads.discard(current)

        thread = threading.Thread(target=runner, name=name, daemon=daemon)
        with self.background_threads_lock:
            self.background_threads.add(thread)
        try:
            thread.start()
        except Exception:
            with self.background_threads_lock:
                self.background_threads.discard(thread)
            raise
        return thread

    def _show_settings_recovery_notice(self) -> None:
        if self.closing or not self.settings_recovery_error:
            return
        detail = self.settings_recovery_error
        self.settings_recovery_error = None
        try:
            self._message("error", self.err("settings_read_failed", detail=detail), "settings_title")
        except Exception as exc:
            _raw_log("app_crash", f"Could not show settings recovery notice: {exc}")

    def _send_main_to_tray(self, _event=None):
        """Hide the main window to the system tray; never terminate from the title-bar X."""
        if self.closing:
            return "break"
        if self.tray_icon is None:
            # Normally initialized shortly after startup; retry synchronously if the
            # user presses X before the delayed tray initialization callback runs.
            try:
                self._initialize_tray_icon()
            except Exception as exc:
                _raw_log("app_unexpected", f"Tray initialization retry failed: {exc}")
        if self.tray_icon is None:
            # Do not hide the only accessible window when the tray backend is unavailable.
            try:
                self._message("warning", self.t("tray_unavailable_keep_open"))
            except Exception as exc:
                _raw_log("app_unexpected", f"Tray unavailable notice failed: {exc}")
            return "break"
        try:
            self.iconify()
            self.after_idle(self._minimize_to_tray)
        except tk.TclError as exc:
            _raw_log("app_unexpected", f"Send-to-tray failed: {exc}")
        return "break"

    def _handle_main_alt_f4(self, _event=None):
        return self._send_main_to_tray(_event)

    def _escape_main_to_tray(self, _event=None):
        return self._send_main_to_tray(_event)

    def _schedule_widget_after(self, owner, milliseconds: int, callback):
        """Schedule a Tk callback that is cancelled when its owner closes."""
        owner_key = str(owner)
        holder = {}

        def invoke():
            after_id = holder.get("id")
            bucket = self._tracked_after_ids.get(owner_key)
            if bucket is not None and after_id in bucket:
                bucket.discard(after_id)
                if not bucket:
                    self._tracked_after_ids.pop(owner_key, None)
            if self.closing:
                return
            try:
                if not owner.winfo_exists():
                    return
            except tk.TclError:
                return
            callback()

        after_id = self.after(milliseconds, invoke)
        holder["id"] = after_id
        self._tracked_after_ids.setdefault(owner_key, set()).add(after_id)
        return after_id

    def _cancel_widget_after(self, owner) -> None:
        owner_key = str(owner)
        for after_id in self._tracked_after_ids.pop(owner_key, set()):
            try:
                self.after_cancel(after_id)
            except tk.TclError:
                pass

    def _bind_dialog_shortcuts(self, dialog) -> None:
        """Escape and Alt+F4 close a dialog without accidentally exiting the app."""
        try:
            dialog.bind("<Escape>", lambda _event, target=dialog: self._close_dialog_from_key(target), add="+")
            dialog.bind("<Alt-F4>", lambda _event, target=dialog: self._close_dialog_from_key(target), add="+")
            self._set_window_icon(dialog)
            dialog.bind("<Destroy>", lambda event, target=dialog: self._cancel_widget_after(target) if event.widget is target else None, add="+")
        except tk.TclError:
            pass

    def _close_dialog_from_key(self, dialog):
        if dialog is self.network_dialog:
            self._close_network_test_dialog()
        elif dialog is self.remote_dialog:
            self._close_remote_dialog()
        elif dialog is self.settings_dialog:
            self._close_settings_dialog()
        elif dialog is self.country_filter_dialog:
            self._close_country_filter_dialog()
        elif dialog is self.auto_sync_dialog:
            self._close_auto_sync_dialog()
        elif dialog is self.sync_wait:
            self._dismiss_sync_wait_dialog()
        else:
            try:
                dialog.grab_release()
                dialog.destroy()
            except tk.TclError:
                pass
        return "break"

    def report_callback_exception(self, exc, value, tb) -> None:
        details = "".join(traceback.format_exception(exc, value, tb))
        _raw_log("app_crash", f"Tkinter callback exception\n{details}")

    def _center_main_window(self) -> None:
        """Center the main window within the usable monitor area after Tk settles."""
        if self.closing or self.is_in_tray:
            return
        try:
            if self.state() == "zoomed":
                return
            self.update_idletasks()
            width = self.winfo_width()
            height = self.winfo_height()
            if width <= 1 or height <= 1:
                width, height = self._initial_window_size
            left, top, right, bottom = self._get_monitor_work_area(self)
            work_width, work_height = right - left, bottom - top
            x = left + max(0, (work_width - width) // 2)
            y = top + max(0, (work_height - height) // 2)
            self.geometry(f"{width}x{height}+{max(0, x)}+{max(0, y)}")
            # A second pass compensates for late menu/font/layout size adjustments.
            self._main_center_passes = getattr(self, "_main_center_passes", 0) + 1
            if self._main_center_passes < 2 and self.winfo_ismapped():
                self._schedule_widget_after(self, 300, self._center_main_window)
            elif not self.winfo_ismapped():
                self._schedule_widget_after(self, 250, self._center_main_window)
        except tk.TclError:
            pass

    def _build_menu_bar(self) -> None:
        """Build a directional in-window menu bar (right anchored in Persian, left in English)."""
        if getattr(self, "menu_bar_frame", None) is None:
            self.menu_bar_frame = ttk.Frame(self, padding=(8, 2, 8, 2))
            if hasattr(self, "top"):
                self.menu_bar_frame.pack(side="top", fill="x", before=self.top)
            else:
                self.menu_bar_frame.pack(side="top", fill="x")
        else:
            for child in self.menu_bar_frame.winfo_children():
                try:
                    child.destroy()
                except tk.TclError:
                    pass
            if hasattr(self, "top"):
                try:
                    self.menu_bar_frame.pack_configure(before=self.top)
                except tk.TclError:
                    pass

        self.menu_bar = self.menu_bar_frame
        self.menu_buttons = {}
        self.file_menu = None
        self.options_menu = None
        self.export_menu = None
        self.help_menu = None
        definitions = (
            ("file", "menu_file"),
            ("options", "menu_options"),
            ("export", "menu_export"),
            ("help", "menu_help"),
        )
        menu_commands = {
            "file": (
                ("command", "menu_import_link", self.open_remote_dialog),
                ("command", "menu_import_file", self.load),
                ("separator", None, None),
                ("command", "menu_exit", self.close),
            ),
            "options": (
                ("command", "menu_test_internet", self.open_network_test_dialog),
                ("checkbutton", "menu_gridlines", self._toggle_gridlines),
                ("command", "menu_auto_sync", self.open_auto_sync_dialog),
                ("command", "menu_country_filter", self.open_country_filter_dialog),
                ("command", "menu_settings", self.open_settings),
            ),
            "export": (
                # Raster images
                ("command", "export_png", lambda: self.open_export_quality_dialog("png")),
                ("command", "export_jpg", lambda: self.open_export_quality_dialog("jpg")),
                ("separator", None, None),
                # Delimited and structured data
                ("command", "export_txt", self.open_export_delimiter_dialog),
                ("command", "export_csv", lambda: self.export_results("csv")),
                ("command", "export_json", lambda: self.export_results("json")),
                ("command", "export_jsonl", lambda: self.export_results("jsonl")),
                ("command", "export_xml", lambda: self.export_results("xml")),
                ("command", "export_yaml", lambda: self.export_results("yaml")),
                ("command", "export_toml", lambda: self.export_results("toml")),
                ("separator", None, None),
                # Documents and workbook
                ("command", "export_html", lambda: self.export_results("html")),
                ("command", "export_pdf", lambda: self.export_results("pdf")),
                ("command", "export_docx", lambda: self.export_results("docx")),
                ("command", "export_xlsx", lambda: self.export_results("xlsx")),
            ),
            "help": (
                ("command", "menu_update", self.open_update_dialog),
                ("command", "menu_about", self.open_about_dialog),
            ),
        }

        side = "right" if self.language == "fa" else "left"
        anchor = "e" if self.language == "fa" else "w"
        justify = "right" if self.language == "fa" else "left"
        # Packing in logical order means File is the rightmost item for RTL and
        # the leftmost item for LTR, with Options and Help following naturally.
        for key, label_key in definitions:
            button = tk.Menubutton(
                self.menu_bar_frame,
                text=self.t(label_key),
                relief="flat",
                borderwidth=0,
                padx=11,
                pady=4,
                anchor=anchor,
                justify=justify,
                direction="below",
                font=("Segoe UI", 9),
                cursor="hand2",
                takefocus=True,
            )
            menu = tk.Menu(button, tearoff=0, font=("Segoe UI", 9))
            button.configure(menu=menu)
            for kind, item_key, command in menu_commands[key]:
                if kind == "separator":
                    menu.add_separator()
                elif kind == "checkbutton":
                    menu.add_checkbutton(label=self.t(item_key), variable=self.gridlines_var, command=command)
                else:
                    menu.add_command(label=self.t(item_key), command=command)
            button.pack(side=side)
            self.menu_buttons[key] = button
            setattr(self, f"{key}_menu", menu)

        # Do not attach a native root menu: it is fixed to the platform's left edge
        # and cannot reliably follow the application's RTL/LTR language direction.
        try:
            self.configure(menu="")
        except tk.TclError:
            pass
        self._refresh_menu_labels()
        self._style_custom_menu_bar()

    def _refresh_menu_labels(self) -> None:
        if not getattr(self, "menu_buttons", None):
            return
        justify = "right" if self.language == "fa" else "left"
        anchor = "e" if self.language == "fa" else "w"
        for key, label_key in (("file", "menu_file"), ("options", "menu_options"), ("export", "menu_export"), ("help", "menu_help")):
            button = self.menu_buttons.get(key)
            if button is not None:
                button.configure(text=self.t(label_key), justify=justify, anchor=anchor)
        for menu, index_keys in (
            (self.file_menu, ((0, "menu_import_link"), (1, "menu_import_file"), (3, "menu_exit"))),
            (self.options_menu, ((0, "menu_test_internet"), (1, "menu_gridlines"), (2, "menu_auto_sync"), (3, "menu_country_filter"), (4, "menu_settings"))),
            (self.export_menu, (
                (0, "export_png"), (1, "export_jpg"),
                (3, "export_txt"), (4, "export_csv"),
                (5, "export_json"), (6, "export_jsonl"), (7, "export_xml"),
                (8, "export_yaml"), (9, "export_toml"),
                (11, "export_html"), (12, "export_pdf"),
                (13, "export_docx"), (14, "export_xlsx"),
            )),
            (self.help_menu, ((0, "menu_update"), (1, "menu_about"))),
        ):
            if menu is None:
                continue
            for index, key in index_keys:
                try:
                    menu.entryconfigure(index, label=self.t(key))
                except tk.TclError:
                    pass
            try:
                menu.configure(justify=justify)
            except tk.TclError:
                pass
        self._style_custom_menu_bar()

    def _style_custom_menu_bar(self) -> None:
        """Keep the custom menu strip visually integrated with the current theme."""
        if not hasattr(self, "menu_bar_frame"):
            return
        colors = getattr(self, "colors", {})
        background = colors.get("bg", "#f3f5f7")
        surface = colors.get("surface", "#ffffff")
        foreground = colors.get("fg", "#20252b")
        selected = colors.get("select", "#a9ccf5")
        selected_fg = colors.get("select_fg", "#102a43")
        try:
            self.menu_bar_frame.configure(style="TFrame")
            for button in getattr(self, "menu_buttons", {}).values():
                button.configure(
                    background=background,
                    foreground=foreground,
                    activebackground=selected,
                    activeforeground=selected_fg,
                    disabledforeground=colors.get("muted", "#687482"),
                    highlightthickness=0,
                )
            for menu in (getattr(self, "file_menu", None), getattr(self, "options_menu", None), getattr(self, "export_menu", None), getattr(self, "help_menu", None)):
                if menu is not None:
                    menu.configure(
                        bg=surface, fg=foreground,
                        activebackground=selected, activeforeground=selected_fg,
                        disabledforeground=colors.get("muted", "#687482"),
                        borderwidth=1, relief="solid",
                    )
        except tk.TclError:
            pass

    def _set_pack_side(self, widget, side: str) -> None:
        try:
            if widget.winfo_manager() == "pack":
                current = widget.pack_info().get("side")
                if current in ("left", "right"):
                    widget.pack_configure(side=side)
        except tk.TclError:
            pass

    def _set_pack_anchor(self, widget, anchor: str) -> None:
        try:
            if widget.winfo_manager() == "pack":
                current = widget.pack_info().get("anchor")
                if current in ("e", "w", "ne", "nw", "se", "sw"):
                    widget.pack_configure(anchor=anchor)
        except tk.TclError:
            pass

    def _toggle_gridlines(self) -> None:
        self.settings["show_gridlines"] = bool(self.gridlines_var.get())
        self._save_preferences()
        self._schedule_table_gridlines()
        self._schedule_network_gridlines()

    def open_about_dialog(self) -> None:
        existing = getattr(self, "about_dialog", None)
        if existing is not None:
            try:
                if existing.winfo_exists():
                    self._activate_dialog(existing)
                    return
            except tk.TclError:
                self.about_dialog = None

        dialog = tk.Toplevel(self)
        self.about_dialog = dialog
        self._bind_dialog_shortcuts(dialog)
        dialog.title(self.t("menu_about"))
        dialog.transient(self)
        dialog.resizable(False, False)
        dialog.protocol("WM_DELETE_WINDOW", lambda target=dialog: self._close_dialog_from_key(target))
        dialog.bind(
            "<Destroy>",
            lambda event, target=dialog: self._clear_dialog_reference("about_dialog", target)
            if event.widget is target else None,
            add="+",
        )

        frame = ttk.Frame(dialog, padding=(22, 18, 22, 16))
        frame.pack(fill="both", expand=True)
        rtl = self.language == "fa"
        paragraph_anchor = "e" if rtl else "w"
        paragraph_justify = "right" if rtl else "left"

        # The product name and repository URL are intentionally LTR in both languages.
        app_label = ttk.Label(frame, text=APP, font=("Segoe UI", 16, "bold"), anchor="w", justify="left")
        app_label._tts_direction_exception = "ltr"
        app_label.pack(fill="x", anchor="w", pady=(0, 8))

        version_label = ttk.Label(
            frame,
            text=self.t("about_version", version=APP_VERSION),
            anchor=paragraph_anchor,
            justify=paragraph_justify,
        )
        version_label.pack(fill="x", anchor=paragraph_anchor, pady=3)

        summary_label = ttk.Label(
            frame,
            text=self.t("about_summary"),
            wraplength=470,
            anchor=paragraph_anchor,
            justify=paragraph_justify,
        )
        summary_label.pack(fill="x", anchor=paragraph_anchor, pady=7)

        author_label = ttk.Label(
            frame,
            text=self.t("about_author"),
            font=("Segoe UI", 10, "bold"),
            anchor=paragraph_anchor,
            justify=paragraph_justify,
        )
        author_label.pack(fill="x", anchor=paragraph_anchor, pady=4)

        chatgpt_label = ttk.Label(
            frame,
            text=self.t("about_chatgpt"),
            wraplength=470,
            anchor=paragraph_anchor,
            justify=paragraph_justify,
        )
        chatgpt_label.pack(fill="x", anchor=paragraph_anchor, pady=7)

        repo_url = "https://github.com/MojtabaFaal/TimeServerTester"
        link = ttk.Label(frame, text=repo_url, foreground="#1672c4", cursor="hand2", anchor="w", justify="left")
        link._tts_direction_exception = "ltr"
        link.pack(fill="x", anchor="w", pady=7)
        link.bind("<Button-1>", lambda _event: self._open_url(repo_url))

        close_button = ttk.Button(frame, text=self.t("ok"), command=lambda target=dialog: self._close_dialog_from_key(target))
        close_button.pack(anchor="e" if rtl else "w", pady=(8, 0))
        self.about_dialog_widgets = {
            "app": app_label, "version": version_label, "summary": summary_label,
            "author": author_label, "chatgpt": chatgpt_label, "link": link, "close": close_button,
        }

        # Apply the dialog's general locale direction, then explicitly retain LTR
        # alignment for the app name and repository URL.
        self._set_direction_recursive(dialog, paragraph_anchor, paragraph_justify)
        app_label.configure(anchor="w", justify="left")
        link.configure(anchor="w", justify="left")
        self._activate_dialog(dialog, focus_widget=close_button)

    def _refresh_about_dialog_labels(self) -> None:
        dialog = self.about_dialog
        if dialog is None:
            return
        try:
            if not dialog.winfo_exists():
                self.about_dialog = None
                self.about_dialog_widgets.clear()
                return
            widgets = self.about_dialog_widgets
            dialog.title(self.t("menu_about"))
            widgets["version"].configure(text=self.t("about_version", version=APP_VERSION))
            widgets["summary"].configure(text=self.t("about_summary"))
            widgets["author"].configure(text=self.t("about_author"))
            widgets["chatgpt"].configure(text=self.t("about_chatgpt"))
            widgets["close"].configure(text=self.t("ok"))
            align = "e" if self.language == "fa" else "w"
            justify = "right" if self.language == "fa" else "left"
            for key in ("version", "summary", "author", "chatgpt"):
                widgets[key].configure(anchor=align, justify=justify)
                self._set_pack_anchor(widgets[key], align)
            widgets["app"].configure(anchor="w", justify="left")
            widgets["link"].configure(anchor="w", justify="left")
            self._set_pack_anchor(widgets["app"], "w")
            self._set_pack_anchor(widgets["link"], "w")
            self._set_pack_anchor(widgets["close"], align)
            self._set_direction_recursive(dialog, align, justify)
        except (tk.TclError, KeyError, AttributeError):
            pass

    def _center_dialog(self, dialog) -> None:
        self._set_window_icon(dialog)
        dialog.update_idletasks()
        left, top, right, bottom = self._get_monitor_work_area(self)
        width, height = dialog.winfo_width(), dialog.winfo_height()
        x = left + max(0, ((right-left) - width) // 2)
        y = top + max(0, ((bottom-top) - height) // 2)
        dialog.geometry(f"+{max(0,x)}+{max(0,y)}")

    def _clear_dialog_reference(self, attribute: str, dialog) -> None:
        try:
            if getattr(self, attribute, None) is dialog:
                setattr(self, attribute, None)
        except Exception:
            pass

    def _activate_dialog(self, dialog, focus_widget=None) -> None:
        """Raise a child window and ensure it becomes the active focused dialog."""
        try:
            if not dialog.winfo_exists():
                return
            self._set_window_icon(dialog)
            try:
                dialog.transient(self)
            except tk.TclError:
                pass
            dialog.update_idletasks()
            self._center_dialog(dialog)
            try:
                dialog.deiconify()
            except tk.TclError:
                pass
            dialog.lift()
            try:
                # A short topmost interval helps Windows activate a Toplevel
                # when its owner remains visible behind it.
                dialog.attributes("-topmost", True)
                self._schedule_widget_after(dialog, 250, lambda target=dialog: self._release_temporary_topmost(target))
            except tk.TclError:
                pass
            try:
                dialog.grab_set()
            except tk.TclError:
                pass

            def focus_dialog(target=dialog, focus=focus_widget):
                try:
                    if not target.winfo_exists():
                        return
                    target.lift()
                    try:
                        target.grab_set()
                    except tk.TclError:
                        pass
                    target.focus_force()
                    if focus is not None and focus.winfo_exists():
                        focus.focus_set()
                except tk.TclError:
                    pass

            self._schedule_widget_after(dialog, 80, focus_dialog)
        except tk.TclError:
            pass

    @staticmethod
    def _release_temporary_topmost(dialog) -> None:
        try:
            if dialog.winfo_exists():
                dialog.attributes("-topmost", False)
        except tk.TclError:
            pass

    def _update_message_parent(self):
        dialog = getattr(self, "update_dialog", None)
        try:
            if dialog is not None and dialog.winfo_exists():
                return dialog
        except tk.TclError:
            pass
        return self

    def _open_url(self, url: str) -> None:
        try:
            import webbrowser
            webbrowser.open(url)
        except Exception as exc:
            _raw_log("app_unexpected", f"Open URL failed: {exc}")

    def open_update_dialog(self) -> None:
        existing = getattr(self, "update_dialog", None)
        if existing is not None:
            try:
                if existing.winfo_exists():
                    self._activate_dialog(existing, focus_widget=getattr(self, "update_notify_check", None))
                    return
            except tk.TclError:
                self.update_dialog = None

        dialog = tk.Toplevel(self)
        self.update_dialog = dialog
        self._bind_dialog_shortcuts(dialog)
        dialog.title(self.t("update_title"))
        dialog.transient(self)
        dialog.resizable(False, False)
        dialog.protocol("WM_DELETE_WINDOW", lambda target=dialog: self._close_dialog_from_key(target))
        dialog.bind(
            "<Destroy>",
            lambda event, target=dialog: self._clear_dialog_reference("update_dialog", target)
            if event.widget is target else None,
            add="+",
        )

        frame = ttk.Frame(dialog, padding=16)
        frame.pack(fill="both", expand=True)
        rtl = self.language == "fa"
        align = "e" if rtl else "w"
        justify = "right" if rtl else "left"
        self.update_dialog_status = ("update_latest", {"version": APP_VERSION})
        self.update_status_lbl = ttk.Label(
            frame,
            text=self.t("update_latest", version=APP_VERSION),
            wraplength=380,
            justify=justify,
            anchor=align,
        )
        self.update_status_lbl.pack(fill="x", anchor=align, pady=(0, 12))
        self.auto_update_var.set(bool(self.settings.get("auto_update", True)))
        self.update_notify_check = ttk.Checkbutton(
            frame,
            text=self.t("update_notify"),
            variable=self.auto_update_var,
            command=self._save_auto_update_setting,
        )
        self.update_notify_check.pack(anchor=align, pady=5)
        self.update_now_button = ttk.Button(
            frame,
            text=self.t("update_now"),
            command=lambda: self._check_updates_background(silent=False, force=True),
        )
        self.update_now_button.pack(fill="x", pady=(8, 0))
        interval_label = ttk.Label(frame, text=self.t("update_check_interval"), wraplength=380, justify=justify, anchor=align)
        interval_label.pack(fill="x", pady=(8, 0))
        close_button = ttk.Button(
            frame,
            text=self.t("settings_cancel"),
            command=lambda target=dialog: self._close_dialog_from_key(target),
        )
        close_button.pack(anchor="e" if rtl else "w", pady=(8, 0))
        self.update_dialog_widgets = {"status": self.update_status_lbl, "notify": self.update_notify_check, "update": self.update_now_button, "interval": interval_label, "close": close_button}
        self._set_direction_recursive(dialog, align, justify)
        self._activate_dialog(dialog, focus_widget=self.update_notify_check)

    def _refresh_update_dialog_labels(self) -> None:
        dialog = self.update_dialog
        if dialog is None:
            return
        try:
            if not dialog.winfo_exists():
                self.update_dialog = None
                self.update_dialog_widgets.clear()
                return
            dialog.title(self.t("update_title"))
            key, values = self.update_dialog_status
            self.update_dialog_widgets["status"].configure(text=self.t(key, **values))
            self.update_dialog_widgets["notify"].configure(text=self.t("update_notify"))
            self.update_dialog_widgets["update"].configure(text=self.t("update_now"))
            self.update_dialog_widgets["interval"].configure(text=self.t("update_check_interval"))
            self.update_dialog_widgets["close"].configure(text=self.t("settings_cancel"))
            align = "e" if self.language == "fa" else "w"
            justify = "right" if self.language == "fa" else "left"
            self._set_direction_recursive(dialog, align, justify)
        except (tk.TclError, KeyError, AttributeError):
            pass

    def _save_auto_update_setting(self) -> None:
        self.settings["auto_update"] = bool(self.auto_update_var.get())
        self._save_preferences()

    def _show_update_install_error_notice(self) -> None:
        """Show a one-time notice if the external installer rolled back to the previous EXE."""
        if self.closing:
            return
        update_root = os.environ.get("LOCALAPPDATA") or tempfile.gettempdir()
        error_path = os.path.join(update_root, "TimeServerTester", "Updates", "install_update_error.txt")
        if not os.path.isfile(error_path):
            return
        try:
            with open(error_path, "r", encoding="utf-8-sig", errors="replace") as handle:
                detail = handle.read(6000).strip()
            os.remove(error_path)
        except OSError as exc:
            _raw_log("app_unexpected", f"Could not read the previous update installer result: {exc}")
            return
        if detail:
            _raw_log("app_unexpected", f"Update installer rolled back: {detail}")
            self._message("warning", self.t("update_install_failed_reverted", detail=detail), "update_title")

    def _github_latest_release(self) -> dict:
        """Fetch only the latest stable, published GitHub Release for this application."""
        request = urllib.request.Request(
            UPDATE_API_URL,
            headers={
                "Accept": "application/vnd.github+json",
                "User-Agent": f"{APP}/{APP_VERSION}",
                "X-GitHub-Api-Version": "2026-03-10",
            },
        )
        with urllib.request.urlopen(request, timeout=20) as response:
            data = json.loads(response.read(2 * 1024 * 1024).decode("utf-8"))
        if not isinstance(data, dict) or data.get("draft") or data.get("prerelease"):
            raise ValueError("No stable published release was found")
        tag = str(data.get("tag_name", "")).lstrip("vV")
        if not re.fullmatch(r"\d+(?:\.\d+){1,3}(?:[-+][A-Za-z0-9.-]+)?", tag):
            raise ValueError("The latest release has an invalid version tag")
        html_url = str(data.get("html_url", UPDATE_RELEASES_URL))
        parsed_release_url = urllib.parse.urlsplit(html_url)
        if parsed_release_url.scheme != "https" or parsed_release_url.netloc.lower() != "github.com" or not parsed_release_url.path.startswith("/MojtabaFaal/TimeServerTester/releases/"):
            html_url = UPDATE_RELEASES_URL
        data["_normalized_version"] = tag
        data["_safe_html_url"] = html_url
        return data

    @staticmethod
    def _version_tuple(value: str) -> tuple:
        nums = [int(x) for x in re.findall(r"\d+", str(value))]
        if not nums:
            return (0,)
        while len(nums) > 1 and nums[-1] == 0:
            nums.pop()
        return tuple(nums)

    @staticmethod
    def _safe_release_asset_url(asset: dict) -> str:
        url = str(asset.get("browser_download_url", ""))
        parsed = urllib.parse.urlsplit(url)
        if (
            parsed.scheme != "https"
            or parsed.netloc.lower() != "github.com"
            or not parsed.path.startswith("/MojtabaFaal/TimeServerTester/releases/download/")
        ):
            raise ValueError("Unexpected GitHub release asset URL")
        return url

    @staticmethod
    def _find_release_assets(release: dict) -> tuple[dict | None, dict | None]:
        version = str(release.get("_normalized_version") or str(release.get("tag_name", "")).lstrip("vV"))
        assets = release.get("assets") or []
        expected_name = f"TimeServerTester_{version}.exe"
        executable = next((item for item in assets if str(item.get("name", "")).casefold() == expected_name.casefold()), None)
        if executable is None:
            executable = next((item for item in assets if re.fullmatch(r"TimeServerTester_\d+(?:\.\d+){1,3}(?:[-+][A-Za-z0-9._-]+)?\.exe", str(item.get("name", "")), re.I)), None)
        checksum = None
        if executable:
            checksum_name = str(executable.get("name", "")) + ".sha256.txt"
            checksum = next((item for item in assets if str(item.get("name", "")).casefold() == checksum_name.casefold()), None)
        return executable, checksum

    @staticmethod
    def _parse_release_checksum(checksum_text: str, expected_filename: str) -> str:
        """Parse the SHA-256 sidecar generated by the release workflow."""
        match = re.search(r"(?im)^\s*([0-9a-f]{64})(?:\s+\*?([^\r\n]+))?\s*$", checksum_text)
        if not match:
            raise ValueError("The release checksum file is invalid")
        reported_filename = (match.group(2) or "").strip()
        if reported_filename and os.path.basename(reported_filename) != expected_filename:
            raise ValueError("The checksum file names a different executable")
        return match.group(1).lower()

    def _schedule_update_check(self, delay_ms: int = UPDATE_CHECK_INTERVAL_MS) -> None:
        if self.closing:
            return
        if self.update_check_after_id:
            try:
                self.after_cancel(self.update_check_after_id)
            except tk.TclError:
                pass
            self.update_check_after_id = None
        if not self.settings.get("auto_update", True):
            return
        try:
            self.update_check_after_id = self.after(max(1000, int(delay_ms)), self._periodic_update_check)
        except tk.TclError:
            self.update_check_after_id = None

    def _periodic_update_check(self) -> None:
        self.update_check_after_id = None
        if self.closing:
            return
        if self.settings.get("auto_update", True):
            self._check_updates_background(silent=True, force=False)
            self._schedule_update_check(UPDATE_CHECK_INTERVAL_MS)

    def _check_updates_background(self, silent: bool = False, force: bool = False) -> None:
        if self.closing or getattr(self, "update_check_running", False) or self.update_download_in_progress or (not force and not self.settings.get("auto_update", True)):
            return
        self.update_check_running = True
        self.update_dialog_status = ("update_checking", {})
        if getattr(self, "update_status_lbl", None) is not None:
            try:
                self.update_status_lbl.configure(text=self.t("update_checking"))
            except tk.TclError:
                pass

        def worker() -> None:
            try:
                release = self._github_latest_release()
                version = release["_normalized_version"]
                asset, checksum_asset = self._find_release_assets(release)
                newer = self._version_tuple(version) > self._version_tuple(APP_VERSION)
                if newer:
                    result = ("available", release, asset, checksum_asset)
                else:
                    result = ("latest", APP_VERSION, None, None)
            except Exception as exc:
                result = ("error", str(exc) or type(exc).__name__, None, None)
            self._run_on_tk_thread(lambda: self._apply_update_check_result(result, silent, force))

        self._start_background_thread(worker, name="github-update-check")

    def _apply_update_check_result(self, result: tuple, silent: bool, force: bool = False) -> None:
        if self.closing or (silent and not force and not self.settings.get("auto_update", True)):
            return
        self.update_check_running = False
        kind, value, asset, checksum_asset = result
        if kind == "error":
            self.update_dialog_status = ("update_failed", {"detail": value})
            if getattr(self, "update_status_lbl", None) is not None:
                try:
                    self.update_status_lbl.configure(text=self.t("update_failed", detail=value))
                except tk.TclError:
                    pass
            if not silent:
                self._message("error", self.t("update_failed", detail=value), "update_title")
            return
        if kind == "latest":
            self.update_dialog_status = ("update_latest", {"version": APP_VERSION})
            if getattr(self, "update_status_lbl", None) is not None:
                try:
                    self.update_status_lbl.configure(text=self.t("update_latest", version=APP_VERSION))
                except tk.TclError:
                    pass
            if not silent:
                self._message("info", self.t("update_latest", version=APP_VERSION), "update_title")
            return

        release = value
        version = str(release.get("_normalized_version", ""))
        self.pending_update_release = release
        self.pending_update_asset = asset
        self.pending_update_checksum_asset = checksum_asset
        self.update_dialog_status = ("update_available", {"version": version})
        if getattr(self, "update_status_lbl", None) is not None:
            try:
                self.update_status_lbl.configure(text=self.t("update_available", version=version))
            except tk.TclError:
                pass

        if not asset:
            already_notified = self.last_notified_update_version == version
            if silent and not force and already_notified:
                return
            if silent and not force:
                self._record_notified_update_version(version)
            if self.is_in_tray or not self.winfo_viewable():
                self._show_update_toast(release)
            else:
                self._open_update_offer(release, None, None)
                self._set_update_offer_status(self.t("update_no_asset"), disable_install=True)
            return

        checksum_available = bool(checksum_asset or str(asset.get("digest", "")).lower().startswith("sha256:"))
        already_notified = self.last_notified_update_version == version
        if silent and not force and already_notified:
            return
        if not checksum_available:
            if silent and not force:
                self._record_notified_update_version(version)
            if self.is_in_tray or not self.winfo_viewable():
                self._show_update_toast(release)
            else:
                self._open_update_offer(release, asset, None)
                if getattr(sys, "frozen", False):
                    self._set_update_offer_status(self.t("update_no_checksum"), disable_install=True)
            return

        if silent and not force:
            self._record_notified_update_version(version)
        if self.is_in_tray or not self.winfo_viewable():
            self._show_update_toast(release)
        else:
            self._open_update_offer(release, asset, checksum_asset)

    def _record_notified_update_version(self, version: str) -> None:
        self.last_notified_update_version = version
        self.settings["update_last_notified_version"] = version
        self._save_preferences()

    def _notify_update_available(self, release: dict) -> None:
        version = str(release.get("_normalized_version", ""))
        if version:
            self._record_notified_update_version(version)
        self._show_update_toast(release)

    def _ensure_update_toaster(self) -> bool:
        if os.name != "nt":
            return False
        if self.update_toaster is not None:
            return True
        try:
            import winreg
            from windows_toasts import WindowsToaster

            # Register only a display AUMID (name + icon). No COM LocalServer32,
            # scheduled task, or activator process is registered: toast clicks are
            # handled by this live application process only.
            key_path = f"SOFTWARE\\Classes\\AppUserModelId\\{UPDATE_TOAST_AUMID}"
            with winreg.CreateKeyEx(winreg.HKEY_CURRENT_USER, key_path, 0, winreg.KEY_SET_VALUE) as key:
                winreg.SetValueEx(key, "DisplayName", 0, winreg.REG_SZ, APP)
                icon_path = os.path.abspath(resource_path("timeserver.ico"))
                winreg.SetValueEx(key, "IconUri", 0, winreg.REG_SZ, icon_path)
            self.update_toast_registered = True
            self.update_toaster = WindowsToaster(UPDATE_TOAST_AUMID)
            return True
        except Exception as exc:
            _raw_log("app_unexpected", f"Windows update toast initialization failed: {exc}")
            self.update_toaster = None
            return False

    def _show_update_toast(self, release: dict) -> None:
        version = str(release.get("_normalized_version", ""))
        message = self.t("update_notification_body", version=version)
        try:
            if self._ensure_update_toaster():
                from windows_toasts import Toast
                toast = Toast([self.t("update_notification_title"), message, self.t("update_notification_click")])
                toast.on_activated = lambda _args: self._run_on_tk_thread(self._handle_update_toast_activation)
                self.update_toast_object = toast  # Keep the event delegate alive while the app is in the tray.
                self.update_toaster.show_toast(toast)
                return
        except Exception as exc:
            _raw_log("app_unexpected", f"Windows update notification failed: {exc}")
        # Fallback notification if toast activation is unavailable. Opening the tray
        # icon will still bring up the pending update offer.
        try:
            if self.tray_icon is not None:
                self.tray_icon.notify(message, self.t("update_notification_title"))
            else:
                self._open_update_offer(self.pending_update_release, self.pending_update_asset, self.pending_update_checksum_asset)
        except Exception as exc:
            _raw_log("app_unexpected", f"Tray update notification failed: {exc}")

    def _handle_update_toast_activation(self) -> None:
        if self.closing:
            return
        self.update_toast_object = None
        self.show_from_tray()

    @staticmethod
    def _plain_release_notes(markdown_text: str) -> str:
        text = str(markdown_text or "").replace("\r\n", "\n").replace("\r", "\n")
        text = re.sub(r"```.*?```", "[code block omitted]", text, flags=re.S)
        text = re.sub(r"!\[([^]]*)\]\([^)]+\)", r"[image: \1]", text)
        text = re.sub(r"\[([^]]+)\]\((https?://[^)]+)\)", r"\1 (\2)", text)
        text = re.sub(r"(?m)^\s{0,3}#{1,6}\s*", "", text)
        text = re.sub(r"(?m)^\s*[-*+]\s+", "• ", text)
        text = text.replace("**", "").replace("__", "").replace("`", "")
        return text.strip()[:12000]

    def _open_update_offer(self, release: dict | None, asset: dict | None, checksum_asset: dict | None) -> None:
        if self.closing or not isinstance(release, dict):
            return
        self.pending_update_release = release
        self.pending_update_asset = asset
        self.pending_update_checksum_asset = checksum_asset
        existing = self.update_offer_dialog
        if existing is not None:
            try:
                if existing.winfo_exists():
                    existing.deiconify()
                    existing.lift()
                    existing.focus_force()
                    return
            except tk.TclError:
                self.update_offer_dialog = None

        dialog = tk.Toplevel(self)
        self.update_offer_dialog = dialog
        self._bind_dialog_shortcuts(dialog)
        self._set_window_icon(dialog)
        dialog.title(self.t("update_title"))
        dialog.transient(self)
        dialog.resizable(True, True)
        dialog.minsize(520, 360)
        dialog.protocol("WM_DELETE_WINDOW", lambda target=dialog: self._close_dialog_from_key(target))
        dialog.bind(
            "<Destroy>",
            lambda event, target=dialog: self._clear_dialog_reference("update_offer_dialog", target)
            if event.widget is target else None,
            add="+",
        )
        rtl = self.language == "fa"
        align = "e" if rtl else "w"
        justify = "right" if rtl else "left"
        frame = ttk.Frame(dialog, padding=16)
        frame.pack(fill="both", expand=True)
        version = str(release.get("_normalized_version", release.get("tag_name", "")))
        headline_label = ttk.Label(frame, text=self.t("update_available", version=version), font=("Segoe UI", 11, "bold"), anchor=align, justify=justify)
        headline_label.pack(fill="x", pady=(0, 7))
        current_label = ttk.Label(frame, text=self.t("update_offer_current", version=APP_VERSION), anchor=align, justify=justify)
        current_label.pack(fill="x")
        new_label = ttk.Label(frame, text=self.t("update_offer_new", version=version), anchor=align, justify=justify)
        new_label.pack(fill="x", pady=(0, 10))
        link = tk.Label(frame, text=self.t("update_release_page"), fg=self.colors.get("link", "#1769aa"), cursor="hand2", anchor=align, justify=justify, underline=True)
        link.pack(fill="x", pady=(0, 8))
        link.bind("<Button-1>", lambda _event, url=release.get("_safe_html_url", UPDATE_RELEASES_URL): self._open_url(url))
        notes_label = ttk.Label(frame, text=self.t("update_release_notes"), anchor=align, justify=justify)
        notes_label.pack(fill="x", pady=(0, 4))
        notes_frame = ttk.Frame(frame)
        notes_frame.pack(fill="both", expand=True)
        notes_text = tk.Text(notes_frame, wrap="word", height=9, relief="solid", borderwidth=1, padx=8, pady=6,
                             font=("Segoe UI", 9), undo=False)
        notes_scroll = ttk.Scrollbar(notes_frame, orient="vertical", command=notes_text.yview)
        notes_text.configure(yscrollcommand=notes_scroll.set)
        notes_text.pack(side="left", fill="both", expand=True)
        notes_scroll.pack(side="right", fill="y")
        notes = self._plain_release_notes(str(release.get("body") or release.get("name") or self.t("update_available", version=version)))
        notes_text.insert("1.0", notes or self.t("update_release_notes"))
        notes_text.configure(state="disabled", background=self.colors.get("entry_bg", self.colors.get("bg", "white")),
                             foreground=self.colors.get("fg", "black"),
                             wrap="word", padx=8, pady=6)
        notes_text.tag_configure("rtl", justify="right" if rtl else "left")
        notes_text.tag_add("rtl", "1.0", "end")
        status = ttk.Label(frame, text="", anchor=align, justify=justify, wraplength=560)
        status.pack(fill="x", pady=(8, 2))
        buttons = ttk.Frame(frame)
        buttons.pack(fill="x", pady=(8, 0))
        download_enabled = bool(asset and (checksum_asset or str(asset.get("digest", "")).lower().startswith("sha256:")))
        source_mode = not getattr(sys, "frozen", False)
        install_label = self.t("update_download_page") if source_mode else self.t("update_install")
        if source_mode:
            install_command = lambda url=release.get("_safe_html_url", UPDATE_RELEASES_URL): self._open_url(url)
            download_enabled = bool(asset)
        else:
            install_command = lambda: self._download_and_install_update(asset, checksum_asset)
        install_button = ttk.Button(buttons, text=install_label,
                                    command=install_command,
                                    state="normal" if download_enabled else "disabled")
        close_button = ttk.Button(buttons, text=self.t("update_later"), command=lambda target=dialog: self._close_dialog_from_key(target))
        side = "right" if rtl else "left"
        install_button.pack(side=side, padx=5)
        close_button.pack(side=side, padx=5)
        self.update_offer_widgets = {"headline": headline_label, "current": current_label, "new": new_label, "link": link, "notes_label": notes_label, "status": status, "install": install_button, "close": close_button, "notes": notes_text}
        self._set_direction_recursive(dialog, align, justify)
        self.center_dialog(dialog, 680, 500)
        dialog.grab_set()
        dialog.lift()
        dialog.focus_force()
        install_button.focus_set()
        if not asset:
            status.configure(text=self.t("update_no_asset"))
        elif not download_enabled and not source_mode:
            status.configure(text=self.t("update_no_checksum"))

    def _refresh_update_offer_dialog(self) -> None:
        dialog = self.update_offer_dialog
        if dialog is None:
            return
        try:
            if not dialog.winfo_exists():
                self.update_offer_dialog = None
                self.update_offer_widgets.clear()
                return
            rtl = self.language == "fa"
            align = "e" if rtl else "w"
            justify = "right" if rtl else "left"
            if self.pending_update_release:
                version = str(self.pending_update_release.get("_normalized_version", ""))
                self.update_offer_widgets["headline"].configure(text=self.t("update_available", version=version), anchor=align, justify=justify)
                self.update_offer_widgets["current"].configure(text=self.t("update_offer_current", version=APP_VERSION), anchor=align, justify=justify)
                self.update_offer_widgets["new"].configure(text=self.t("update_offer_new", version=version), anchor=align, justify=justify)
                self.update_offer_widgets["link"].configure(text=self.t("update_release_page"), anchor=align)
                self.update_offer_widgets["notes_label"].configure(text=self.t("update_release_notes"), anchor=align, justify=justify)
            self.update_offer_widgets["install"].configure(
                text=self.t("update_download_page" if not getattr(sys, "frozen", False) else "update_install")
            )
            self.update_offer_widgets["close"].configure(text=self.t("update_later"))
            self._set_direction_recursive(dialog, align, justify)
        except (tk.TclError, KeyError, AttributeError):
            pass

    def _set_update_offer_status(self, text: str, disable_install: bool = False, enable_install: bool = False) -> None:
        try:
            if self.update_offer_dialog is not None and self.update_offer_dialog.winfo_exists():
                self.update_offer_widgets["status"].configure(text=text)
                if disable_install:
                    self.update_offer_widgets["install"].configure(state="disabled")
                elif enable_install:
                    self.update_offer_widgets["install"].configure(state="normal")
        except (tk.TclError, KeyError, AttributeError):
            pass

    def _save_auto_update_setting(self) -> None:
        self.settings["auto_update"] = bool(self.auto_update_var.get())
        self._save_preferences()
        if self.settings["auto_update"]:
            self._schedule_update_check(1500)
        elif self.update_check_after_id:
            try:
                self.after_cancel(self.update_check_after_id)
            except tk.TclError:
                pass
            self.update_check_after_id = None

    def _download_and_install_update(self, asset: dict, checksum_asset: dict | None) -> None:
        """Download, verify SHA-256, then invoke a safe Windows replacement helper."""
        if not getattr(sys, "frozen", False):
            self._message("info", self.t("update_source_mode"), "update_title")
            self._open_url((self.pending_update_release or {}).get("_safe_html_url", UPDATE_RELEASES_URL))
            return
        if self.update_download_in_progress or self.closing:
            return
        try:
            download_url = self._safe_release_asset_url(asset)
            filename = os.path.basename(str(asset["name"]))
            if not re.fullmatch(r"TimeServerTester_\d+(?:\.\d+){1,3}(?:[-+][A-Za-z0-9._-]+)?\.exe", filename, re.I):
                raise ValueError("Unexpected update asset filename")
            checksum_url = self._safe_release_asset_url(checksum_asset) if checksum_asset else ""
            if not checksum_url and not str(asset.get("digest", "")).lower().startswith("sha256:"):
                raise ValueError(self.t("update_no_checksum"))
            root = os.environ.get("LOCALAPPDATA") or tempfile.gettempdir()
            update_dir = os.path.join(root, "TimeServerTester", "Updates")
            os.makedirs(update_dir, exist_ok=True)
            temp_exe = os.path.join(update_dir, filename + ".download")
            if os.path.exists(temp_exe):
                os.remove(temp_exe)
        except Exception as exc:
            self._message("error", self.t("update_failed", detail=str(exc)), "update_title")
            return

        cancel_event = threading.Event()
        self.update_download_cancel_event = cancel_event
        self.update_download_path = temp_exe
        self.update_download_in_progress = True
        self._set_update_offer_status(self.t("update_downloading", version=(self.pending_update_release or {}).get("_normalized_version", "")))
        try:
            self.update_offer_widgets["install"].configure(state="disabled")
        except (tk.TclError, KeyError, AttributeError):
            pass
        self._ensure_polling()

        def worker() -> None:
            try:
                digest = hashlib.sha256()
                request = urllib.request.Request(download_url, headers={"User-Agent": f"{APP}/{APP_VERSION}"})
                with urllib.request.urlopen(request, timeout=30) as response, open(temp_exe, "wb") as out:
                    read_chunk = getattr(response, "read1", response.read)
                    while not cancel_event.is_set():
                        chunk = read_chunk(128 * 1024)
                        if not chunk:
                            break
                        out.write(chunk)
                        digest.update(chunk)
                    out.flush()
                    os.fsync(out.fileno())
                if cancel_event.is_set():
                    raise InterruptedError("Update download cancelled")
                file_size = os.path.getsize(temp_exe)
                expected_size = int(asset.get("size") or 0)
                if file_size < 1024 * 1024 or (expected_size and file_size != expected_size):
                    raise ValueError("Downloaded executable size does not match the GitHub release metadata")

                expected_hash = ""
                api_digest = str(asset.get("digest", ""))
                api_expected_hash = api_digest.split(":", 1)[1].lower() if api_digest.lower().startswith("sha256:") else ""
                if checksum_url:
                    checksum_request = urllib.request.Request(checksum_url, headers={"User-Agent": f"{APP}/{APP_VERSION}"})
                    with urllib.request.urlopen(checksum_request, timeout=20) as response:
                        checksum_text = response.read(8192).decode("utf-8-sig", errors="strict")
                    expected_hash = self._parse_release_checksum(checksum_text, filename)
                    if api_expected_hash and expected_hash != api_expected_hash:
                        raise ValueError("GitHub asset digest and checksum sidecar do not match")
                else:
                    expected_hash = api_expected_hash
                if not expected_hash or digest.hexdigest().lower() != expected_hash:
                    raise ValueError(self.t("update_checksum_failed"))
                self._post_event(("update_download_ready", temp_exe, filename, expected_hash))
            except Exception as exc:
                try:
                    if os.path.exists(temp_exe):
                        os.remove(temp_exe)
                except OSError as cleanup_exc:
                    _raw_log("app_unexpected", f"Update partial-file cleanup failed: {cleanup_exc}")
                if not self.closing and not cancel_event.is_set():
                    self._post_event(("update_download_failed", str(exc) or type(exc).__name__))

        self.update_download_thread = self._start_background_thread(worker, name="github-update-download")

    @staticmethod
    def _write_update_installer_script(helper_path: str) -> None:
        """Write a self-rollback PowerShell replacement helper to the user's writable update folder."""
        script = r"""param(
  [Parameter(Mandatory=$true)][string]$OldExe,
  [Parameter(Mandatory=$true)][string]$NewExe,
  [Parameter(Mandatory=$true)][int]$ParentPid,
  [Parameter(Mandatory=$true)][string]$LogPath
)
$ErrorActionPreference = 'Stop'
$backup = "$OldExe.update-backup"
try {
  $deadline = (Get-Date).AddSeconds(90)
  while (Get-Process -Id $ParentPid -ErrorAction SilentlyContinue) {
    if ((Get-Date) -gt $deadline) { throw 'The old application process did not exit in time.' }
    Start-Sleep -Milliseconds 500
  }
  if (!(Test-Path -LiteralPath $NewExe -PathType Leaf)) { throw 'The downloaded update file is missing.' }
  if (Test-Path -LiteralPath $backup) {
    if (Test-Path -LiteralPath $OldExe) { Remove-Item -LiteralPath $backup -Force }
    else { Move-Item -LiteralPath $backup -Destination $OldExe -Force }
  }
  if (Test-Path -LiteralPath $OldExe) { Move-Item -LiteralPath $OldExe -Destination $backup -Force }
  try {
    Copy-Item -LiteralPath $NewExe -Destination $OldExe -Force
    if ((Get-Item -LiteralPath $OldExe).Length -lt 1MB) { throw 'The replacement executable is unexpectedly small.' }
    Start-Process -FilePath (Join-Path $env:WINDIR 'explorer.exe') -ArgumentList ('"' + $OldExe + '"') | Out-Null
    Start-Sleep -Seconds 8
    $processName = [IO.Path]::GetFileNameWithoutExtension($OldExe)
    $runningApp = Get-Process -Name $processName -ErrorAction SilentlyContinue | Where-Object { $_.Path -ieq $OldExe }
    if (-not $runningApp) { throw 'The updated application did not remain running; the previous version will be restored.' }
    if (Test-Path -LiteralPath $backup) { Remove-Item -LiteralPath $backup -Force }
    if (Test-Path -LiteralPath $NewExe) { Remove-Item -LiteralPath $NewExe -Force }
    if (Test-Path -LiteralPath $LogPath) { Remove-Item -LiteralPath $LogPath -Force -ErrorAction SilentlyContinue }
    exit 0
  } catch {
    if (Test-Path -LiteralPath $OldExe) { Remove-Item -LiteralPath $OldExe -Force -ErrorAction SilentlyContinue }
    if (Test-Path -LiteralPath $backup) { Move-Item -LiteralPath $backup -Destination $OldExe -Force }
    if (Test-Path -LiteralPath $OldExe) {
      Start-Process -FilePath (Join-Path $env:WINDIR 'explorer.exe') -ArgumentList ('"' + $OldExe + '"') | Out-Null
    }
    throw
  }
} catch {
  ($_ | Out-String) | Set-Content -LiteralPath $LogPath -Encoding UTF8
  exit 1
}
"""
        with open(helper_path, "w", encoding="utf-8-sig", newline="\r\n") as handle:
            handle.write(script)

    @staticmethod
    def _directory_is_writable(directory: str) -> bool:
        try:
            fd, probe = tempfile.mkstemp(prefix=".ts_update_access_", dir=directory)
            os.close(fd)
            os.remove(probe)
            return True
        except OSError:
            return False

    def _launch_update_helper(self, helper_path: str, temp_exe: str, current_exe: str, log_path: str) -> tuple[bool, bool, str]:
        """Return (launched, elevation_requested, error)."""
        system_root = os.environ.get("SystemRoot", r"C:\Windows")
        powershell = os.path.join(system_root, "System32", "WindowsPowerShell", "v1.0", "powershell.exe")
        if not os.path.isfile(powershell):
            powershell = shutil.which("powershell.exe") or "powershell.exe"
        args = ["-NoProfile", "-NonInteractive", "-ExecutionPolicy", "Bypass", "-File", helper_path,
                "-OldExe", current_exe, "-NewExe", temp_exe, "-ParentPid", str(os.getpid()), "-LogPath", log_path]
        if self._directory_is_writable(os.path.dirname(current_exe)):
            try:
                subprocess.Popen([powershell, *args], cwd=os.path.dirname(current_exe), stdin=subprocess.DEVNULL,
                                 stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL,
                                 creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0))
                return True, False, ""
            except Exception as exc:
                return False, False, str(exc)

        # The app itself stays unelevated. Only the replacement helper requests UAC.
        try:
            import ctypes
            params = subprocess.list2cmdline(args)
            result = ctypes.windll.shell32.ShellExecuteW(None, "runas", powershell, params,
                                                         os.path.dirname(helper_path), 0)
            if int(result) <= 32:
                if int(result) in (5, 1223):
                    return False, True, self.t("update_uac_cancelled")
                return False, True, f"ShellExecuteW returned {int(result)}"
            return True, True, ""
        except Exception as exc:
            return False, True, str(exc)

    def _finish_update_install(self, temp_exe: str, filename: str, expected_hash: str = "") -> None:
        """Start the replacement helper after rechecking the downloaded file hash."""
        if self.closing:
            return
        self.update_download_in_progress = False
        self.update_download_cancel_event = None
        self.update_download_path = None
        try:
            if not os.path.isfile(temp_exe) or os.path.getsize(temp_exe) < 1024 * 1024:
                raise ValueError("Downloaded executable is missing or unexpectedly small")
            actual_hash = hashlib.sha256()
            with open(temp_exe, "rb") as source:
                for chunk in iter(lambda: source.read(1024 * 1024), b""):
                    actual_hash.update(chunk)
            if not expected_hash or actual_hash.hexdigest().lower() != expected_hash.lower():
                raise ValueError(self.t("update_checksum_failed"))
            current_exe = os.path.abspath(sys.executable)
            update_dir = os.path.dirname(temp_exe)
            helper = os.path.join(update_dir, f"install_update_{os.getpid()}.ps1")
            log_path = os.path.join(update_dir, "install_update_error.txt")
            self._write_update_installer_script(helper)
            launched, elevation_requested, error = self._launch_update_helper(helper, temp_exe, current_exe, log_path)
            if not launched:
                try:
                    os.remove(temp_exe)
                except OSError:
                    pass
                try:
                    os.remove(helper)
                except OSError:
                    pass
                self._set_update_offer_status(error, enable_install=True)
                if error == self.t("update_uac_cancelled"):
                    self._message("info", error, "update_title")
                else:
                    self._message("error", self.t("update_failed", detail=error), "update_title")
                return
            self._message("info", self.t("update_installing"), "update_title", on_close=self.close)
        except Exception as exc:
            _raw_log("app_unexpected", f"Update install preparation failed: {exc}")
            try:
                if os.path.exists(temp_exe):
                    os.remove(temp_exe)
            except OSError:
                pass
            self._set_update_offer_status(self.t("update_failed", detail=str(exc)), enable_install=True)
            self._message("error", self.t("update_failed", detail=str(exc)), "update_title")

    def _unregister_update_toast(self) -> None:
        if not self.update_toast_registered or os.name != "nt":
            self.update_toaster = None
            return
        try:
            import winreg
            key_path = f"SOFTWARE\\Classes\\AppUserModelId\\{UPDATE_TOAST_AUMID}"
            winreg.DeleteKey(winreg.HKEY_CURRENT_USER, key_path)
        except FileNotFoundError:
            pass
        except Exception as exc:
            _raw_log("app_unexpected", f"Update toast registration cleanup failed: {exc}")
        finally:
            self.update_toast_registered = False
            self.update_toaster = None
            self.update_toast_object = None

    def t(self, key: str, **values) -> str:
        return tr(key, self.language, **values)

    def err(self, key: str, **values) -> str:
        return error_text(key, self.language, **values)

    def set_icon(self) -> None:
        self._set_window_icon(self)

    def style_setup(self) -> None:
        try:
            self.style.theme_use("clam")
        except tk.TclError:
            pass
        self.style.configure("TButton", padding=(9, 5), font=("Segoe UI", 9))
        self.style.configure("Guided.TButton", padding=(10, 6), font=("Segoe UI", 9, "bold"), borderwidth=2)
        try:
            self.style.layout("RTL.TCheckbutton", [("Checkbutton.padding", {"sticky": "nswe", "children": [("Checkbutton.indicator", {"side": "right", "sticky": ""}), ("Checkbutton.focus", {"side": "right", "sticky": "e", "children": [("Checkbutton.label", {"sticky": "nswe"})]})]})])
            self.style.layout("RTL.TRadiobutton", [("Radiobutton.padding", {"sticky": "nswe", "children": [("Radiobutton.indicator", {"side": "right", "sticky": ""}), ("Radiobutton.focus", {"side": "right", "sticky": "e", "children": [("Radiobutton.label", {"sticky": "nswe"})]})]})])
        except tk.TclError:
            pass
        # Rebuild the table chrome with a single-pixel, low-contrast border.
        # Flat relief avoids the heavy/double beveled edges produced by the
        # previous solid Clam borders, especially around heading separators.
        self.style.configure(
            "Treeview", rowheight=29, borderwidth=1, relief="flat",
            bordercolor="#d9dde2", lightcolor="#d9dde2", darkcolor="#d9dde2",
            font=("Segoe UI", 10),
        )
        self.style.configure(
            "Treeview.Heading", font=("Segoe UI", 10, "bold"),
            borderwidth=1, relief="flat", bordercolor="#d9dde2",
            lightcolor="#d9dde2", darkcolor="#d9dde2", padding=(7, 4),
        )
        self.style.map("Treeview", background=[("selected", "#a9ccf5")], foreground=[("selected", "#102a43")])

    def build(self) -> None:
        self.top = ttk.Frame(self, padding=12)
        self.top.pack(fill="x")
        self.title_label = ttk.Label(self.top, text=APP, font=("Segoe UI", 17, "bold"))
        self.title_label.pack(side="right")
        self.version_label = ttk.Label(self.top, text=f"v{APP_VERSION}", font=("Segoe UI", 9, "bold"), foreground="#687482")
        self.version_label.pack(side="right", padx=(0, 10))
        self.actions = ttk.Frame(self.top)
        self.actions.pack(side="left")
        self.stop_btn = ttk.Button(self.actions, text=self.t("force_stop_test"), command=self.stop_test, state="disabled")
        self.stop_btn.pack(side="left", padx=3)

        self.info = ttk.Frame(self, padding=(12, 0, 12, 8))
        self.info.pack(fill="x")
        self.file_lbl = ttk.Label(self.info, text="", anchor="e")
        self.file_lbl.pack(side="right", fill="x", expand=True)
        self.admin_lbl = ttk.Label(self.info, text="", anchor="w")
        self.admin_lbl.pack(side="left", padx=(10, 0))

        progress_frame = ttk.Frame(self, padding=(12, 2, 12, 8))
        progress_frame.pack(fill="x")
        self.bar = DirectionalProgressbar(progress_frame, maximum=100, language=self.language)
        self.bar.pack(fill="x")
        self.stats = ttk.Label(progress_frame, text="", anchor="e")
        self.stats.pack(anchor="e", fill="x", pady=(5, 0))
        self.guidance_lbl = ttk.Label(progress_frame, text="", anchor="e")
        self.guidance_lbl.pack(anchor="e", fill="x", pady=(2, 0))

        table_frame = ttk.Frame(self, padding=(12, 0, 12, 12))
        table_frame.pack(fill="both", expand=True)
        self.filter_frame = ttk.Frame(table_frame, padding=(0, 0, 0, 7))
        self.filter_frame.pack(fill="x")
        for index in range(5):
            self.filter_frame.columnconfigure(index, weight=1 if index in (1, 2, 3) else 2, uniform="filter")

        filter_definitions = (
            ("description", "col_description", 28),
            ("country", "col_country", 16),
            ("stratum", "col_stratum", 8),
            ("server", "col_server", 22),
        )
        for key, label_key, width_chars in filter_definitions:
            group = ttk.Frame(self.filter_frame)
            self.filter_groups[key] = group
            label = ttk.Label(group, text="", anchor="e")
            label.pack(fill="x")
            self.filter_labels[key] = label
            variable = tk.StringVar()
            self.filter_vars[key] = variable
            entry = ttk.Entry(group, textvariable=variable, justify="right", width=width_chars)
            if key == "server":
                # Hostnames and IP addresses are technical LTR identifiers even
                # when the surrounding Persian form is RTL.
                entry._tts_direction_exception = "ltr"
            entry.pack(fill="x")
            entry.bind("<Control-Escape>", lambda _event: self.clear_filters())
            variable.trace_add("write", self.schedule_filter)
            self.filter_entries[key] = entry

        self.filter_tools = ttk.Frame(self.filter_frame)
        self.filter_title_lbl = ttk.Label(self.filter_tools, text="", font=("Segoe UI", 10, "bold"), anchor="e")
        self.filter_title_lbl.pack(fill="x", anchor="e")
        self.filter_clear_btn = ttk.Button(self.filter_tools, text="", command=self.clear_filters)
        self.filter_clear_btn.pack(fill="x", pady=(2, 0))
        self.filter_count = ttk.Label(table_frame, text="", anchor="e")
        self.filter_count.pack(fill="x", pady=(0, 4))

        tree_container = ttk.Frame(table_frame)
        tree_container.pack(fill="both", expand=True)
        self.tree_container = tree_container
        self.tree = ttk.Treeview(tree_container, columns=COLS, displaycolumns=RTL_DISPLAY_COLUMNS, show="headings", selectmode="browse")
        self.column_titles = {column: "" for column in COLS}
        widths = {"no": 58, "server": 230, "latency": 135, "stratum": 90, "flag": 64, "country": 150, "description": 360, "sync": 100}
        for column in COLS:
            anchor = "center" if column in ("no", "latency", "stratum", "flag", "sync") else "e"
            if column == "flag":
                self.tree.heading(column, text="", anchor="center")
            else:
                self.tree.heading(column, text="", anchor="e", command=lambda col=column: self.sort(col))
            self.tree.column(column, width=widths[column], minwidth=48, anchor=anchor,
                             stretch=(column in ("server", "country", "description")))
        self.y_scroll = ttk.Scrollbar(tree_container, orient="vertical", command=self.tree.yview)
        self.x_scroll = ttk.Scrollbar(tree_container, orient="horizontal", command=self.tree.xview)
        self.tree.configure(yscrollcommand=self._tree_y_scroll, xscrollcommand=self._tree_x_scroll)
        self.y_scroll.grid(row=0, column=0, sticky="ns")
        self.tree.grid(row=0, column=1, sticky="nsew")
        self.x_scroll.grid(row=1, column=1, sticky="ew")
        tree_container.rowconfigure(0, weight=1)
        tree_container.columnconfigure(1, weight=1)
        self.tree.tag_configure("ok", foreground="#176b35")
        self.tree.tag_configure("bad", foreground="#a32626")
        self.tree.tag_configure("stripe", background="#f1f3f5")
        self.tree.tag_configure("plain", background="#ffffff")
        self.tree.bind("<Button-1>", self.click)
        self.tree.bind("<Button-3>", self.menu)
        self.tree.bind("<Configure>", self._schedule_flag_redraw, add="+")
        self.tree.bind("<ButtonRelease-1>", self._schedule_flag_redraw, add="+")
        # Canvas overlay paints real bitmap flags into a regular flag data column.
        self.flag_canvas = tk.Canvas(self.tree, highlightthickness=0, bd=0, takefocus=False)
        self.flag_canvas.bind("<Button-1>", self._flag_overlay_click)
        self.flag_canvas.bind("<Button-3>", self._flag_overlay_menu)
        self.flag_canvas.bind("<MouseWheel>", self._flag_overlay_wheel)
        self.flag_canvas.bind("<Button-4>", lambda _e: self.tree.yview_scroll(-1, "units"))
        self.flag_canvas.bind("<Button-5>", lambda _e: self.tree.yview_scroll(1, "units"))

        self.menu_obj = tk.Menu(self, tearoff=0, font=("Segoe UI", 10))
        self.menu_obj.add_command(label="", command=self.sync_context_target)
        self.menu_obj.add_command(label="", command=self.copy_selected)
        self.menu_obj.add_command(label="", command=self.copy_healthy)
        self.menu_obj.add_command(label="", command=self.copy_table)

        self.footer = ttk.Frame(self, padding=(12, 0, 12, 10))
        self.footer.pack(fill="x")
        self.footer_lbl = ttk.Label(self.footer, text="", foreground="#666666", anchor="e")
        self.footer_lbl.pack(side="right", fill="x", expand=True)
        self.network_status_lbl = ttk.Label(self.footer, text="", foreground="#a15c00", cursor="hand2", anchor=("e" if self.language == "fa" else "w"))
        self.network_status_lbl.pack(side="left", padx=(8, 12))
        self.network_status_lbl.bind("<Button-1>", lambda _event: self.open_network_test_dialog())
        self.auto_sync_status_lbl = ttk.Label(self.footer, text="", foreground="#777777", cursor="hand2", anchor=("e" if self.language == "fa" else "w"))
        self.auto_sync_status_lbl.pack(side="left", padx=(8, 12))
        self.auto_sync_status_lbl.bind("<Button-1>", lambda _event: self.open_auto_sync_dialog())
        self._refresh_auto_sync_status()

    def open_remote_dialog(self) -> None:
        if self.worker_running or self.sync_in_progress or self.remote_download_in_progress:
            self._message("info", self.t("download_busy"))
            return
        if self.remote_dialog is not None:
            try:
                if self.remote_dialog.winfo_exists():
                    self.remote_dialog.deiconify(); self.remote_dialog.lift(); self.remote_dialog.focus_force()
                    return
            except tk.TclError:
                pass
            self.remote_dialog = None
        dialog = tk.Toplevel(self)
        self.remote_dialog = dialog
        self._bind_dialog_shortcuts(dialog)
        dialog.transient(self)
        dialog.resizable(False, False)
        body = ttk.Frame(dialog, padding=12)
        body.pack(fill="both", expand=True)
        self.remote_dialog_vars = {
            "source": tk.StringVar(value=self.settings.get("remote_source", "builtin")),
            "url": tk.StringVar(value=self.settings.get("custom_server_url", "")),
        }
        source_rows = (
            ("builtin", "builtin", DEFAULT_SERVER_LIST_URL),
            ("githack", "githack", GITHACK_SERVER_LIST_URL),
            ("gistcdn", "gistcdn", GISTCDN_SERVER_LIST_URL),
        )
        self.remote_dialog_widgets = {}
        link_style = ttk.Style(dialog)
        link_style.configure("TinyLink.TButton", font=("Segoe UI Symbol", 7), padding=(1, 0))
        for source_code, text_key, source_url in source_rows:
            row = ttk.Frame(body)
            row.pack(fill="x", pady=(3, 3))
            radio = ttk.Radiobutton(
                row, text=self.t("download_" + text_key + "_option"),
                variable=self.remote_dialog_vars["source"], value=source_code,
                command=self._remote_source_changed,
            )
            link_btn = ttk.Button(row, text="🔗", width=2, style="TinyLink.TButton", command=lambda url=source_url: webbrowser.open(url, new=2))
            link_btn._tts_keep_center = True
            # Pack the icon first so it is the leading element in the current reading direction.
            if self.language == "fa":
                link_btn.pack(side="right", padx=(0, 5))
                radio.pack(side="right", fill="x", expand=True, anchor="e")
            else:
                link_btn.pack(side="left", padx=(0, 5))
                radio.pack(side="left", fill="x", expand=True, anchor="w")
            self._attach_tooltip(link_btn, lambda url=source_url: url)
            self.remote_dialog_widgets[source_code] = radio
            self.remote_dialog_widgets[source_code + "_link"] = link_btn
            self.remote_dialog_widgets[source_code + "_row"] = row

        custom_row = ttk.Frame(body)
        custom_row.pack(fill="x", pady=(5, 0))
        rb_custom = ttk.Radiobutton(
            custom_row, text="", variable=self.remote_dialog_vars["source"],
            value="custom", command=self._remote_source_changed,
        )
        rb_custom.pack(side="right" if self.language == "fa" else "left", fill="x", expand=True)
        custom_label = ttk.Label(body, text="", anchor="e" if self.language == "fa" else "w")
        custom_label.pack(anchor="e" if self.language == "fa" else "w", fill="x", pady=(5, 2))
        custom_row_entry = ttk.Frame(body)
        custom_row_entry.pack(fill="x")
        custom_link = ttk.Button(custom_row_entry, text="🔗", width=2, style="TinyLink.TButton", command=self._open_custom_remote_url)
        custom_entry = ttk.Entry(custom_row_entry, textvariable=self.remote_dialog_vars["url"], width=76)
        if self.language == "fa":
            custom_link.pack(side="right", padx=(0, 5))
            custom_entry.pack(side="right", fill="x", expand=True)
        else:
            custom_link.pack(side="left", padx=(0, 5))
            custom_entry.pack(side="left", fill="x", expand=True)
        custom_link._tts_keep_center = True
        self._attach_tooltip(custom_link, lambda: self.remote_dialog_vars.get("url", tk.StringVar()).get().strip() or self.t("download_custom_url"))
        buttons = ttk.Frame(body)
        buttons.pack(fill="x", pady=(10, 0))
        fetch_btn = ttk.Button(buttons, text="", command=self._start_remote_download)
        fetch_btn.pack(side="right" if self.language == "fa" else "left", padx=3)
        close_btn = ttk.Button(buttons, text="", command=self._close_remote_dialog)
        close_btn.pack(side="left" if self.language == "fa" else "right", padx=3)
        self.remote_dialog_widgets.update({
            "custom": rb_custom, "custom_label": custom_label, "custom_entry": custom_entry,
            "custom_link": custom_link, "fetch": fetch_btn, "close": close_btn,
            "custom_row": custom_row, "custom_row_entry": custom_row_entry,
        })
        dialog.protocol("WM_DELETE_WINDOW", self._close_remote_dialog)
        self._refresh_remote_dialog_labels()
        self._remote_source_changed()
        self.center_dialog(dialog, 710, 305)
        self._set_direction_recursive(dialog, "e" if self.language == "fa" else "w", "right" if self.language == "fa" else "left")
        dialog.grab_set()
        dialog.focus_set()
        self.apply_theme(save=False)

    def _open_custom_remote_url(self) -> None:
        try:
            url = self.remote_dialog_vars["url"].get().strip()
            parsed = urllib.parse.urlsplit(url)
            if parsed.scheme not in ("http", "https") or not parsed.hostname:
                raise ValueError("Invalid URL")
            webbrowser.open(url, new=2)
        except Exception as exc:
            self._message("warning", self.err("remote_invalid_url", detail=str(exc)))

    def _refresh_remote_dialog_labels(self) -> None:
        dialog = self.remote_dialog
        if dialog is None:
            return
        try:
            if not dialog.winfo_exists():
                self.remote_dialog = None
                return
            widgets = self.remote_dialog_widgets
            dialog.title(self.t("download_dialog_title"))
            source_info = (
                ("builtin", "builtin"), ("githack", "githack"), ("gistcdn", "gistcdn"),
            )
            for source_code, text_key in source_info:
                widgets[source_code].configure(text=self.t("download_" + text_key + "_option"))
            widgets["custom"].configure(text=self.t("download_custom_option"))
            widgets["custom_label"].configure(text=self.t("download_custom_url"))
            widgets["fetch"].configure(text=self.t("download_start"))
            widgets["close"].configure(text=self.t("download_close"))
            for source_code, _text_key in source_info:
                row = widgets[source_code + "_row"]
                radio = widgets[source_code]
                link = widgets[source_code + "_link"]
                radio.pack_forget()
                link.pack_forget()
                if self.language == "fa":
                    link.pack(side="right", padx=(0, 5))
                    radio.pack(side="right", fill="x", expand=True, anchor="e")
                else:
                    link.pack(side="left", padx=(0, 5))
                    radio.pack(side="left", fill="x", expand=True, anchor="w")
            widgets["custom"].pack_configure(side="right" if self.language == "fa" else "left")
            widgets["custom_label"].configure(anchor="e" if self.language == "fa" else "w")
            widgets["custom_entry"].configure(justify="right" if self.language == "fa" else "left")
            widgets["custom_link"].pack_forget()
            widgets["custom_entry"].pack_forget()
            if self.language == "fa":
                widgets["custom_link"].pack(side="right", padx=(0, 5))
                widgets["custom_entry"].pack(side="right", fill="x", expand=True)
            else:
                widgets["custom_link"].pack(side="left", padx=(0, 5))
                widgets["custom_entry"].pack(side="left", fill="x", expand=True)
            self._set_pack_side(widgets["fetch"], "right" if self.language == "fa" else "left")
            self._set_pack_side(widgets["close"], "left" if self.language == "fa" else "right")
            self._set_direction_recursive(dialog, "e" if self.language == "fa" else "w", "right" if self.language == "fa" else "left")
        except (tk.TclError, KeyError, AttributeError):
            pass

    def _remote_source_changed(self) -> None:
        try:
            custom = self.remote_dialog_vars.get("source").get() == "custom"
            self.remote_dialog_widgets["custom_entry"].configure(state="normal" if custom else "disabled")
        except (tk.TclError, KeyError, AttributeError):
            pass

    def _save_remote_selection(self) -> tuple[str, str]:
        source = self.remote_dialog_vars["source"].get()
        if source not in ("builtin", "githack", "gistcdn", "custom"):
            source = "builtin"
        custom_url = self.remote_dialog_vars["url"].get().strip()[:2048]
        self.settings["remote_source"] = source
        self.settings["custom_server_url"] = custom_url
        self._save_preferences()
        return source, custom_url

    def _close_remote_dialog(self) -> None:
        if self.remote_dialog is not None:
            try:
                if self.remote_dialog_vars:
                    self._save_remote_selection()
                self.remote_dialog.grab_release()
                self.remote_dialog.destroy()
            except tk.TclError:
                pass
        self.remote_dialog = None
        self.remote_dialog_vars.clear()
        self.remote_dialog_widgets.clear()

    def _start_remote_download(self) -> None:
        source, custom_url = self._save_remote_selection()
        url = SERVER_LIST_SOURCE_URLS.get(source, custom_url if source == "custom" else "")
        try:
            parsed = urllib.parse.urlsplit(url) if url else None
        except ValueError:
            parsed = None
        if not parsed or parsed.scheme not in ("http", "https") or not parsed.hostname:
            self._message("warning", self.err("remote_invalid_url"))
            return
        if self.worker_running or self.sync_in_progress or self.remote_download_in_progress:
            self._message("info", self.t("download_busy"))
            return
        self._close_remote_dialog()
        self.remote_download_in_progress = True
        self.remote_source_url = url
        self.update_guidance("download")
        self.guidance_lbl.configure(text=self.t("download_fetching"))
        self._ensure_polling()

        def worker():
            try:
                hosts = fetch_remote_server_list(url)
                event = ("remote_loaded", hosts, url) if hosts else ("remote_failed", "remote_no_servers", "")
            except TimeoutError:
                event = ("remote_failed", "remote_fetch_timeout", "")
            except urllib.error.URLError as exc:
                reason = getattr(exc, "reason", None)
                is_timeout = isinstance(reason, (TimeoutError, socket.timeout))
                event = ("remote_failed", "remote_fetch_timeout" if is_timeout else "remote_fetch_failed", str(exc)[:500])
            except OverflowError as exc:
                event = ("remote_failed", "remote_too_large", str(exc))
            except ValueError as exc:
                value = str(exc)
                key = value if value in ("remote_invalid_url", "remote_not_text", "remote_text_decode_failed", "remote_no_servers") else "remote_fetch_failed"
                event = ("remote_failed", key, value)
            except Exception as exc:
                event = ("remote_failed", "remote_fetch_failed", (str(exc) or type(exc).__name__)[:500])
            self._post_event(event)

        self.remote_download_thread = self._start_background_thread(worker, name="remote-server-list")

    def _handle_remote_loaded(self, hosts: list[str], url: str) -> None:
        self.remote_download_in_progress = False; self.remote_download_thread = None
        self.servers = hosts
        self.country_by_host.clear()
        self.country_catalog_by_code.clear()
        self.file_path = urllib.parse.urlsplit(url).hostname or url
        self.results.clear(); self.iid_server.clear(); self.iid_by_server.clear(); self.ordered_iids.clear()
        self.context_iid = None
        for item in self.tree.get_children(""):
            self.tree.delete(item)
        for variable in self.filter_vars.values():
            variable.set("")
        self.total = len(hosts); self.done = self.good = self.bad = 0; self.test_finalized = False
        self.bar["value"] = 0; self.stats_update(); self.update_filter_count(0); self._update_file_label()
        self.update_guidance("start")
        self.start()

    def check_internet_connectivity(self) -> None:
        """Startup check: only the primary raw server-list file decides green/red."""
        if self.closing or self.network_check_in_progress:
            return
        self.network_check_in_progress = True
        try:
            self.network_status_lbl.configure(text=self.t("network_checking"), foreground="#c58a38")
        except tk.TclError:
            pass
        self.network_check_thread = self._start_background_thread(
            self._network_check_worker, name="primary-list-connectivity"
        )
        self._ensure_polling()

    def _network_check_worker(self) -> None:
        try:
            primary = check_primary_server_list()
            event = ("network_status", primary)
        except Exception as exc:
            event = ("network_status", {"ok": False, "host_count": 0, "detail": str(exc) or type(exc).__name__})
        self._post_event(event)

    def _apply_network_status(self, result: dict) -> None:
        self.network_check_in_progress = False
        self.network_status_details = result
        self.network_status_ok = bool(result.get("ok"))
        text = self.t("network_ok") if self.network_status_ok else self.t("network_bad")
        color = self.colors.get("green", "#176b35") if self.network_status_ok else self.colors.get("red", "#a32626")
        self.network_status_lbl.configure(text=text, foreground=color)
        if not self.network_status_ok:
            _raw_log("network_primary_source_failed", str(result.get("detail", ""))[:1500])

    def open_network_test_dialog(self) -> None:
        """Display every configured Internet endpoint with its validation result."""
        if self.network_dialog is not None:
            try:
                if self.network_dialog.winfo_exists():
                    self.network_dialog.deiconify()
                    self.network_dialog.lift()
                    self.network_dialog.focus_force()
                    return
            except tk.TclError:
                pass
            self.network_dialog = None

        try:
            config = internet_connectivity.load_config(resource_path("internet_check_urls.json"))
            endpoints = list(config.get("endpoints", []))
            if not endpoints:
                raise ValueError("The Internet endpoint configuration is empty")
        except Exception as exc:
            _raw_log("network_probe_failed", f"Could not load Internet endpoint config: {exc}")
            self._message("error", self.err("network_config_failed", detail=str(exc)))
            return

        self.network_endpoints = endpoints
        self.network_dialog_rows = {str(endpoint.get("id")): None for endpoint in endpoints}
        self.network_dialog_iids = {}
        self.network_progress_counts = (0, len(endpoints))
        self.network_summary_data = None
        if not self.network_test_in_progress:
            self.network_test_has_run = False

        dialog = tk.Toplevel(self)
        self.network_dialog = dialog
        self._bind_dialog_shortcuts(dialog)
        dialog.title(self.t("network_details_title"))
        # Keep a normal decorated top-level so Windows displays Minimize and Maximize.
        dialog.resizable(True, True)
        body = ttk.Frame(dialog, padding=12)
        body.pack(fill="both", expand=True)
        body.columnconfigure(0, weight=1)
        body.rowconfigure(1, weight=1)
        self.network_intro_lbl = ttk.Label(
            body, text=self.t("network_dialog_intro"), wraplength=1100,
            justify="right" if self.language == "fa" else "left",
        )
        self.network_intro_lbl.grid(row=0, column=0, sticky="ew", pady=(0, 8))

        table_frame = ttk.Frame(body)
        table_frame.grid(row=1, column=0, sticky="nsew")
        table_frame.rowconfigure(0, weight=1)
        table_frame.columnconfigure(0, weight=1)
        columns = ("no", "provider", "name", "url", "category", "result", "http", "elapsed", "detail")
        self.network_tree_columns = columns
        tree = ttk.Treeview(table_frame, columns=columns, show="headings", height=25)
        # Logical column 1 (row number) remains the leading column: rightmost in RTL,
        # leftmost in LTR. The horizontal viewport starts at that leading edge.
        tree.configure(displaycolumns=tuple(reversed(columns)) if self.language == "fa" else columns)
        self.network_tree = tree
        widths = {
            "no": (55, 45, "center"), "provider": (125, 90, "center"),
            "name": (225, 150, "w"), "url": (360, 220, "w"),
            "category": (145, 110, "center"), "result": (220, 170, "center"),
            "http": (90, 75, "center"), "elapsed": (105, 85, "center"),
            "detail": (300, 180, "w"),
        }
        for column in columns:
            width, minimum, anchor = widths[column]
            if column in ("name", "url", "detail"):
                anchor = "e" if self.language == "fa" else "w"
            tree.column(column, width=width, minwidth=minimum, stretch=(column in ("name", "url", "detail")), anchor=anchor)
        tree.tag_configure("passed", foreground="#16803c")
        tree.tag_configure("reached", foreground="#a66a00")
        tree.tag_configure("failed", foreground="#c62828")
        tree.tag_configure("pending", foreground=self.colors.get("muted", "#777777"))
        y_scroll = ttk.Scrollbar(table_frame, orient="vertical", command=tree.yview)
        x_scroll = ttk.Scrollbar(table_frame, orient="horizontal", command=tree.xview)
        self.network_y_scroll = y_scroll
        self.network_x_scroll = x_scroll
        tree.configure(yscrollcommand=self._network_tree_y_scroll, xscrollcommand=self._network_tree_x_scroll)
        tree.grid(row=0, column=0, sticky="nsew")
        y_scroll.grid(row=0, column=1, sticky="ns")
        x_scroll.grid(row=1, column=0, sticky="ew")
        tree.bind("<Configure>", lambda _event: self._schedule_network_gridlines(), add="+")
        tree.bind("<Expose>", lambda _event: self._schedule_network_gridlines(), add="+")

        self.network_dialog_iids = {}
        for endpoint in endpoints:
            key = str(endpoint.get("id"))
            name = endpoint.get("name_fa") if self.language == "fa" else endpoint.get("name_en")
            values = (
                endpoint.get("id", ""), endpoint.get("provider", ""), name or "",
                endpoint.get("url", ""), endpoint.get("category", ""),
                self.t("network_pending"), "—", "—", "",
            )
            iid = tree.insert("", "end", values=values, tags=("pending",))
            self.network_dialog_iids[key] = iid

        # Keep the first logical data row visibly selected and focused on initial open.
        first_iid = next(iter(self.network_dialog_iids.values()), None)
        if first_iid:
            tree.selection_set(first_iid)
            tree.focus(first_iid)
            tree.see(first_iid)
        self.network_dialog_language = self.language
        tree.yview_moveto(0.0)
        tree.xview_moveto(1.0 if self.language == "fa" else 0.0)

        self.network_progress_lbl = ttk.Label(body, text="", anchor="e" if self.language == "fa" else "w")
        self.network_progress_lbl.grid(row=2, column=0, sticky="ew", pady=(8, 2))
        self.network_summary_lbl = ttk.Label(body, text=self.t("network_primary_source_detail"), anchor="e" if self.language == "fa" else "w", wraplength=1120)
        self.network_summary_lbl.grid(row=3, column=0, sticky="ew", pady=(0, 8))
        buttons = ttk.Frame(body)
        buttons.grid(row=4, column=0, sticky="ew")
        self.network_test_btn = ttk.Button(buttons, text=self.t("network_test_button"), command=self._network_test_button_action)
        self.network_test_btn.pack(side="right" if self.language == "fa" else "left", padx=4)
        self.network_exit_btn = ttk.Button(buttons, text=self.t("network_exit"), command=self._close_network_test_dialog)
        self.network_exit_btn.pack(side="left" if self.language == "fa" else "right", padx=4)
        dialog.protocol("WM_DELETE_WINDOW", self._close_network_test_dialog)
        self._refresh_network_test_dialog_text()

        work_area = self._get_monitor_work_area(self)
        left, top, right, bottom = work_area
        work_width, work_height = max(1, right - left), max(1, bottom - top)
        self._store_work_area_settings(work_area, save=True)
        try:
            internet_percent = min(100, max(50, int(self.settings.get("internet_window_percent", 80))))
        except (TypeError, ValueError):
            internet_percent = 80
        dialog_width = max(1, round(work_width * internet_percent / 100))
        dialog_height = max(1, round(work_height * internet_percent / 100))
        self.network_dialog_requested_size = (dialog_width, dialog_height)
        dialog.minsize(min(900, dialog_width), min(620, dialog_height))
        if internet_percent >= 100:
            dialog.state("zoomed")
        else:
            dialog_x = left + (work_width - dialog_width) // 2
            dialog_y = top + (work_height - dialog_height) // 2
            dialog.geometry(f"{dialog_width}x{dialog_height}+{max(0, dialog_x)}+{max(0, dialog_y)}")
        self._set_window_icon(dialog)
        try:
            dialog.wm_attributes("-toolwindow", False)
        except tk.TclError:
            pass
        dialog.grab_set()
        dialog.focus_set()
        self._set_direction_recursive(dialog, "e" if self.language == "fa" else "w", "right" if self.language == "fa" else "left")
        self._schedule_network_gridlines()
        dialog.after_idle(self._center_network_dialog)
        self._schedule_widget_after(dialog, 180, self._center_network_dialog)
        if self.network_test_in_progress:
            self._refresh_network_test_dialog_text()

    def _refresh_network_test_dialog_text(self) -> None:
        dialog = self.network_dialog
        tree = self.network_tree
        if dialog is None or tree is None:
            return
        try:
            if not dialog.winfo_exists():
                return
            align = "e" if self.language == "fa" else "w"
            justify = "right" if self.language == "fa" else "left"
            dialog.title(self.t("network_details_title"))
            if getattr(self, "network_tree_columns", None):
                tree.configure(displaycolumns=tuple(reversed(self.network_tree_columns)) if self.language == "fa" else self.network_tree_columns)
                table_frame = tree.master
                if self.language == "fa":
                    table_frame.columnconfigure(0, weight=0)
                    table_frame.columnconfigure(1, weight=1)
                    tree.grid_configure(row=0, column=1)
                    if self.network_y_scroll is not None:
                        self.network_y_scroll.grid_configure(row=0, column=0)
                    if self.network_x_scroll is not None:
                        self.network_x_scroll.grid_configure(row=1, column=1)
                else:
                    table_frame.columnconfigure(0, weight=1)
                    table_frame.columnconfigure(1, weight=0)
                    tree.grid_configure(row=0, column=0)
                    if self.network_y_scroll is not None:
                        self.network_y_scroll.grid_configure(row=0, column=1)
                    if self.network_x_scroll is not None:
                        self.network_x_scroll.grid_configure(row=1, column=0)
            if self.network_dialog_language != self.language:
                tree.xview_moveto(1.0 if self.language == "fa" else 0.0)
                self.network_dialog_language = self.language
            headings = {
                "no": "network_col_no", "provider": "network_col_provider", "name": "network_col_name",
                "url": "network_col_url", "category": "network_col_category", "result": "network_col_result",
                "http": "network_col_http", "elapsed": "network_col_elapsed", "detail": "network_col_detail",
            }
            for column, key in headings.items():
                heading_text = self.t(key)
                if self.network_sort_column == column:
                    heading_text += "  " + ("▼" if self.network_sort_descending else "▲")
                tree.heading(
                    column, text=heading_text,
                    anchor="center" if column in ("no", "http", "elapsed", "result") else align,
                    command=lambda selected_column=column: self._sort_network_tree(selected_column),
                )
                if column in ("url", "category"):
                    # The header remains localized RTL/LTR, but these two data columns are LTR.
                    tree.column(column, anchor="w")
                elif column in ("name", "detail"):
                    tree.column(column, anchor="e" if self.language == "fa" else "w")
            for endpoint in self.network_endpoints:
                key = str(endpoint.get("id"))
                iid = self.network_dialog_iids.get(key)
                if not iid:
                    continue
                result = self.network_dialog_rows.get(key)
                name = endpoint.get("name_fa") if self.language == "fa" else endpoint.get("name_en")
                if result is None:
                    label, tag, http_status, elapsed, detail = self.t("network_pending"), "pending", "—", "—", ""
                elif result.get("check_passed"):
                    label, tag = self.t("network_passed"), "passed"
                    http_status = result.get("http_status") or "—"
                    elapsed = f'{result["elapsed_ms"]:.1f} ms' if result.get("elapsed_ms") is not None else "—"
                    detail = result.get("message") or ""
                elif endpoint.get("ipv6_only") and not result.get("http_reached"):
                    label, tag = self.t("network_ipv6_unavailable"), "pending"
                    http_status = "—"
                    elapsed = f'{result["elapsed_ms"]:.1f} ms' if result.get("elapsed_ms") is not None else "—"
                    detail = result.get("error") or result.get("message") or ""
                elif result.get("http_reached"):
                    label, tag = self.t("network_http_reached"), "reached"
                    http_status = result.get("http_status") or "—"
                    elapsed = f'{result["elapsed_ms"]:.1f} ms' if result.get("elapsed_ms") is not None else "—"
                    detail = result.get("message") or result.get("error") or ""
                else:
                    label, tag = self.t("network_failed"), "failed"
                    http_status = "—"
                    elapsed = f'{result["elapsed_ms"]:.1f} ms' if result.get("elapsed_ms") is not None else "—"
                    detail = result.get("error") or result.get("message") or ""
                values = (
                    endpoint.get("id", ""), endpoint.get("provider", ""), name or "",
                    endpoint.get("url", ""), endpoint.get("category", ""), label,
                    http_status, elapsed, str(detail)[:500],
                )
                tree.item(iid, values=values, tags=(tag,))
            if self.network_intro_lbl is not None:
                self.network_intro_lbl.configure(text=self.t("network_dialog_intro"), justify=justify)
            if self.network_progress_lbl is not None:
                done, total = self.network_progress_counts
                self.network_progress_lbl.configure(
                    text=self.t("network_progress", done=done, total=total) if self.network_test_in_progress or done else "",
                    anchor=align,
                )
            if self.network_summary_lbl is not None:
                data = self.network_summary_data
                if data is None:
                    summary = self.t("network_primary_source_detail")
                elif data.get("cancelled"):
                    summary = self.t("network_partial_summary", checked=data.get("checked", 0), total=data.get("total", 0),
                                     verified=data.get("verified", 0), reached=data.get("reached", 0),
                                     ignored_ipv6=data.get("ignored_ipv6", 0))
                else:
                    status = self.t("network_ok") if data.get("internet_ok") else self.t("network_bad")
                    summary = self.t("network_summary_detailed", verified=data.get("verified", 0),
                                     reached=data.get("reached", 0), checked=data.get("checked", 0),
                                     percent=data.get("percent", 0.0), groups=data.get("groups", 0),
                                     ignored_ipv6=data.get("ignored_ipv6", 0), status=status)
                self.network_summary_lbl.configure(text=summary, anchor=align)
            if self.network_test_btn is not None:
                stopping = bool(self.network_test_stop_event and self.network_test_stop_event.is_set())
                if self.network_test_in_progress:
                    button_text = self.t("network_test_stopping") if stopping else self.t("network_test_stop")
                    button_state = "disabled" if stopping else "normal"
                else:
                    button_text = self.t("network_test_again") if self.network_test_has_run else self.t("network_test_button")
                    button_state = "normal"
                self.network_test_btn.configure(text=button_text, state=button_state)
            if self.network_exit_btn is not None:
                self.network_exit_btn.configure(text=self.t("network_exit"))
                self._set_pack_side(self.network_test_btn, "right" if self.language == "fa" else "left")
                self._set_pack_side(self.network_exit_btn, "left" if self.language == "fa" else "right")
            if self.network_sort_column:
                self._apply_network_tree_sort()
            self._set_direction_recursive(dialog, align, justify)
            self._schedule_network_gridlines()
        except tk.TclError:
            pass

    def _network_sort_value(self, iid: str, column: str):
        values = self.network_tree.item(iid, "values") if self.network_tree is not None else ()
        try:
            position = self.network_tree_columns.index(column)
            displayed = values[position]
        except (ValueError, IndexError, TypeError):
            displayed = ""
        key = next((key for key, row_iid in self.network_dialog_iids.items() if row_iid == iid), None)
        endpoint = next((item for item in self.network_endpoints if str(item.get("id")) == key), {})
        result = self.network_dialog_rows.get(key) if key is not None else None

        if column == "no":
            try: return int(endpoint.get("id", displayed))
            except (TypeError, ValueError): return None
        if column == "http":
            value = result.get("http_status") if result else None
            try: return int(value) if value is not None else None
            except (TypeError, ValueError): return None
        if column == "elapsed":
            value = result.get("elapsed_ms") if result else None
            try: return float(value) if value is not None else None
            except (TypeError, ValueError): return None
        if column == "provider":
            return str(endpoint.get("provider") or displayed or "").casefold()
        if column == "name":
            name_key = "name_fa" if self.language == "fa" else "name_en"
            return str(endpoint.get(name_key) or displayed or "").casefold()
        if column == "url":
            return str(endpoint.get("url") or displayed or "").casefold()
        if column == "category":
            return str(endpoint.get("category") or displayed or "").casefold()
        if column == "result":
            return str(displayed or "").casefold()
        if column == "detail":
            return str((result or {}).get("message") or displayed or "").casefold()
        return str(displayed or "").casefold()

    def _sort_network_tree(self, column: str) -> None:
        """Sort the diagnostics table by a clicked column header."""
        if self.network_tree is None:
            return
        if self.network_sort_column == column:
            self.network_sort_descending = not self.network_sort_descending
        else:
            self.network_sort_column = column
            self.network_sort_descending = False
        self._apply_network_tree_sort()
        self._refresh_network_test_dialog_text()

    def _apply_network_tree_sort(self) -> None:
        tree = self.network_tree
        column = self.network_sort_column
        if tree is None or not column:
            return
        try:
            children = list(tree.get_children(""))
            keyed = [(iid, self._network_sort_value(iid, column)) for iid in children]
            present = [(iid, key) for iid, key in keyed if key is not None and key != ""]
            missing = [iid for iid, key in keyed if key is None or key == ""]
            present.sort(key=lambda pair: pair[1], reverse=self.network_sort_descending)
            ordered = [iid for iid, _key in present] + missing
            tree.set_children("", *ordered)
        except tk.TclError:
            pass

    def _resize_network_dialog_to_setting(self) -> None:
        dialog = self.network_dialog
        if dialog is None:
            return
        try:
            if not dialog.winfo_exists() or dialog.state() == "zoomed":
                return
            left, top, right, bottom = self._get_monitor_work_area(self)
            work_width, work_height = max(1, right-left), max(1, bottom-top)
            percent = min(100, max(50, int(self.settings.get("internet_window_percent", 80))))
            width = max(1, round(work_width * percent / 100))
            height = max(1, round(work_height * percent / 100))
            self.network_dialog_requested_size = (width, height)
            dialog.minsize(min(900, width), min(620, height))
            if percent >= 100:
                dialog.state("zoomed")
            else:
                if dialog.state() == "zoomed":
                    dialog.state("normal")
                x = left + (work_width-width)//2
                y = top + (work_height-height)//2
                dialog.geometry(f"{width}x{height}+{max(0,x)}+{max(0,y)}")
        except (tk.TclError, ValueError):
            pass

    def _center_network_dialog(self) -> None:
        dialog = self.network_dialog
        if dialog is None:
            return
        try:
            if not dialog.winfo_exists() or dialog.state() == "zoomed":
                return
            dialog.update_idletasks()
            self._set_window_icon(dialog)
            left, top, right, bottom = self._get_monitor_work_area(self)
            work_width, work_height = max(1, right - left), max(1, bottom - top)
            requested = self.network_dialog_requested_size
            if requested:
                width = min(max(dialog.winfo_width(), requested[0]), work_width)
                height = min(max(dialog.winfo_height(), requested[1]), work_height)
            else:
                width, height = min(dialog.winfo_width(), work_width), min(dialog.winfo_height(), work_height)
            x = left + max(0, (work_width - width) // 2)
            y = top + max(0, (work_height - height) // 2)
            dialog.geometry(f"{width}x{height}+{max(0, x)}+{max(0, y)}")
        except tk.TclError:
            pass

    def _network_tree_y_scroll(self, first, last) -> None:
        if self.network_y_scroll is not None:
            self.network_y_scroll.set(first, last)
        self._schedule_network_gridlines()

    def _network_tree_x_scroll(self, first, last) -> None:
        if self.network_x_scroll is not None:
            self.network_x_scroll.set(first, last)
        self._schedule_network_gridlines()

    def _schedule_network_gridlines(self, *_args) -> None:
        if self.closing or self.network_tree is None or self.network_gridline_redraw_after_id is not None:
            return
        try:
            self.network_gridline_redraw_after_id = self.after_idle(self._redraw_network_gridlines)
        except tk.TclError:
            self.network_gridline_redraw_after_id = None

    def _forward_network_gridline_mouse(self, event, sequence: str):
        try:
            tree = self.network_tree
            if tree is not None:
                x = event.x_root - tree.winfo_rootx()
                y = event.y_root - tree.winfo_rooty()
                tree.event_generate(sequence, x=x, y=y, state=event.state)
        except tk.TclError:
            pass
        return "break"

    def _network_gridline_wheel(self, event):
        try:
            if self.network_tree is not None:
                delta = getattr(event, "delta", 0)
                if delta:
                    self.network_tree.yview_scroll(-1 if delta > 0 else 1, "units")
                elif getattr(event, "num", None) == 4:
                    self.network_tree.yview_scroll(-1, "units")
                elif getattr(event, "num", None) == 5:
                    self.network_tree.yview_scroll(1, "units")
        except tk.TclError:
            pass
        return "break"

    def _redraw_network_gridlines(self) -> None:
        self.network_gridline_redraw_after_id = None
        tree = self.network_tree
        if tree is None:
            return
        try:
            if not self.settings.get("show_gridlines", True) or not tree.winfo_exists() or not tree.winfo_ismapped():
                for line in self.network_gridline_widgets:
                    line.place_forget()
                return
            width, height = max(1, tree.winfo_width()), max(1, tree.winfo_height())
            border = self.colors.get("border", "#d4d8dd")
            header_height = 26
            for y in range(1, min(height, 64)):
                if tree.identify_region(max(1, width // 2), y) == "cell":
                    header_height = y
                    break
            header_height = max(18, min(header_height, height - 1))
            vertical_positions = [0, width - 1]
            previous_column = None
            for x in range(width):
                current_column = tree.identify_column(x)
                if current_column and previous_column and current_column != previous_column:
                    vertical_positions.append(x)
                if current_column:
                    previous_column = current_column
            horizontal_positions = [header_height]
            previous_item = ""
            for y in range(header_height, height):
                current_item = tree.identify_row(y)
                if current_item and current_item != previous_item:
                    horizontal_positions.append(y)
                elif previous_item and not current_item:
                    horizontal_positions.append(y)
                previous_item = current_item
            specs = [(x, 0, 1, height) for x in sorted(set(vertical_positions))]
            specs.extend((0, y, width, 1) for y in sorted(set(horizontal_positions)) if 0 <= y < height)
            while len(self.network_gridline_widgets) < len(specs):
                line = tk.Frame(tree, background=border, bd=0, highlightthickness=0, takefocus=0)
                line.bind("<Button-1>", lambda e: self._forward_network_gridline_mouse(e, "<Button-1>"))
                line.bind("<Button-3>", lambda e: self._forward_network_gridline_mouse(e, "<Button-3>"))
                line.bind("<MouseWheel>", self._network_gridline_wheel)
                line.bind("<Button-4>", self._network_gridline_wheel)
                line.bind("<Button-5>", self._network_gridline_wheel)
                self.network_gridline_widgets.append(line)
            for index, line in enumerate(self.network_gridline_widgets):
                if index < len(specs):
                    x, y, w, h = specs[index]
                    line.configure(background=border)
                    line.place(x=x, y=y, width=w, height=h)
                    line.tk.call("raise", line._w)
                else:
                    line.place_forget()
        except (tk.TclError, AttributeError) as exc:
            _raw_log("ui_event_failed", f"Network table gridline redraw: {exc}")
            for line in self.network_gridline_widgets:
                try: line.place_forget()
                except tk.TclError: pass

    def _network_test_button_action(self) -> None:
        """Start a diagnostic run, or request cancellation of the active run."""
        if self.network_test_in_progress:
            self._stop_network_diagnostic()
        else:
            self._start_network_diagnostic()

    def _stop_network_diagnostic(self) -> None:
        """Request cooperative cancellation; in-flight requests end at their configured timeout."""
        stop_event = self.network_test_stop_event
        if stop_event is None or stop_event.is_set():
            return
        stop_event.set()
        if self.network_test_btn is not None:
            try:
                self.network_test_btn.configure(text=self.t("network_test_stopping"), state="disabled")
            except tk.TclError:
                pass

    def _start_network_diagnostic(self) -> None:
        if self.closing or self.network_test_in_progress:
            return
        if self.network_dialog is None or self.network_tree is None:
            return
        try:
            config = internet_connectivity.load_config(resource_path("internet_check_urls.json"))
            endpoints = list(config.get("endpoints", []))
            if not endpoints:
                raise ValueError("The Internet endpoint configuration is empty")
        except Exception as exc:
            self._message("error", self.err("network_config_failed", detail=str(exc)))
            _raw_log("network_probe_failed", f"Could not load Internet endpoint config: {exc}")
            return
        self.network_endpoints = endpoints
        self.network_dialog_rows = {str(endpoint.get("id")): None for endpoint in endpoints}
        for item in self.network_dialog_iids.values():
            try:
                self.network_tree.delete(item)
            except tk.TclError:
                pass
        self.network_dialog_iids.clear()
        self.network_sort_column = None
        self.network_sort_descending = False
        for endpoint in endpoints:
            key = str(endpoint.get("id"))
            name = endpoint.get("name_fa") if self.language == "fa" else endpoint.get("name_en")
            values = (endpoint.get("id", ""), endpoint.get("provider", ""), name or "", endpoint.get("url", ""),
                      endpoint.get("category", ""), self.t("network_pending"), "—", "—", "")
            iid = self.network_tree.insert("", "end", values=values, tags=("pending",))
            self.network_dialog_iids[key] = iid
        first_iid = next(iter(self.network_dialog_iids.values()), None)
        if first_iid:
            self.network_tree.selection_set(first_iid)
            self.network_tree.focus(first_iid)
            self.network_tree.see(first_iid)
        self.network_tree.yview_moveto(0.0)
        self.network_tree.xview_moveto(1.0 if self.language == "fa" else 0.0)
        self.network_dialog_language = self.language
        self.network_progress_counts = (0, len(endpoints))
        self.network_summary_data = None
        self.network_test_has_run = True
        self.network_test_in_progress = True
        self.network_test_stop_event = threading.Event()
        concurrency = min(20, max(1, int(self.settings.get("internet_concurrency", 20))))
        self._refresh_network_test_dialog_text()
        stop_event = self.network_test_stop_event
        self.network_test_thread = self._start_background_thread(
            lambda: self._network_diagnostic_worker(stop_event, endpoints, config.get("defaults", {}), concurrency),
            name="parallel-internet-connectivity-diagnostic",
        )
        self._ensure_polling()

    def _network_diagnostic_worker(self, stop_event: threading.Event, endpoints: list[dict], defaults: dict, concurrency: int) -> None:
        """Run the attached endpoint checks concurrently while retaining deterministic UI order."""
        from concurrent.futures import FIRST_COMPLETED, ThreadPoolExecutor, wait

        timeout = float(defaults.get("timeout_seconds", 5))
        max_bytes = int(defaults.get("max_response_bytes", 65536))
        user_agent = defaults.get("user_agent")
        results: list[dict] = []
        executor = ThreadPoolExecutor(max_workers=max(1, min(20, concurrency)), thread_name_prefix="internet-check")
        future_to_endpoint = {
            executor.submit(
                internet_connectivity.check_endpoint,
                endpoint,
                timeout=timeout,
                max_response_bytes=max_bytes,
                user_agent=user_agent,
            ): endpoint
            for endpoint in endpoints
        }
        pending = set(future_to_endpoint)
        processed = set()
        total = len(endpoints)

        def collect(future) -> None:
            endpoint = future_to_endpoint[future]
            try:
                result = future.result()
            except Exception as exc:
                result = {
                    "id": endpoint.get("id"), "provider": endpoint.get("provider"),
                    "name_en": endpoint.get("name_en"), "name_fa": endpoint.get("name_fa"),
                    "url": endpoint.get("url"), "independence_group": endpoint.get("independence_group"),
                    "ipv6_only": bool(endpoint.get("ipv6_only", False)), "http_reached": False,
                    "check_passed": False, "http_status": None, "elapsed_ms": None,
                    "message": f"Unexpected test error: {exc}", "error": str(exc),
                }
            results.append(result)
            processed.add(future)
            self._post_event(("network_test_row", result, len(results), total))

        try:
            while pending and not stop_event.is_set() and not self.closing:
                finished, pending = wait(pending, timeout=0.15, return_when=FIRST_COMPLETED)
                for future in finished:
                    collect(future)
            if stop_event.is_set() or self.closing:
                for future in pending:
                    future.cancel()
            # Requests already in progress are bounded by the JSON timeout.
            executor.shutdown(wait=True, cancel_futures=True)
            # Include any in-flight request that completed while cancellation was draining.
            for future in future_to_endpoint:
                if future not in processed and future.done() and not future.cancelled():
                    collect(future)
        except Exception as exc:
            _raw_log("network_probe_failed", f"Internet diagnostic worker failed: {exc}")
            try:
                executor.shutdown(wait=False, cancel_futures=True)
            except Exception:
                pass
        results.sort(key=lambda item: next((i for i, ep in enumerate(endpoints) if ep.get("id") == item.get("id")), 10**9))
        try:
            summary = internet_connectivity.summarize(results, required_providers=2)
        except Exception as exc:
            summary = {"check_passed_count": 0, "http_reached_count": 0,
                       "independent_provider_groups_verified": 0,
                       "internet_confirmed_by_expected_checks": False, "summary_error": str(exc)}
        self._post_event(("network_test_complete", results, summary, total, stop_event.is_set()))

    def _apply_network_test_row(self, result: dict, done: int, total: int) -> None:
        key = str(result.get("id"))
        if key in self.network_dialog_rows:
            self.network_dialog_rows[key] = result
        self.network_progress_counts = (done, total)
        self._refresh_network_test_dialog_text()

    def _apply_network_test_complete(self, results: list[dict], summary: dict, total: int, cancelled: bool) -> None:
        self.network_test_in_progress = False
        self.network_test_thread = None
        self.network_test_stop_event = None
        for result in results:
            key = str(result.get("id"))
            if key in self.network_dialog_rows:
                self.network_dialog_rows[key] = result
        checked = len(results)
        verified = int(summary.get("check_passed_count", 0))
        reached = int(summary.get("http_reached_count", 0))
        groups = int(summary.get("independent_provider_groups_verified", 0))
        results_by_id = {str(item.get("id")): item for item in results}
        ipv6_ignored = sum(
            1 for endpoint in self.network_endpoints
            if endpoint.get("ipv6_only")
            and (result := results_by_id.get(str(endpoint.get("id")))) is not None
            and not result.get("http_reached")
        )
        applicable_total = max(0, total - ipv6_ignored)
        percent = (verified / applicable_total * 100.0) if applicable_total else 0.0
        internet_ok = bool(summary.get("internet_confirmed_by_expected_checks"))
        self.network_progress_counts = (checked, total)
        self.network_summary_data = {
            "checked": checked, "total": total, "verified": verified,
            "reached": reached, "groups": groups, "percent": percent,
            "ignored_ipv6": ipv6_ignored,
            "internet_ok": internet_ok, "cancelled": bool(cancelled or checked < total),
        }
        if not cancelled and checked == total:
            self.network_status_ok = internet_ok
            self.network_status_details = summary
            self.network_status_lbl.configure(
                text=self.t("network_ok") if internet_ok else self.t("network_bad"),
                foreground=self.colors.get("green", "#176b35") if internet_ok else self.colors.get("red", "#a32626"),
            )
            if not internet_ok:
                _raw_log("network_probe_failed", f"No quorum of verified independent providers: {summary}")
        for result in results:
            ipv6_unavailable = bool(result.get("ipv6_only")) and not result.get("http_reached")
            if not result.get("check_passed") and not ipv6_unavailable:
                _raw_log("network_probe_failed", f"#{result.get('id')} {result.get('url')}: {result.get('message', '')}"[:1500])
        self._refresh_network_test_dialog_text()

    def _close_network_test_dialog(self) -> None:
        if self.network_test_stop_event is not None:
            self.network_test_stop_event.set()
        elif self.network_test_thread is None or not self.network_test_thread.is_alive():
            self.network_test_in_progress = False
        try:
            if self.network_dialog is not None:
                self.network_dialog.grab_release()
                self.network_dialog.destroy()
        except tk.TclError:
            pass
        self.network_dialog = None
        self.network_tree = None
        self.network_dialog_language = None
        self.network_dialog_requested_size = None
        if self.network_gridline_redraw_after_id is not None:
            try: self.after_cancel(self.network_gridline_redraw_after_id)
            except tk.TclError: pass
        self.network_gridline_redraw_after_id = None
        self.network_gridline_widgets.clear()
        self.network_y_scroll = None
        self.network_x_scroll = None
        self.network_progress_lbl = None
        self.network_intro_lbl = None
        self.network_summary_lbl = None
        self.network_test_btn = None
        self.network_exit_btn = None
        self.network_progress_counts = (0, 0)
        self.network_summary_data = None
        self.network_dialog_rows.clear()
        self.network_dialog_iids.clear()

    def _tree_y_scroll(self, first, last) -> None:
        self.y_scroll.set(first, last)
        self._schedule_flag_redraw()
        self._schedule_table_gridlines()

    def _tree_x_scroll(self, first, last) -> None:
        self.x_scroll.set(first, last)
        self._schedule_flag_redraw()
        self._schedule_table_gridlines()

    def _schedule_flag_redraw(self, *_args) -> None:
        self._schedule_table_gridlines()
        if self.closing or not hasattr(self, "flag_canvas") or self.flag_redraw_after_id is not None:
            return
        try:
            self.flag_redraw_after_id = self.after_idle(self._redraw_flag_column)
        except tk.TclError:
            self.flag_redraw_after_id = None

    def _schedule_table_gridlines(self) -> None:
        if self.closing or not hasattr(self, "tree") or self.gridline_redraw_after_id is not None:
            return
        try:
            self.gridline_redraw_after_id = self.after_idle(self._redraw_table_gridlines)
        except tk.TclError:
            self.gridline_redraw_after_id = None

    def _forward_gridline_mouse(self, event, sequence: str):
        """Forward clicks on one-pixel separator widgets to the underlying Treeview."""
        try:
            x = event.x_root - self.tree.winfo_rootx()
            y = event.y_root - self.tree.winfo_rooty()
            self.tree.event_generate(sequence, x=x, y=y, state=event.state)
        except tk.TclError:
            pass
        return "break"

    def _redraw_table_gridlines(self) -> None:
        """Paint subtle one-pixel cell separators over visible Treeview rows and columns."""
        self.gridline_redraw_after_id = None
        if self.closing or self.is_in_tray:
            return
        if not self.settings.get("show_gridlines", True):
            for line in self.table_gridline_widgets:
                try: line.place_forget()
                except tk.TclError: pass
            return
        try:
            if not self.tree.winfo_exists() or not self.tree.winfo_ismapped():
                for line in self.table_gridline_widgets:
                    line.place_forget()
                return
            width = max(1, self.tree.winfo_width())
            height = max(1, self.tree.winfo_height())
            border = self.colors.get("border", "#d4d8dd")

            # Detect the header/body boundary using Tk's own region classifier.
            header_height = 26
            for y in range(1, min(height, 64)):
                if self.tree.identify_region(max(1, width // 2), y) == "cell":
                    header_height = y
                    break
            header_height = max(18, min(header_height, height - 1))

            # Find actual visible column boundaries. This respects RTL/LTR and
            # the current horizontal scroll offset without assumptions about order.
            vertical_positions = [0, width - 1]
            previous_column = None
            for x in range(width):
                current_column = self.tree.identify_column(x)
                if current_column and previous_column and current_column != previous_column:
                    vertical_positions.append(x)
                if current_column:
                    previous_column = current_column

            # Determine the start edge of each visible row by scanning the
            # visible viewport only (never iterating all imported rows).
            horizontal_positions = [header_height]
            previous_item = ""
            scan_x = max(1, width // 2)
            for y in range(header_height, height):
                current_item = self.tree.identify_row(y)
                if current_item and current_item != previous_item:
                    horizontal_positions.append(y)
                elif previous_item and not current_item:
                    # Close the bottom edge of the last visible row too.
                    horizontal_positions.append(y)
                previous_item = current_item

            specs = []
            for x in sorted(set(vertical_positions)):
                specs.append((x, 0, 1, height))
            for y in sorted(set(horizontal_positions)):
                if 0 <= y < height:
                    specs.append((0, y, width, 1))

            while len(self.table_gridline_widgets) < len(specs):
                line = tk.Frame(self.tree, background=border, bd=0, highlightthickness=0, takefocus=0)
                line.bind("<Button-1>", lambda e: self._forward_gridline_mouse(e, "<Button-1>"))
                line.bind("<Button-3>", lambda e: self._forward_gridline_mouse(e, "<Button-3>"))
                line.bind("<MouseWheel>", self._flag_overlay_wheel)
                self.table_gridline_widgets.append(line)

            for index, line in enumerate(self.table_gridline_widgets):
                if index < len(specs):
                    x, y, line_width, line_height = specs[index]
                    line.configure(background=border)
                    line.place(x=x, y=y, width=line_width, height=line_height)
                    line.tk.call("raise", line._w)
                else:
                    line.place_forget()
        except (tk.TclError, AttributeError) as exc:
            _raw_log("ui_event_failed", f"Table gridline redraw: {exc}")
            for line in self.table_gridline_widgets:
                try:
                    line.place_forget()
                except tk.TclError:
                    pass

    def _redraw_flag_column(self) -> None:
        self.flag_redraw_after_id = None
        if self.closing or self.is_in_tray:
            return
        try:
            if not self.tree.winfo_ismapped():
                self.flag_canvas.place_forget()
                return
            tree_width = max(1, self.tree.winfo_width())
            tree_height = max(1, self.tree.winfo_height())
            all_items = self.tree.get_children("")
            visible_boxes = []
            view = self.tree.yview()
            start = max(0, int(float(view[0]) * len(all_items)) - 2) if view and all_items else 0
            visible_guess = max(8, int(tree_height / 29) + 6)
            for item in all_items[start:start + visible_guess]:
                box = self.tree.bbox(item, "flag")
                if box:
                    visible_boxes.append((item, box))

            # IMPORTANT: Treeview.bbox() can return an x-coordinate that is
            # offset by the cell's internal padding/border on the first mapped
            # RTL layout.  Using that coordinate to place the overlay shifts
            # the entire Flag canvas over the adjacent Country column and
            # hides the shared Country/Flag separator.  Always get the actual
            # visible column span from identify_column(), which reports the
            # rendered viewport geometry for both RTL and LTR (including
            # horizontal scrolling).  Keep bbox() only for each row's y/height.
            flag_column_id = None
            flag_start = None
            for scan_x in range(tree_width):
                column_id = self.tree.identify_column(scan_x)
                if column_id and self._display_column_name(column_id) == "flag":
                    flag_column_id = column_id
                    flag_start = scan_x
                    break
            if flag_start is None or flag_column_id is None:
                self.flag_canvas.place_forget()
                return

            x = flag_start
            scan_x = flag_start + 1
            while scan_x < tree_width and self.tree.identify_column(scan_x) == flag_column_id:
                scan_x += 1
            width = max(1, scan_x - flag_start)

            self.flag_canvas.place(x=x, y=0, width=width, height=tree_height)
            self.flag_canvas.configure(bg=self.colors.get("plain", "#ffffff"))
            self.flag_canvas.delete("all")
            header_height = 25
            for cy in range(1, min(tree_height, 60)):
                if self.tree.identify_region(x + max(1, width // 2), cy) == "cell":
                    header_height = cy
                    break
            header_height = max(18, min(header_height, tree_height))
            border_color = self.colors.get("border", "#d4d8dd")
            # Inset the outline by half a pixel so all four edges are painted
            # inside the Canvas (the previous 0/width coordinates clipped the
            # outer stroke and made the Flag heading look borderless).
            self.flag_canvas.create_rectangle(
                0.5, 0.5, max(1.5, width - 0.5), max(1.5, header_height - 0.5),
                fill=self.colors.get("heading", "#e9edf2"),
                outline=border_color, width=1,
            )
            self.flag_canvas.create_text(
                width // 2, header_height // 2, text=self.t("col_flag"),
                fill=self.colors.get("fg", "#20252b"), font=("Segoe UI", 10, "bold"),
            )
            selected = set(self.tree.selection())
            for item, box in visible_boxes:
                _bx, y, cell_width, cell_height = box
                if y + cell_height < header_height or y > tree_height:
                    continue
                tags = self.tree.item(item, "tags")
                bg = (self.colors.get("select", "#cfe4ff") if item in selected else
                      self.colors.get("stripe", "#f1f3f5") if "stripe" in tags else
                      self.colors.get("plain", "#ffffff"))
                self.flag_canvas.create_rectangle(
                    0.5, y + 0.5, max(1.5, width - 0.5), max(y + 1.5, y + cell_height - 0.5),
                    fill=bg, outline=border_color, width=1,
                )
                host = self.iid_server.get(item, "")
                record = self.results.get(host, {})
                photo = self._country_photo(record.get("country"))
                if photo:
                    self.flag_canvas.create_image(width // 2, y + cell_height // 2, image=photo)
            # The Canvas must sit above the Treeview so the independently
            # rendered flags remain visible.  However, the table separators
            # are separate 1-pixel Frame widgets.  Re-raise those frames after
            # the Canvas: otherwise the full-height separator at the
            # Country/Flag boundary (and the horizontal row separators inside
            # the Flag column) is hidden wherever the Canvas has no matching
            # rectangle edge, especially below the last visible row.
            self.flag_canvas.tk.call("raise", self.flag_canvas._w)
            for line in self.table_gridline_widgets:
                try:
                    if line.winfo_ismapped():
                        line.tk.call("raise", line._w)
                except tk.TclError:
                    continue
        except (tk.TclError, AttributeError) as exc:
            _raw_log("flag_icon_failed", f"Flag column overlay: {exc}")
            try:
                self.flag_canvas.place_forget()
            except tk.TclError:
                pass

    def _flag_overlay_click(self, event):
        item = self.tree.identify_row(event.y)
        if item:
            self.tree.selection_set(item); self.tree.focus(item); self.context_iid = item
            self._schedule_flag_redraw()
        return "break"

    def _flag_overlay_menu(self, event):
        item = self.tree.identify_row(event.y)
        self.context_iid = item or None
        if item:
            self.tree.selection_set(item)
            self.menu_obj.entryconfigure(0, state="normal"); self.menu_obj.entryconfigure(1, state="normal")
        else:
            self.menu_obj.entryconfigure(0, state="disabled"); self.menu_obj.entryconfigure(1, state="disabled")
        try:
            self.menu_obj.tk_popup(event.x_root, event.y_root)
        finally:
            try: self.menu_obj.grab_release()
            except tk.TclError: pass
        return "break"

    def _flag_overlay_wheel(self, event):
        self.tree.yview_scroll(-1 if event.delta > 0 else 1, "units")
        return "break"

    def _country_is_allowed(self, country_data: dict | None, allowed_map: dict[str, bool] | None = None) -> bool:
        """Unknown/unresolved countries remain allowed; new countries default to allowed."""
        if not isinstance(country_data, dict):
            return True
        code = str(country_data.get("code", "")).strip().upper()
        if code != "MIL" and (len(code) != 2 or not code.isascii() or not code.isalpha()):
            return True
        mapping = allowed_map if allowed_map is not None else self.settings.get("country_allowed", {})
        return bool(mapping.get(code, True))

    def open_country_filter_dialog(self) -> None:
        if self.worker_running or self.remote_download_in_progress or self.sync_in_progress:
            self._message("info", self.t("country_filter_busy"))
            return
        if not self.servers:
            self._message("info", self.t("country_filter_import_first"))
            return
        if self.country_filter_dialog is not None:
            try:
                if self.country_filter_dialog.winfo_exists():
                    self.country_filter_dialog.deiconify()
                    self.country_filter_dialog.lift()
                    self.country_filter_dialog.focus_force()
                    return
            except tk.TclError:
                pass
            self.country_filter_dialog = None

        dialog = tk.Toplevel(self)
        self.country_filter_dialog = dialog
        self._bind_dialog_shortcuts(dialog)
        dialog.title(self.t("country_filter_title"))
        dialog.transient(self)
        dialog.resizable(True, True)
        left, top, right, bottom = self._get_monitor_work_area(self)
        work_w, work_h = max(1, right-left), max(1, bottom-top)
        dialog.minsize(min(680, work_w), min(500, work_h))

        body = ttk.Frame(dialog, padding=(14, 12))
        body.pack(fill="both", expand=True)
        align = "e" if self.language == "fa" else "w"
        justify = "right" if self.language == "fa" else "left"
        intro = ttk.Label(body, text=self.t("country_filter_intro"), anchor=align, justify=justify, wraplength=850)
        intro.pack(fill="x", pady=(0, 8))
        self.country_filter_status_label = ttk.Label(body, text="", anchor=align)
        self.country_filter_status_label.pack(fill="x", pady=(0, 8))

        list_frame = ttk.Frame(body)
        list_frame.pack(fill="both", expand=True)
        self.country_filter_canvas = tk.Canvas(
            list_frame, highlightthickness=0, bd=0,
            bg=self.colors.get("plain", "#ffffff"),
        )
        scrollbar = ttk.Scrollbar(list_frame, orient="vertical", command=self.country_filter_canvas.yview)
        self.country_filter_canvas.configure(yscrollcommand=scrollbar.set)
        if self.language == "fa":
            scrollbar.pack(side="left", fill="y")
            self.country_filter_canvas.pack(side="right", fill="both", expand=True)
        else:
            self.country_filter_canvas.pack(side="left", fill="both", expand=True)
            scrollbar.pack(side="right", fill="y")
        self.country_filter_content = ttk.Frame(self.country_filter_canvas)
        window_id = self.country_filter_canvas.create_window((0, 0), window=self.country_filter_content, anchor="nw")
        self.country_filter_content.bind(
            "<Configure>",
            lambda _event: self.country_filter_canvas.configure(scrollregion=self.country_filter_canvas.bbox("all"))
            if self.country_filter_canvas and self.country_filter_canvas.winfo_exists() else None,
        )
        self.country_filter_canvas.bind(
            "<Configure>",
            lambda event: self.country_filter_canvas.itemconfigure(window_id, width=event.width)
            if self.country_filter_canvas and self.country_filter_canvas.winfo_exists() else None,
        )
        self.country_filter_canvas.bind("<MouseWheel>", lambda event: self.country_filter_canvas.yview_scroll(-1 if event.delta > 0 else 1, "units"))

        actions = ttk.Frame(body)
        actions.pack(fill="x", pady=(10, 0))
        save_btn = ttk.Button(actions, text=self.t("country_filter_save"), command=self._save_country_filter)
        close_btn = ttk.Button(actions, text=self.t("country_filter_close"), command=self._close_country_filter_dialog)
        self.country_filter_save_button = save_btn
        if self.language == "fa":
            close_btn.pack(side="left", padx=(0, 5))
            save_btn.pack(side="left")
        else:
            save_btn.pack(side="right", padx=(5, 0))
            close_btn.pack(side="right")
        save_btn.configure(state="disabled")
        dialog.protocol("WM_DELETE_WINDOW", self._close_country_filter_dialog)
        self.country_filter_vars = {}
        self.country_filter_photos = {}
        self.country_filter_switches = {}
        self.country_filter_status_label.configure(text=self.t("country_filter_loading", done=0, total=len(self.servers)))

        # Place a useful initial size without stretching the dialog past the taskbar work area.
        width, height = min(920, int(work_w * 0.82)), min(700, int(work_h * 0.84))
        dialog.geometry(f"{width}x{height}+{left + max(0,(work_w-width)//2)}+{top + max(0,(work_h-height)//2)}")
        dialog.grab_set()
        dialog.lift()
        dialog.focus_force()
        self.apply_theme(save=False)
        self._start_country_catalog_discovery()

    def _start_country_catalog_discovery(self) -> None:
        if self.country_catalog_in_progress:
            return
        self.country_catalog_in_progress = True
        hosts = list(dict.fromkeys(self.servers))

        def worker() -> None:
            catalog: dict[str, dict[str, str]] = {}
            completed = 0
            lock = threading.Lock()
            index = 0

            def lookup_worker() -> None:
                nonlocal index, completed
                while not self.closing:
                    with lock:
                        if index >= len(hosts):
                            return
                        host = hosts[index]
                        index += 1
                    data = military_country() if is_military_host(host) else resolve_country(host)
                    code = str(data.get("code", "")).strip().upper() if isinstance(data, dict) else ""
                    with lock:
                        self.country_by_host[host] = data.copy() if isinstance(data, dict) else unknown_country()
                        if code == "MIL" or (len(code) == 2 and code.isascii() and code.isalpha()):
                            catalog[code] = data.copy()
                        completed += 1
                        done_now = completed
                    if done_now == len(hosts) or done_now % 5 == 0:
                        self._post_event(("country_catalog_progress", done_now, len(hosts)))

            workers = [threading.Thread(target=lookup_worker, name=f"country-lookup-{i+1}", daemon=True) for i in range(min(20, max(1, len(hosts))))]
            for thread in workers:
                thread.start()
            for thread in workers:
                thread.join()
            if not self.closing:
                self._post_event(("country_catalog_ready", catalog))

        self._start_background_thread(worker, name="country-catalog-discovery")
        self._ensure_polling()

    def _country_catalog_progress(self, done: int, total: int) -> None:
        if self.country_filter_status_label is not None:
            try:
                self.country_filter_status_label.configure(text=self.t("country_filter_loading", done=done, total=total))
            except tk.TclError:
                pass

    def _build_country_filter_rows(self, catalog: dict[str, dict[str, str]]) -> None:
        if self.country_filter_dialog is None or self.country_filter_content is None:
            return
        try:
            if not self.country_filter_dialog.winfo_exists():
                return
        except tk.TclError:
            return
        for child in self.country_filter_content.winfo_children():
            child.destroy()
        self.country_filter_vars.clear()
        self.country_filter_photos.clear()
        self.country_filter_switches.clear()

        entries = list(catalog.items())
        entries.sort(key=lambda pair: ((pair[1].get(self.language) or pair[1].get("en") or pair[0]).casefold(), pair[0]))
        self.country_catalog_by_code = {code: data.copy() for code, data in entries}
        columns = 3
        for index, (code, data) in enumerate(entries):
            row_index = index // columns
            logical_col = index % columns
            col = (columns - 1 - logical_col) if self.language == "fa" else logical_col
            tile = ttk.Frame(self.country_filter_content, padding=(8, 7), relief="solid")
            tile.grid(row=row_index, column=col, sticky="ew", padx=5, pady=4)
            name = data.get(self.language) or data.get("en") or code
            allowed = bool(self.settings.get("country_allowed", {}).get(code, True))
            variable = tk.BooleanVar(master=self, value=allowed)
            self.country_filter_vars[code] = variable
            flag_image = None
            try:
                bitmap = render_country_flag(code, 30, 20)
                if bitmap is not None:
                    flag_image = ImageTk.PhotoImage(bitmap, master=self.country_filter_dialog)
                    self.country_filter_photos[code] = flag_image
            except Exception as exc:
                _raw_log("flag_icon_failed", f"Country filter {code}: {exc}")
            flag = ttk.Label(tile, image=flag_image) if flag_image is not None else ttk.Label(tile, text=code)
            country_name = ttk.Label(tile, text=name, anchor="e" if self.language == "fa" else "w")
            switch = tk.Canvas(tile, width=48, height=25, highlightthickness=0, bd=0,
                               bg=self.colors.get("plain", "#ffffff"), cursor="hand2")
            state_label = ttk.Label(tile, text="", width=8, anchor="center")

            def redraw_switch(c=code, canvas=switch, state=state_label, var=variable):
                try:
                    if not canvas.winfo_exists():
                        return
                    canvas.delete("all")
                    is_allowed = bool(var.get())
                    color = "#239b56" if is_allowed else "#cf3e45"
                    canvas.create_rectangle(11, 2, 37, 23, fill=color, outline=color)
                    canvas.create_oval(2, 2, 24, 23, fill=color, outline=color)
                    canvas.create_oval(24, 2, 46, 23, fill=color, outline=color)
                    knob_x = 25 if is_allowed else 3
                    canvas.create_oval(knob_x, 3, knob_x + 19, 22, fill="#ffffff", outline="#e7e7e7")
                    state.configure(
                        text=self.t("country_filter_allowed" if is_allowed else "country_filter_blocked"),
                        foreground=("#239b56" if is_allowed else "#cf3e45"),
                    )
                except tk.TclError:
                    return

            def toggle(_event=None, var=variable, redraw=redraw_switch):
                var.set(not bool(var.get()))
                redraw()
                return "break"

            switch.bind("<Button-1>", toggle)
            state_label.bind("<Button-1>", toggle)
            if self.language == "fa":
                switch.pack(side="left", padx=(5, 2))
                state_label.pack(side="left", padx=(0, 4))
                country_name.pack(side="right", fill="x", expand=True, padx=4)
                flag.pack(side="right", padx=(4, 2))
            else:
                flag.pack(side="left", padx=(2, 4))
                country_name.pack(side="left", fill="x", expand=True, padx=4)
                state_label.pack(side="right", padx=(4, 2))
                switch.pack(side="right", padx=(2, 5))
            redraw_switch()
        for column in range(columns):
            self.country_filter_content.columnconfigure(column, weight=1, uniform="country_filter")

        count = len(entries)
        if self.country_filter_status_label is not None:
            self.country_filter_status_label.configure(
                text=self.t("country_filter_ready", count=count) if count else self.t("country_filter_empty")
            )
        if self.country_filter_save_button is not None:
            self.country_filter_save_button.configure(state="normal")

    def _save_country_filter(self) -> None:
        if self.country_filter_dialog is None:
            return
        new_mapping = {code: bool(variable.get()) for code, variable in self.country_filter_vars.items()}
        # Preserve saved choices for countries not present in the current import.
        for code, allowed in self.settings.get("country_allowed", {}).items():
            new_mapping.setdefault(code, bool(allowed))
        updated = dict(self.settings)
        updated["country_allowed"] = new_mapping
        if not save_settings(updated):
            self._message("error", self.err("settings_write_failed"), "settings_title")
            return
        self.settings = updated
        self._close_country_filter_dialog()
        self.apply_filters()
        self._recalculate_country_filtered_stats()

    def _recalculate_country_filtered_stats(self) -> None:
        """Keep counters consistent when a saved country switch hides old rows."""
        allowed_total = 0
        for host in self.servers:
            data = self.country_by_host.get(host)
            if data is None:
                data = self.results.get(host, {}).get("country")
            if data is None:
                data = _COUNTRY_HOST_CACHE.get(host.casefold())
            if self._country_is_allowed(data):
                allowed_total += 1
        visible_records = [
            record for host, record in self.results.items()
            if self._country_is_allowed(record.get("country") or self.country_by_host.get(host))
        ]
        self.total = allowed_total if self.servers else len(visible_records)
        self.done = len(visible_records)
        self.good = sum(1 for record in visible_records if record.get("ok"))
        self.bad = self.done - self.good
        self.bar["value"] = (self.done / self.total * 100) if self.total else (100 if self.servers else 0)
        self.stats_update()

    def _close_country_filter_dialog(self) -> None:
        dialog = self.country_filter_dialog
        self.country_filter_dialog = None
        self.country_filter_vars.clear()
        self.country_filter_photos.clear()
        self.country_filter_switches.clear()
        self.country_filter_canvas = None
        self.country_filter_content = None
        self.country_filter_status_label = None
        self.country_filter_save_button = None
        if dialog is not None:
            try:
                dialog.grab_release()
                dialog.destroy()
            except tk.TclError:
                pass

    def open_settings(self) -> None:
        if self.settings_dialog is not None:
            try:
                if self.settings_dialog.winfo_exists():
                    self.settings_dialog.deiconify()
                    self.settings_dialog.lift()
                    self.settings_dialog.focus_force()
                    return
            except tk.TclError:
                pass
            self.settings_dialog = None

        dialog = tk.Toplevel(self)
        self.settings_dialog = dialog
        self._bind_dialog_shortcuts(dialog)
        self._set_window_icon(dialog)
        dialog.title(self.t("settings_title"))
        dialog.transient(self)
        dialog.resizable(False, False)
        body = ttk.Frame(dialog, padding=(14, 12))
        body.pack(fill="both", expand=True)
        self.settings_dialog_vars = {
            "language": tk.StringVar(value=self.language),
            "theme": tk.StringVar(value=self.theme_mode),
            "concurrency": tk.StringVar(value=str(self.settings.get("concurrency", 20))),
            "internet_concurrency": tk.StringVar(value=str(self.settings.get("internet_concurrency", 20))),
            "main_window_percent": tk.StringVar(value=str(self.settings.get("main_window_percent", 75))),
            "internet_window_percent": tk.StringVar(value=str(self.settings.get("internet_window_percent", 80))),
        }
        self.settings_dialog_widgets = {}
        tooltip_keys = {
            "concurrency": "concurrency_hint",
            "internet_concurrency": "internet_concurrency_hint",
            "main_window_percent": "main_window_percent_hint",
            "internet_window_percent": "internet_window_percent_hint",
        }

        for key in ("language", "theme", "concurrency", "internet_concurrency", "main_window_percent", "internet_window_percent"):
            row = ttk.Frame(body)
            row.pack(fill="x", pady=3)
            label = ttk.Label(row, text="", anchor="e" if self.language == "fa" else "w", width=31)
            combo = ttk.Combobox(row, state="readonly", width=17)
            if self.language == "fa":
                label.pack(side="right", padx=(6, 4))
                combo.pack(side="left", fill="x", expand=True)
            else:
                label.pack(side="left", padx=(4, 6))
                combo.pack(side="right", fill="x", expand=True)
            combo.configure(textvariable=self.settings_dialog_vars[key])
            self.settings_dialog_widgets[key + "_label"] = label
            self.settings_dialog_widgets[key + "_combo"] = combo
            hint_key = tooltip_keys.get(key)
            if hint_key:
                self._attach_tooltip(label, lambda k=hint_key: self.t(k))
                self._attach_tooltip(combo, lambda k=hint_key: self.t(k))

        actions = ttk.Frame(body)
        actions.pack(fill="x", pady=(10, 0))
        save_btn = ttk.Button(actions, text="", command=self._apply_settings_dialog)
        reset_btn = ttk.Button(actions, text="", command=self.reset_settings)
        close_btn = ttk.Button(actions, text="", command=self._close_settings_dialog)
        save_btn.pack(side="right", padx=3)
        reset_btn.pack(side="right", padx=3)
        close_btn.pack(side="left", padx=3)
        self.settings_dialog_widgets.update({"save": save_btn, "reset": reset_btn, "close": close_btn})
        dialog.protocol("WM_DELETE_WINDOW", self._close_settings_dialog)
        self._refresh_settings_dialog_labels()
        self.center_dialog(dialog, 520, 360)
        dialog.grab_set()
        dialog.focus_force()
        self.apply_theme(save=False)

    def _attach_tooltip(self, widget, text_provider) -> None:
        """Attach a small non-intrusive tooltip to a settings control."""
        state = {"after_id": None, "window": None}

        def hide(_event=None):
            after_id = state.get("after_id")
            if after_id:
                try:
                    widget.after_cancel(after_id)
                except tk.TclError:
                    pass
                state["after_id"] = None
            tooltip = state.get("window")
            if tooltip is not None:
                try:
                    tooltip.destroy()
                except tk.TclError:
                    pass
                state["window"] = None

        def show():
            state["after_id"] = None
            try:
                if not widget.winfo_exists() or state.get("window") is not None:
                    return
                tooltip = tk.Toplevel(widget)
                tooltip.withdraw()
                tooltip.overrideredirect(True)
                try:
                    tooltip.attributes("-topmost", True)
                except tk.TclError:
                    pass
                label = tk.Label(
                    tooltip, text=text_provider(), justify="right" if self.language == "fa" else "left",
                    anchor="e" if self.language == "fa" else "w", wraplength=340,
                    padx=9, pady=6, background="#fff8dc", foreground="#282828",
                    relief="solid", borderwidth=1, font=("Segoe UI", 9),
                )
                label.pack()
                tooltip.update_idletasks()
                x = widget.winfo_rootx() + 8
                y = widget.winfo_rooty() + widget.winfo_height() + 5
                tooltip.geometry(f"+{max(0, x)}+{max(0, y)}")
                tooltip.deiconify()
                state["window"] = tooltip
            except (tk.TclError, RuntimeError):
                state["window"] = None

        def schedule(_event=None):
            hide()
            try:
                state["after_id"] = widget.after(550, show)
            except tk.TclError:
                state["after_id"] = None

        widget.bind("<Enter>", schedule, add="+")
        widget.bind("<Leave>", hide, add="+")
        widget.bind("<ButtonPress>", hide, add="+")

    def _close_settings_dialog(self) -> None:
        if self.settings_dialog is not None:
            try:
                self.settings_dialog.grab_release()
                self.settings_dialog.destroy()
            except tk.TclError:
                pass
        self.settings_dialog = None
        self.settings_dialog_widgets.clear()
        self.settings_display_maps.clear()

    def _refresh_settings_dialog_labels(self) -> None:
        dialog = self.settings_dialog
        if dialog is None:
            return
        try:
            if not dialog.winfo_exists():
                self.settings_dialog = None
                return
            current_lang_code = self.settings_display_maps.get("language", {}).get(
                self.settings_dialog_vars["language"].get(), self.language
            )
            current_theme_code = self.settings_display_maps.get("theme", {}).get(
                self.settings_dialog_vars["theme"].get(), self.theme_mode
            )
            language_map = {
                self.t("language_fa"): "fa",
                self.t("language_en"): "en",
            }
            theme_map = {
                self.t("theme_system"): "system",
                self.t("theme_light"): "light",
                self.t("theme_dark"): "dark",
            }
            self.settings_display_maps = {"language": language_map, "theme": theme_map}
            self.settings_dialog_widgets["language_label"].configure(text=self.t("setting_language"))
            self.settings_dialog_widgets["theme_label"].configure(text=self.t("setting_theme"))
            self.settings_dialog_widgets["concurrency_label"].configure(text=self.t("setting_concurrency"))
            self.settings_dialog_widgets["internet_concurrency_label"].configure(text=self.t("setting_internet_concurrency"))
            self.settings_dialog_widgets["main_window_percent_label"].configure(text=self.t("setting_main_window_percent"))
            self.settings_dialog_widgets["internet_window_percent_label"].configure(text=self.t("setting_internet_window_percent"))
            field_label_side = "right" if self.language == "fa" else "left"
            field_combo_side = "left" if self.language == "fa" else "right"
            for setting_key in ("language", "theme", "concurrency", "internet_concurrency", "main_window_percent", "internet_window_percent"):
                label_widget = self.settings_dialog_widgets[setting_key + "_label"]
                combo_widget = self.settings_dialog_widgets[setting_key + "_combo"]
                self._set_pack_side(label_widget, field_label_side)
                self._set_pack_side(combo_widget, field_combo_side)
                label_widget.configure(anchor="e" if self.language == "fa" else "w")
                combo_widget.configure(justify="right" if self.language == "fa" else "left")
            self.settings_dialog_widgets["language_combo"].configure(values=tuple(language_map.keys()))
            self.settings_dialog_widgets["theme_combo"].configure(values=tuple(theme_map.keys()))
            self.settings_dialog_widgets["concurrency_combo"].configure(values=tuple(str(n) for n in range(1, 21)))
            self.settings_dialog_widgets["internet_concurrency_combo"].configure(values=tuple(str(n) for n in range(1, 21)))
            percentage_values = tuple(str(n) for n in range(50, 101))
            self.settings_dialog_widgets["main_window_percent_combo"].configure(values=percentage_values)
            self.settings_dialog_widgets["internet_window_percent_combo"].configure(values=percentage_values)
            self.settings_dialog_widgets["save"].configure(text=self.t("settings_save"))
            self.settings_dialog_widgets["reset"].configure(text=self.t("reset_settings"))
            self.settings_dialog_widgets["close"].configure(text=self.t("settings_cancel"))
            self.settings_dialog_vars["language"].set(next((name for name, code in language_map.items() if code == current_lang_code), language_map[self.t("language_fa") if self.language == "fa" else self.t("language_en")]))
            self.settings_dialog_vars["theme"].set(next((name for name, code in theme_map.items() if code == current_theme_code), theme_map[self.t("theme_" + self.theme_mode)]))
            self.settings_dialog_vars["concurrency"].set(str(self.settings.get("concurrency", 20)))
            self.settings_dialog_vars["internet_concurrency"].set(str(self.settings.get("internet_concurrency", 20)))
            self.settings_dialog_vars["main_window_percent"].set(str(self.settings.get("main_window_percent", 75)))
            self.settings_dialog_vars["internet_window_percent"].set(str(self.settings.get("internet_window_percent", 80)))
            self._set_pack_side(self.settings_dialog_widgets["save"], "right" if self.language == "fa" else "left")
            self._set_pack_side(self.settings_dialog_widgets["reset"], "right" if self.language == "fa" else "left")
            self._set_pack_side(self.settings_dialog_widgets["close"], "left" if self.language == "fa" else "right")
            align = "e" if self.language == "fa" else "w"
            justify = "right" if self.language == "fa" else "left"
            self._set_direction_recursive(dialog, align, justify)
        except (tk.TclError, KeyError, AttributeError):
            pass

    def _apply_settings_dialog(self) -> None:
        try:
            language_display = self.settings_dialog_vars["language"].get()
            theme_display = self.settings_dialog_vars["theme"].get()
            language = self.settings_display_maps["language"].get(language_display)
            theme = self.settings_display_maps["theme"].get(theme_display)
            concurrency = int(self.settings_dialog_vars["concurrency"].get())
            internet_concurrency = int(self.settings_dialog_vars["internet_concurrency"].get())
            main_window_percent = int(self.settings_dialog_vars["main_window_percent"].get())
            internet_window_percent = int(self.settings_dialog_vars["internet_window_percent"].get())
            if language not in ("fa", "en") or theme not in ("system", "light", "dark"):
                raise ValueError("Invalid language or appearance selection")
            if not 1 <= concurrency <= 20 or not 1 <= internet_concurrency <= 20:
                raise ValueError("Concurrency settings must be between 1 and 20")
            if not 50 <= main_window_percent <= 100 or not 50 <= internet_window_percent <= 100:
                raise ValueError("Window size percentages must be between 50 and 100")
        except Exception as exc:
            _raw_log("settings_read_failed", str(exc))
            self._message("error", self.err("settings_read_failed", detail=str(exc)))
            return
        self.language = language
        self.theme_mode = theme
        self.settings["concurrency"] = concurrency
        self.settings["internet_concurrency"] = internet_concurrency
        self.settings["main_window_percent"] = main_window_percent
        self.settings["internet_window_percent"] = internet_window_percent
        self._apply_main_window_size(center=True)
        self._save_preferences()
        if self.network_dialog is not None:
            try:
                if self.network_dialog.winfo_exists() and self.network_dialog.state() != "zoomed":
                    self._resize_network_dialog_to_setting()
            except tk.TclError:
                pass
        self.apply_theme(save=False)
        self.apply_language()
        self.update_guidance(self.guide_target)
        self._message("info", self.t("settings_saved"), "settings_title")
        self._refresh_tray_menu()

    def reset_settings(self) -> None:
        """Reset every preference only after all auto-sync OS hooks are removed."""
        if self.reset_cleanup_pending:
            return
        if not self._ask_yes_no(self.t("reset_confirm")):
            return
        if os.name != "nt":
            self._complete_settings_reset()
            return

        errors = []
        try:
            set_auto_sync_startup(False)
        except Exception as exc:
            errors.append(f"Startup registry: {exc}")
        try:
            deleted, detail = delete_auto_sync_scheduled_task()
            if not deleted:
                errors.append(f"Task Scheduler: {detail}")
        except Exception as exc:
            errors.append(f"Task Scheduler: {exc}")

        if not errors:
            self._complete_settings_reset()
            return
        self._begin_reset_cleanup_elevated("; ".join(errors))

    def _begin_reset_cleanup_elevated(self, previous_error: str) -> None:
        marker = os.path.join(tempfile.gettempdir(), f"tst_reset_{os.getpid()}_{time.time_ns()}.status")
        script_path = marker + ".ps1"
        task_name = self._ps_quote(AUTO_SYNC_TASK_NAME)
        startup_name = self._ps_quote(AUTO_SYNC_STARTUP_VALUE)
        marker_q = self._ps_quote(marker)
        script = f"""$ErrorActionPreference = 'Stop'
try {{
  $scheduled = Get-ScheduledTask -TaskName {task_name} -ErrorAction SilentlyContinue
  if ($null -ne $scheduled) {{
    Unregister-ScheduledTask -InputObject $scheduled -Confirm:$false -ErrorAction Stop
  }}
  $runKey = 'HKCU:\\Software\\Microsoft\\Windows\\CurrentVersion\\Run'
  Remove-ItemProperty -Path $runKey -Name {startup_name} -ErrorAction SilentlyContinue
  Set-Content -LiteralPath {marker_q} -Value 'OK' -Encoding UTF8
}} catch {{
  Set-Content -LiteralPath {marker_q} -Value ('ERROR:' + $_.Exception.Message) -Encoding UTF8
  exit 1
}}
"""
        try:
            with open(script_path, "w", encoding="utf-8-sig") as file:
                file.write(script)
            powershell = os.path.join(os.environ.get("SystemRoot", r"C:\Windows"), "System32", "WindowsPowerShell", "v1.0", "powershell.exe")
            if not os.path.isfile(powershell):
                powershell = "powershell.exe"
            startup_info = subprocess.STARTUPINFO() if hasattr(subprocess, "STARTUPINFO") else None
            if startup_info is not None:
                startup_info.dwFlags |= getattr(subprocess, "STARTF_USESHOWWINDOW", 0)
                startup_info.wShowWindow = 0
            if admin():
                process = subprocess.Popen(
                    [powershell, "-NoProfile", "-ExecutionPolicy", "Bypass", "-File", script_path],
                    stdin=subprocess.DEVNULL, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL,
                    startupinfo=startup_info, creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0),
                )
                with _ACTIVE_PROCESSES_LOCK:
                    _ACTIVE_PROCESSES.add(process)
            else:
                import ctypes
                launch_code = int(ctypes.windll.shell32.ShellExecuteW(
                    None, "runas", powershell,
                    subprocess.list2cmdline(["-NoProfile", "-ExecutionPolicy", "Bypass", "-File", script_path]),
                    None, 0,
                ))
                if launch_code <= 32:
                    raise OSError(f"UAC elevation request failed (ShellExecute={launch_code}); {previous_error}")
                process = None
            self.reset_cleanup_pending = {
                "marker": marker, "script": script_path, "process": process,
                "started": time.monotonic(), "previous_error": previous_error,
            }
            if "reset" in self.settings_dialog_widgets:
                self.settings_dialog_widgets["reset"].configure(state="disabled")
            self._message("info", self.t("reset_cleanup_wait"), "settings_title")
            self.after(250, self._poll_reset_cleanup)
        except Exception as exc:
            for path in (marker, script_path):
                try:
                    if os.path.exists(path): os.remove(path)
                except OSError: pass
            if self.settings.get("auto_sync_enabled", False):
                try: set_auto_sync_startup(True)
                except Exception as rollback_exc: _raw_log("app_unexpected", f"Startup entry rollback after reset cancellation failed: {rollback_exc}")
            self._message("error", self.t("reset_cleanup_failed", detail=str(exc)), "settings_title")
            if "reset" in self.settings_dialog_widgets:
                self.settings_dialog_widgets["reset"].configure(state="normal")

    def _poll_reset_cleanup(self) -> None:
        pending = self.reset_cleanup_pending
        if not pending or self.closing:
            return
        marker = pending["marker"]
        content = None
        if os.path.isfile(marker):
            try: content = open(marker, "r", encoding="utf-8-sig").read().strip()
            except OSError as exc: content = "ERROR:" + str(exc)
        else:
            process = pending.get("process")
            if process is not None and process.poll() is not None:
                content = f"ERROR:Elevated PowerShell exited with code {process.returncode}"
            elif time.monotonic() - pending["started"] > 90:
                content = "ERROR:Elevated cleanup timed out"
        if content is None:
            self.after(250, self._poll_reset_cleanup)
            return
        for path in (pending.get("marker"), pending.get("script")):
            try:
                if path and os.path.exists(path): os.remove(path)
            except OSError: pass
        process = pending.get("process")
        if process is not None:
            with _ACTIVE_PROCESSES_LOCK: _ACTIVE_PROCESSES.discard(process)
            try:
                if process.poll() is None: process.terminate()
            except Exception: pass
        self.reset_cleanup_pending = None
        if content.startswith("OK"):
            self._complete_settings_reset()
        else:
            if self.settings.get("auto_sync_enabled", False):
                try: set_auto_sync_startup(True)
                except Exception as rollback_exc: _raw_log("app_unexpected", f"Startup entry rollback after reset failure failed: {rollback_exc}")
            self._message("error", self.t("reset_cleanup_failed", detail=content.removeprefix("ERROR:")), "settings_title")
            if "reset" in self.settings_dialog_widgets:
                self.settings_dialog_widgets["reset"].configure(state="normal")

    def _complete_settings_reset(self) -> None:
        for path in (SETTINGS_PATH, SETTINGS_PATH + ".tmp"):
            try:
                if os.path.exists(path): os.remove(path)
            except OSError as exc:
                _raw_log("settings_write_failed", f"Reset: {exc}")
                self._message("error", self.err("settings_write_failed", detail=str(exc)))
                return
        try:
            if os.path.isfile(AUTO_SYNC_RESULT_PATH): os.remove(AUTO_SYNC_RESULT_PATH)
        except OSError as exc:
            _raw_log("app_unexpected", f"Automatic-sync result cleanup during reset failed: {exc}")
        detected_language = detect_system_language()
        work_area = self._get_monitor_work_area(self)
        left, top, right, bottom = work_area
        default_start_date, default_start_time = _default_auto_sync_start_values()
        self.settings = {
            "language": detected_language, "theme": "system", "concurrency": 20,
            "internet_concurrency": 20, "main_window_percent": 75, "internet_window_percent": 80,
            "monitor_work_area_x": left, "monitor_work_area_y": top,
            "monitor_work_area_width": max(1, right-left), "monitor_work_area_height": max(1, bottom-top),
            "remote_source": "builtin", "custom_server_url": "", "auto_update": True,
            "show_gridlines": True, "auto_sync_enabled": False,
            "auto_sync_minutes": 0, "auto_sync_hours": 0, "auto_sync_days": 1,
            "auto_sync_frequency": "daily", "auto_sync_trigger_mode": "schedule",
            "auto_sync_start_date": default_start_date, "auto_sync_start_time": default_start_time,
            "auto_sync_weekdays": ["Monday"], "auto_sync_month": 1, "auto_sync_month_day": 1,
            "auto_sync_month_calendar": ("jalali" if detected_language == "fa" else "gregorian"),
            "auto_sync_days_interval": 1, "auto_sync_weeks_interval": 1,
            "auto_sync_expiry_date": "", "auto_sync_repeat_count": 0, "auto_sync_run_count": 0,
            "auto_sync_last_notice_id": "", "country_allowed": {}, "update_last_notified_version": "", "settings_version": 6,
        }
        self.auto_sync_last_result_id = ""
        if self.auto_sync_watch_after_id is not None:
            try: self.after_cancel(self.auto_sync_watch_after_id)
            except tk.TclError: pass
            self.auto_sync_watch_after_id = None
        if self.auto_sync_dialog is not None:
            self._close_auto_sync_dialog()
        self.auto_update_var.set(True)
        self.last_notified_update_version = ""
        self._schedule_update_check(1500)
        self.gridlines_var.set(True)
        self._schedule_table_gridlines()
        self.language = detected_language
        self.theme_mode = "system"
        self.settings_display_maps = {}
        if "language" in self.settings_dialog_vars:
            self.settings_dialog_vars["language"].set(self.t("language_fa"))
        if "theme" in self.settings_dialog_vars:
            self.settings_dialog_vars["theme"].set(self.t("theme_system"))
        if "concurrency" in self.settings_dialog_vars:
            self.settings_dialog_vars["concurrency"].set("20")
        if "internet_concurrency" in self.settings_dialog_vars:
            self.settings_dialog_vars["internet_concurrency"].set("20")
        if "main_window_percent" in self.settings_dialog_vars:
            self.settings_dialog_vars["main_window_percent"].set("75")
        if "internet_window_percent" in self.settings_dialog_vars:
            self.settings_dialog_vars["internet_window_percent"].set("80")
        self._apply_main_window_size(center=True)
        self._save_preferences()
        self.apply_theme(save=False)
        self.apply_language()
        self.update_guidance(self.guide_target)
        self._refresh_settings_dialog_labels()
        self._refresh_auto_sync_status()
        self._refresh_tray_menu()
        if "reset" in self.settings_dialog_widgets:
            self.settings_dialog_widgets["reset"].configure(state="normal")
        self._message("info", self.t("reset_done"), "settings_title")

    def _auto_sync_interval_text(self) -> str:
        mode = self.settings.get("auto_sync_trigger_mode", "schedule")
        start_iso = str(self.settings.get("auto_sync_start_date", "") or "")
        try: start = f"{self._auto_sync_format_date(dt.date.fromisoformat(start_iso))} {self.settings.get('auto_sync_start_time', '')}".strip()
        except ValueError: start = f"{start_iso} {self.settings.get('auto_sync_start_time', '')}".strip()
        if mode == "schedule":
            frequency = self.settings.get("auto_sync_frequency", "daily")
            mode_text = self.t("auto_sync_" + frequency)
            if frequency == "daily":
                interval = max(1, int(self.settings.get("auto_sync_days_interval", 1)))
                if interval > 1:
                    mode_text += f" | {self.t('auto_sync_recur_every')} {interval} {self.t('auto_sync_days_unit')}"
            elif frequency == "weekly":
                interval = max(1, int(self.settings.get("auto_sync_weeks_interval", 1)))
                if interval > 1:
                    mode_text += f" | {self.t('auto_sync_recur_every')} {interval} {self.t('auto_sync_weeks_unit')}"
        else:
            mode_text = self.t({"boot": "auto_sync_trigger_boot", "logon": "auto_sync_trigger_logon", "idle": "auto_sync_trigger_idle"}.get(mode, "auto_sync_trigger_schedule"))
        if mode == "schedule" and self.settings.get("auto_sync_frequency", "daily") == "monthly":
            try:
                display_month, display_day = self._auto_sync_display_month_day(
                    int(self.settings.get("auto_sync_month", 1)),
                    int(self.settings.get("auto_sync_month_day", 1)),
                    self.settings.get("auto_sync_month_calendar", "gregorian"),
                    str(self.settings.get("auto_sync_start_date", _default_auto_sync_start_values()[0])),
                )
                month_name = self._auto_sync_month_names()[display_month - 1]
                mode_text += f" | {display_day} {month_name}"
            except (ValueError, TypeError, IndexError):
                pass
        expiry = self.settings.get("auto_sync_expiry_date", "")
        count = int(self.settings.get("auto_sync_repeat_count", 0) or 0)
        suffix = ""
        if expiry:
            try: expiry = self._auto_sync_format_date(dt.date.fromisoformat(expiry))
            except ValueError: pass
            suffix += f" | {self.t('auto_sync_expiry')}: {expiry}"
        if count:
            suffix += f" | {self.t('auto_sync_repeat_count')}: {count}"
        return self.t("auto_sync_schedule_summary", mode=mode_text, start=start) + suffix

    def _auto_sync_tray_label(self) -> str:
        key = "auto_sync_tray_on" if self.settings.get("auto_sync_enabled", False) else "auto_sync_tray_off"
        return self.t(key, interval=self._auto_sync_interval_text())

    def _refresh_auto_sync_status(self) -> None:
        if not hasattr(self, "auto_sync_status_lbl"):
            return
        enabled = bool(self.settings.get("auto_sync_enabled", False))
        key = "auto_sync_status_on" if enabled else "auto_sync_status_off"
        color = self.colors.get("green", "#16803c") if enabled else ("#888888" if self.applied_theme != "dark" else "#a4a4a4")
        try:
            self.auto_sync_status_lbl.configure(text=self.t(key, interval=self._auto_sync_interval_text()), foreground=color)
        except tk.TclError:
            pass

    def _auto_sync_calendar_kind(self) -> str:
        return "jalali" if self.language == "fa" else "gregorian"

    def _auto_sync_format_date(self, value: dt.date) -> str:
        if self.language == "fa":
            jy, jm, jd = _gregorian_date_to_jalali(value)
            return _calendar_persian_digits(f"{jy:04d}/{jm:02d}/{jd:02d}")
        return value.isoformat()

    def _auto_sync_parse_date(self, text: str) -> dt.date:
        raw = _calendar_ascii_digits(str(text).strip()).replace(".", "/")
        parts = re.split(r"[-/]", raw)
        if len(parts) != 3 or not all(part.isdigit() for part in parts):
            raise ValueError("date format")
        year, month, day = (int(part) for part in parts)
        if self.language == "fa":
            return _jalali_date_to_gregorian(year, month, day)
        return dt.date(year, month, day)

    def _auto_sync_display_month_day(self, month: int, day: int, calendar_kind: str, anchor_iso: str) -> tuple[int, int]:
        """Render a stored month/day in the active UI calendar without changing its meaning."""
        display_kind = self._auto_sync_calendar_kind()
        if calendar_kind == display_kind:
            return int(month), int(day)
        anchor = dt.date.fromisoformat(anchor_iso)
        if calendar_kind == "jalali" and display_kind == "gregorian":
            anchor_jy = _gregorian_date_to_jalali(anchor)[0]
            for jy in range(anchor_jy, anchor_jy + 5):
                try:
                    target = _jalali_date_to_gregorian(jy, int(month), int(day))
                    return target.month, target.day
                except ValueError:
                    continue
        elif calendar_kind == "gregorian" and display_kind == "jalali":
            for gy in range(anchor.year, anchor.year + 5):
                try:
                    target = dt.date(gy, int(month), int(day))
                    _jy, jm, jd = _gregorian_date_to_jalali(target)
                    return jm, jd
                except ValueError:
                    continue
        raise ValueError("Could not map the selected monthly date into the active calendar.")

    def _auto_sync_month_names(self) -> tuple[str, ...]:
        return JALALI_MONTH_NAMES if self.language == "fa" else GREGORIAN_MONTH_NAMES

    def _auto_sync_month_day_changed(self, _event=None) -> None:
        if getattr(self, "auto_sync_calendar_updating", False) or not self.auto_sync_dialog_vars:
            return
        kind = self._auto_sync_calendar_kind()
        self.auto_sync_dialog_vars["month_calendar"].set(kind)
        self.auto_sync_dialog_vars["month_native"].set(self.auto_sync_dialog_vars["month"].get())
        self.auto_sync_dialog_vars["month_day_native"].set(self.auto_sync_dialog_vars["month_day"].get())
        self._auto_sync_dialog_mark_dirty()

    def _auto_sync_month_selected(self, _event=None) -> None:
        if getattr(self, "auto_sync_calendar_updating", False):
            return
        combo = self.auto_sync_dialog_widgets.get("month")
        if combo is None:
            return
        index = combo.current()
        if index >= 0:
            self.auto_sync_dialog_vars["month"].set(str(index + 1))
            self._auto_sync_month_day_changed()

    def _auto_sync_start_date_changed(self, _event=None) -> None:
        if not self.auto_sync_dialog_vars:
            return
        try:
            anchor = self._auto_sync_parse_date(self.auto_sync_dialog_vars["start_date"].get())
            self.auto_sync_dialog_vars["start_date_iso"].set(anchor.isoformat())
            calendar_kind = self.auto_sync_dialog_vars["month_calendar"].get()
            display_month, display_day = self._auto_sync_display_month_day(
                int(self.auto_sync_dialog_vars["month_native"].get()),
                int(self.auto_sync_dialog_vars["month_day_native"].get()),
                calendar_kind, anchor.isoformat(),
            )
            self.auto_sync_calendar_updating = True
            self.auto_sync_dialog_vars["month"].set(str(display_month))
            self.auto_sync_dialog_vars["month_day"].set(str(display_day))
            self._set_auto_sync_month_combo_display(display_month)
        except (ValueError, TypeError):
            pass
        finally:
            self.auto_sync_calendar_updating = False
        self._auto_sync_dialog_mark_dirty()

    def _auto_sync_expiry_date_changed(self, _event=None) -> None:
        if not self.auto_sync_dialog_vars:
            return
        try:
            expiry = self._auto_sync_parse_date(self.auto_sync_dialog_vars["expiry_date"].get())
            self.auto_sync_dialog_vars["expiry_date_iso"].set(expiry.isoformat())
        except ValueError:
            pass
        self._auto_sync_dialog_mark_dirty()

    def _set_auto_sync_month_combo_display(self, month_number: int) -> None:
        combo = self.auto_sync_dialog_widgets.get("month") if hasattr(self, "auto_sync_dialog_widgets") else None
        if combo is not None:
            names = self._auto_sync_month_names()
            if 1 <= int(month_number) <= 12:
                combo.configure(values=names)
                combo.current(int(month_number) - 1)

    def _auto_sync_dialog_state(self) -> dict:
        state = {key: variable.get() for key, variable in self.auto_sync_dialog_vars.items()}
        state["frequency"] = str(state.get("frequency", "daily"))
        state["weekdays"] = [day for day in ("Monday", "Tuesday", "Wednesday", "Thursday", "Friday", "Saturday", "Sunday")
                             if self.auto_sync_weekday_vars.get(day) and self.auto_sync_weekday_vars[day].get()]
        return state

    def _auto_sync_state_from_settings(self) -> dict:
        settings = self.settings
        start_iso = settings.get("auto_sync_start_date", _default_auto_sync_start_values()[0])
        expiry_iso = settings.get("auto_sync_expiry_date", "")
        stored_calendar = settings.get("auto_sync_month_calendar", "gregorian")
        month_native = int(settings.get("auto_sync_month", 1))
        month_day_native = int(settings.get("auto_sync_month_day", 1))
        display_month, display_day = self._auto_sync_display_month_day(month_native, month_day_native, stored_calendar, start_iso)
        return {
            "enabled": bool(settings.get("auto_sync_enabled", False)),
            "frequency": settings.get("auto_sync_frequency", "daily"),
            "trigger_mode": settings.get("auto_sync_trigger_mode", "schedule"),
            "start_date": self._auto_sync_format_date(dt.date.fromisoformat(start_iso)),
            "start_date_iso": start_iso,
            "start_time": settings.get("auto_sync_start_time", _default_auto_sync_start_values()[1]),
            "expiry_enabled": bool(expiry_iso),
            "expiry_date": self._auto_sync_format_date(dt.date.fromisoformat(expiry_iso)) if expiry_iso else "",
            "expiry_date_iso": expiry_iso,
            "repeat_count": str(settings.get("auto_sync_repeat_count", 0)),
            "month": str(display_month),
            "month_day": str(display_day),
            "month_native": str(month_native),
            "month_day_native": str(month_day_native),
            "month_calendar": stored_calendar,
            "days_interval": str(settings.get("auto_sync_days_interval", 1)),
            "weeks_interval": str(settings.get("auto_sync_weeks_interval", 1)),
            "weekdays": list(settings.get("auto_sync_weekdays", ["Monday"])),
        }

    def _open_auto_sync_calendar(self, field_key: str) -> None:
        parent = self.auto_sync_dialog
        if parent is None or not parent.winfo_exists():
            return
        existing = getattr(self, "auto_sync_calendar_popup", None)
        if existing is not None:
            try:
                if existing.winfo_exists():
                    existing.lift()
                    existing.focus_force()
                    return
            except tk.TclError:
                pass
        variable = self.auto_sync_dialog_vars.get(field_key)
        if variable is None:
            return
        try:
            selected_gregorian = self._auto_sync_parse_date(variable.get())
        except ValueError:
            selected_gregorian = dt.date.today()
        jalali = self.language == "fa"
        if jalali:
            year, month, selected_day = _gregorian_date_to_jalali(selected_gregorian)
        else:
            year, month, selected_day = selected_gregorian.year, selected_gregorian.month, selected_gregorian.day

        popup = tk.Toplevel(parent)
        self.auto_sync_calendar_popup = popup
        self._set_window_icon(popup)
        popup.title(self.t("auto_sync_calendar_title"))
        popup.resizable(False, False)
        popup.transient(parent)
        popup.protocol("WM_DELETE_WINDOW", popup.destroy)
        popup.bind("<Escape>", lambda _event: popup.destroy())
        frame = ttk.Frame(popup, padding=9)
        frame.pack(fill="both", expand=True)
        nav = ttk.Frame(frame)
        nav.pack(fill="x", pady=(0, 5))
        state = {"year": year, "month": month}
        title_var = tk.StringVar()
        title = ttk.Label(nav, textvariable=title_var, anchor="center", font=("Segoe UI", 10, "bold"))
        prev_btn = ttk.Button(nav, text=("›" if jalali else "‹"), width=3, padding=(1, 0))
        next_btn = ttk.Button(nav, text=("‹" if jalali else "›"), width=3, padding=(1, 0))
        side = "right" if jalali else "left"
        prev_btn.pack(side=side)
        next_btn.pack(side="left" if side == "right" else "right")
        title.pack(side="left", fill="x", expand=True, padx=8)
        weekday_frame = ttk.Frame(frame)
        weekday_frame.pack(fill="x")
        day_frame = ttk.Frame(frame)
        day_frame.pack(fill="x")
        weekday_labels = PERSIAN_WEEKDAY_NAMES if jalali else ("Mon", "Tue", "Wed", "Thu", "Fri", "Sat", "Sun")
        for index, label in enumerate(weekday_labels):
            col = 6 - index if jalali else index
            ttk.Label(weekday_frame, text=label, anchor="center", width=4).grid(row=0, column=col, padx=1, pady=2, sticky="ew")
            weekday_frame.columnconfigure(col, weight=1)
            day_frame.columnconfigure(col, weight=1)
        buttons = []

        def render_month():
            for child in day_frame.winfo_children():
                child.destroy()
            buttons.clear()
            y, m = state["year"], state["month"]
            month_name = JALALI_MONTH_NAMES[m - 1] if jalali else GREGORIAN_MONTH_NAMES[m - 1]
            title_text = f"{month_name} {y}"
            title_var.set(_calendar_persian_digits(title_text) if jalali else title_text)
            if jalali:
                first_g = _jalali_date_to_gregorian(y, m, 1)
                first_col = (first_g.weekday() + 2) % 7  # Saturday is column zero.
                month_length = _jalali_month_length(y, m)
            else:
                first_g = dt.date(y, m, 1)
                first_col = first_g.weekday()
                import calendar as _calendar
                month_length = _calendar.monthrange(y, m)[1]
            for day in range(1, month_length + 1):
                logical_col = (first_col + day - 1) % 7
                row = (first_col + day - 1) // 7
                col = 6 - logical_col if jalali else logical_col
                label = _calendar_persian_digits(day) if jalali else str(day)
                btn = ttk.Button(day_frame, text=label, width=4, padding=(1, 2))
                btn.grid(row=row, column=col, padx=1, pady=1, sticky="nsew")
                btn.configure(command=lambda d=day: choose_day(d))
                buttons.append(btn)

        def choose_day(day_value: int):
            if jalali:
                chosen = _jalali_date_to_gregorian(state["year"], state["month"], day_value)
            else:
                chosen = dt.date(state["year"], state["month"], day_value)
            variable.set(self._auto_sync_format_date(chosen))
            self.auto_sync_dialog_vars[field_key + "_iso"].set(chosen.isoformat())
            if field_key == "start_date":
                self._auto_sync_start_date_changed()
            else:
                self._auto_sync_dialog_mark_dirty()
            popup.destroy()
            self.auto_sync_calendar_popup = None

        def move_month(delta: int):
            state["month"] += delta
            if state["month"] < 1:
                state["month"] = 12
                state["year"] -= 1
            elif state["month"] > 12:
                state["month"] = 1
                state["year"] += 1
            render_month()

        prev_btn.configure(command=lambda: move_month(-1))
        next_btn.configure(command=lambda: move_month(1))
        render_month()
        popup.bind("<Destroy>", lambda event, target=popup: setattr(self, "auto_sync_calendar_popup", None) if event.widget is target else None, add="+")
        self._set_direction_recursive(popup, "e" if jalali else "w", "right" if jalali else "left")
        self.center_dialog(popup, 310, 300)
        popup.grab_set()
        popup.focus_force()

    def open_auto_sync_dialog(self) -> None:
        if self.auto_sync_dialog is not None:
            try:
                if self.auto_sync_dialog.winfo_exists():
                    self._activate_dialog(self.auto_sync_dialog, focus_widget=self.auto_sync_dialog_widgets.get("enabled"))
                    return
            except tk.TclError:
                self.auto_sync_dialog = None

        dialog = tk.Toplevel(self)
        self.auto_sync_dialog = dialog
        self._bind_dialog_shortcuts(dialog)
        dialog.title(self.t("auto_sync_title"))
        dialog.resizable(False, False)
        dialog.protocol("WM_DELETE_WINDOW", lambda target=dialog: self._close_dialog_from_key(target))
        dialog.bind("<Destroy>", lambda event, target=dialog: self._clear_dialog_reference("auto_sync_dialog", target) if event.widget is target else None, add="+")

        body = ttk.Frame(dialog, padding=(12, 10))
        body.pack(fill="both", expand=True)
        state = self._auto_sync_state_from_settings()
        self.auto_sync_dialog_language = self.language
        self.auto_sync_calendar_updating = False
        self.auto_sync_dialog_vars = {
            "enabled": tk.BooleanVar(value=state["enabled"]),
            "frequency": tk.StringVar(value=state["frequency"]),
            "trigger_mode": tk.StringVar(value=state["trigger_mode"]),
            "start_date": tk.StringVar(value=state["start_date"]),
            "start_date_iso": tk.StringVar(value=state["start_date_iso"]),
            "start_time": tk.StringVar(value=state["start_time"]),
            "days_interval": tk.StringVar(value=state.get("days_interval", "1")),
            "weeks_interval": tk.StringVar(value=state.get("weeks_interval", "1")),
            "expiry_enabled": tk.BooleanVar(value=state["expiry_enabled"]),
            "expiry_date": tk.StringVar(value=state["expiry_date"]),
            "expiry_date_iso": tk.StringVar(value=state["expiry_date_iso"]),
            "repeat_count": tk.StringVar(value=state["repeat_count"]),
            "month": tk.StringVar(value=state["month"]),
            "month_day": tk.StringVar(value=state["month_day"]),
            "month_native": tk.StringVar(value=state["month_native"]),
            "month_day_native": tk.StringVar(value=state["month_day_native"]),
            "month_calendar": tk.StringVar(value=state["month_calendar"]),
        }
        days = ("Monday", "Tuesday", "Wednesday", "Thursday", "Friday", "Saturday", "Sunday")
        display_days = ("Saturday", "Sunday", "Monday", "Tuesday", "Wednesday", "Thursday", "Friday") if self.language == "fa" else days
        self.auto_sync_weekday_vars = {day: tk.BooleanVar(value=day in state["weekdays"]) for day in days}
        self.auto_sync_combo_maps = {}
        self.auto_sync_dialog_widgets = {}
        align = "e" if self.language == "fa" else "w"
        side = "right" if self.language == "fa" else "left"
        enabled_cb = ttk.Checkbutton(body, text=self.t("auto_sync_enabled"), variable=self.auto_sync_dialog_vars["enabled"], command=self._auto_sync_dialog_toggle)
        enabled_cb.pack(anchor=align, pady=(0, 7))
        self.auto_sync_dialog_widgets["enabled"] = enabled_cb

        # The Windows event trigger is the first setting below the master checkbox.
        trigger_frame = ttk.LabelFrame(body, text=self.t("auto_sync_perform_when"), padding=(8, 5))
        trigger_frame.pack(fill="x", pady=(0, 7))
        trigger_values = (("schedule", "auto_sync_trigger_schedule"), ("boot", "auto_sync_trigger_boot"), ("logon", "auto_sync_trigger_logon"), ("idle", "auto_sync_trigger_idle"))
        trigger_radios = {}
        trigger_frame.columnconfigure(0, weight=1)
        trigger_frame.columnconfigure(1, weight=1)
        for index, (code, key) in enumerate(trigger_values):
            rb = ttk.Radiobutton(trigger_frame, text=self.t(key), variable=self.auto_sync_dialog_vars["trigger_mode"], value=code, command=self._auto_sync_trigger_changed)
            column = 1 - (index % 2) if self.language == "fa" else index % 2
            rb.grid(row=index // 2, column=column, sticky="e" if self.language == "fa" else "w", padx=6, pady=2)
            trigger_radios[code] = rb
        self.auto_sync_dialog_widgets.update({"trigger_frame": trigger_frame, "trigger_label": trigger_frame, "trigger_radios": trigger_radios})

        # Main area: schedule type radios at the side, matching Task Scheduler's Edit Trigger dialog.
        schedule_box = ttk.LabelFrame(body, text=self.t("auto_sync_frequency"), padding=(8, 7))
        schedule_box.pack(fill="x", pady=(0, 7))
        self.auto_sync_dialog_widgets["schedule_box"] = schedule_box
        schedule_box.columnconfigure(0, weight=4)
        schedule_box.columnconfigure(1, weight=0, minsize=8)
        schedule_box.columnconfigure(2, weight=1)

        type_frame = ttk.Frame(schedule_box, padding=(4, 4))
        details_frame = ttk.Frame(schedule_box, padding=(8, 4))
        self.auto_sync_dialog_widgets["type_frame"] = type_frame
        self.auto_sync_dialog_widgets["details_frame"] = details_frame
        if self.language == "fa":
            details_frame.grid(row=0, column=0, sticky="nsew", padx=(0, 4))
            type_frame.grid(row=0, column=2, sticky="nsw", padx=(4, 0))
        else:
            type_frame.grid(row=0, column=0, sticky="nse", padx=(0, 4))
            details_frame.grid(row=0, column=2, sticky="nsew", padx=(4, 0))
        ttk.Separator(schedule_box, orient="vertical").grid(row=0, column=1, sticky="ns", padx=2)

        frequency_labels = {
            "once": self.t("auto_sync_once"),
            "daily": self.t("auto_sync_daily"),
            "weekly": self.t("auto_sync_weekly"),
            "monthly": self.t("auto_sync_monthly"),
        }
        self.auto_sync_dialog_widgets["frequency_radios"] = {}
        for code in ("once", "daily", "weekly", "monthly"):
            rb = ttk.Radiobutton(type_frame, text=frequency_labels[code], variable=self.auto_sync_dialog_vars["frequency"], value=code, command=self._auto_sync_frequency_changed)
            rb.pack(anchor=align, fill="x", pady=3)
            self.auto_sync_dialog_widgets["frequency_radios"][code] = rb

        # Common start date/time row.
        start_row = ttk.Frame(details_frame)
        start_row.pack(fill="x", anchor=align, pady=(1, 8))
        start_label = ttk.Label(start_row, text=self.t("auto_sync_start_short"))
        start_label.pack(side=side, padx=(0, 7))
        date_entry = ttk.Entry(start_row, textvariable=self.auto_sync_dialog_vars["start_date"], width=13, justify="center")
        date_entry.pack(side=side, padx=(0, 2))
        start_calendar_btn = ttk.Button(start_row, text="▦", width=2, padding=(1, 0), command=lambda: self._open_auto_sync_calendar("start_date"))
        start_calendar_btn.pack(side=side, padx=(0, 5))
        date_entry.bind("<FocusOut>", self._auto_sync_start_date_changed, add="+")
        date_entry.bind("<Return>", self._auto_sync_start_date_changed, add="+")
        time_entry = ttk.Entry(start_row, textvariable=self.auto_sync_dialog_vars["start_time"], width=7, justify="center")
        time_entry.pack(side=side, padx=(0, 6))
        self.auto_sync_dialog_widgets.update({"start_row": start_row, "start_label": start_label, "start_date": date_entry, "start_calendar": start_calendar_btn, "start_time": time_entry})

        recurrence_area = ttk.Frame(details_frame)
        recurrence_area.pack(fill="both", expand=True, anchor=align)
        self.auto_sync_dialog_widgets["recurrence_area"] = recurrence_area

        daily_frame = ttk.Frame(recurrence_area)
        daily_label = ttk.Label(daily_frame, text=self.t("auto_sync_recur_every"))
        daily_spin = ttk.Spinbox(daily_frame, from_=1, to=365, textvariable=self.auto_sync_dialog_vars["days_interval"], width=5, justify="center")
        daily_unit = ttk.Label(daily_frame, text=self.t("auto_sync_days_unit"))
        for widget in (daily_label, daily_spin, daily_unit):
            widget.pack(side=side, padx=(0, 6))
        self.auto_sync_dialog_widgets.update({"daily_frame": daily_frame, "daily_label": daily_label, "days_interval": daily_spin, "daily_unit": daily_unit})

        weekly_frame = ttk.Frame(recurrence_area)
        weekly_top = ttk.Frame(weekly_frame)
        weekly_top.pack(fill="x", anchor=align, pady=(0, 5))
        weekly_label = ttk.Label(weekly_top, text=self.t("auto_sync_recur_every"))
        weeks_spin = ttk.Spinbox(weekly_top, from_=1, to=52, textvariable=self.auto_sync_dialog_vars["weeks_interval"], width=5, justify="center")
        weeks_unit = ttk.Label(weekly_top, text=self.t("auto_sync_weeks_unit"))
        weekly_on = ttk.Label(weekly_top, text=self.t("auto_sync_on"))
        for widget in (weekly_label, weeks_spin, weeks_unit, weekly_on):
            widget.pack(side=side, padx=(0, 6))
        weekday_frame = ttk.Frame(weekly_frame)
        weekday_frame.pack(fill="x", anchor=align)
        for column_index in range(4):
            weekday_frame.columnconfigure(column_index, weight=1)
        day_keys = {"Monday":"monday", "Tuesday":"tuesday", "Wednesday":"wednesday", "Thursday":"thursday", "Friday":"friday", "Saturday":"saturday", "Sunday":"sunday"}
        weekday_widgets = {}
        for index, day in enumerate(display_days):
            cb = ttk.Checkbutton(weekday_frame, text=self.t("auto_sync_" + day_keys[day]), variable=self.auto_sync_weekday_vars[day], command=self._auto_sync_dialog_mark_dirty)
            column = 3 - (index % 4) if self.language == "fa" else index % 4
            cb.grid(row=index // 4, column=column, sticky="e" if self.language == "fa" else "w", padx=5, pady=2)
            weekday_widgets[day] = cb
        self.auto_sync_dialog_widgets.update({"weekly_frame": weekly_frame, "weekly_label": weekly_label, "weeks_interval": weeks_spin, "weekly_unit": weeks_unit, "weekly_on": weekly_on, "weekday_frame": weekday_frame, "weekdays": weekday_widgets})

        monthly_frame = ttk.Frame(recurrence_area)
        month_day_label = ttk.Label(monthly_frame, text=self.t("auto_sync_month_day"))
        month_day_spin = ttk.Spinbox(monthly_frame, from_=1, to=31, textvariable=self.auto_sync_dialog_vars["month_day"], width=5, justify="center")
        month_label = ttk.Label(monthly_frame, text=self.t("auto_sync_of_month"))
        month_combo = ttk.Combobox(monthly_frame, values=self._auto_sync_month_names(), state="readonly", width=12 if self.language == "fa" else 11, justify="center")
        for widget in (month_day_label, month_day_spin, month_label, month_combo):
            widget.pack(side=side, padx=(0, 6))
        month_combo.current(max(0, min(11, int(state["month"]) - 1)))
        month_combo.bind("<<ComboboxSelected>>", self._auto_sync_month_selected, add="+")
        month_day_spin.configure(command=self._auto_sync_month_day_changed)
        month_day_spin.bind("<KeyRelease>", self._auto_sync_month_day_changed, add="+")
        month_day_spin.bind("<FocusOut>", self._auto_sync_month_day_changed, add="+")
        self.auto_sync_dialog_widgets.update({"monthly_frame": monthly_frame, "month_day_label": month_day_label, "month_day": month_day_spin, "month_label": month_label, "month": month_combo})

        # Advanced settings: optional expiration and total run-count limit.
        advanced_box = ttk.LabelFrame(body, text=self.t("auto_sync_advanced"), padding=(8, 7))
        advanced_box.pack(fill="x", pady=(0, 7))
        self.auto_sync_dialog_widgets["advanced_box"] = advanced_box
        advanced_row = ttk.Frame(advanced_box)
        advanced_row.pack(fill="x", pady=(0, 7))
        expiry_cb = ttk.Checkbutton(advanced_row, text=self.t("auto_sync_expiry_enable"), variable=self.auto_sync_dialog_vars["expiry_enabled"], command=self._auto_sync_expiry_toggle)
        expiry_cb.pack(side=side, padx=(0, 6))
        expiry_entry = ttk.Entry(advanced_row, textvariable=self.auto_sync_dialog_vars["expiry_date"], width=13, justify="center")
        expiry_entry.pack(side=side, padx=(0, 2))
        expiry_entry.bind("<FocusOut>", self._auto_sync_expiry_date_changed, add="+")
        expiry_entry.bind("<Return>", self._auto_sync_expiry_date_changed, add="+")
        expiry_calendar_btn = ttk.Button(advanced_row, text="▦", width=2, padding=(1, 0), command=lambda: self._open_auto_sync_calendar("expiry_date"))
        expiry_calendar_btn.pack(side=side, padx=(0, 16))
        count_label = ttk.Label(advanced_row, text=self.t("auto_sync_repeat_count"))
        count_label.pack(side=side, padx=(0, 5))
        count_spin = ttk.Spinbox(advanced_row, from_=0, to=99999, textvariable=self.auto_sync_dialog_vars["repeat_count"], width=8, justify="center")
        count_spin.pack(side=side, padx=(0, 4))
        self.auto_sync_dialog_widgets.update({"expiry_enable": expiry_cb, "expiry_date": expiry_entry, "expiry_calendar": expiry_calendar_btn, "repeat_count_label": count_label, "repeat_count": count_spin, "advanced_row": advanced_row})
        self._attach_tooltip(count_label, lambda: self.t("auto_sync_repeat_hint"))

        status = ttk.Label(body, text="", foreground="#a15c00", wraplength=690, justify="right" if self.language == "fa" else "left", anchor=align)
        status.pack(fill="x", pady=(0, 5))
        self.auto_sync_dialog_widgets["status"] = status

        actions = ttk.Frame(body)
        actions.pack(fill="x", pady=(1, 0))
        save_btn = ttk.Button(actions, text=self.t("auto_sync_save"), command=self._apply_auto_sync_dialog, state="disabled")
        close_btn = ttk.Button(actions, text=self.t("settings_cancel"), command=self._close_auto_sync_dialog)
        if self.language == "fa":
            close_btn.pack(side="left", padx=4)
            save_btn.pack(side="left", padx=4)
        else:
            close_btn.pack(side="right", padx=4)
            save_btn.pack(side="right", padx=4)
        self.auto_sync_dialog_widgets.update({"actions": actions, "save": save_btn, "close": close_btn})

        self.auto_sync_dialog_original = self._auto_sync_dialog_state()
        for variable in self.auto_sync_dialog_vars.values():
            variable.trace_add("write", lambda *_: self._auto_sync_dialog_mark_dirty())
        for variable in self.auto_sync_weekday_vars.values():
            variable.trace_add("write", lambda *_: self._auto_sync_dialog_mark_dirty())

        self._set_direction_recursive(dialog, align, "right" if self.language == "fa" else "left")
        self.center_dialog(dialog, 760, 540)
        self._activate_dialog(dialog, focus_widget=enabled_cb)
        self._auto_sync_dialog_toggle()
        self._auto_sync_frequency_changed()

    def _auto_sync_dialog_toggle(self) -> None:
        if not self.auto_sync_dialog_widgets:
            return
        enabled = bool(self.auto_sync_dialog_vars["enabled"].get())
        base_state = "normal" if enabled else "disabled"
        for rb in self.auto_sync_dialog_widgets.get("frequency_radios", {}).values():
            rb.configure(state=base_state)
        for rb in self.auto_sync_dialog_widgets.get("trigger_radios", {}).values():
            rb.configure(state=base_state)
        for key in ("start_date", "start_time", "expiry_enable", "repeat_count", "days_interval", "weeks_interval", "month", "month_day"):
            try:
                self.auto_sync_dialog_widgets[key].configure(state=base_state if key not in ("month",) else ("readonly" if enabled else "disabled"))
            except tk.TclError:
                pass
        self._auto_sync_schedule_controls_state()
        self._auto_sync_dialog_mark_dirty()

    def _auto_sync_schedule_controls_state(self) -> None:
        if not self.auto_sync_dialog_widgets:
            return
        enabled = bool(self.auto_sync_dialog_vars["enabled"].get())
        mode = self.auto_sync_dialog_vars["trigger_mode"].get()
        frequency = self.auto_sync_dialog_vars["frequency"].get()
        schedule_enabled = enabled and mode == "schedule"
        for rb in self.auto_sync_dialog_widgets.get("frequency_radios", {}).values():
            rb.configure(state="normal" if schedule_enabled else "disabled")

        for key in ("start_date", "start_time", "start_calendar"):
            self.auto_sync_dialog_widgets[key].configure(state="normal" if enabled else "disabled")
        expiry_active = enabled and self.auto_sync_dialog_vars["expiry_enabled"].get()
        self.auto_sync_dialog_widgets["expiry_date"].configure(state="normal" if expiry_active else "disabled")
        self.auto_sync_dialog_widgets["expiry_calendar"].configure(state="normal" if expiry_active else "disabled")
        self.auto_sync_dialog_widgets["days_interval"].configure(state="normal" if schedule_enabled and frequency == "daily" else "disabled")
        self.auto_sync_dialog_widgets["weeks_interval"].configure(state="normal" if schedule_enabled and frequency == "weekly" else "disabled")
        self.auto_sync_dialog_widgets["month"].configure(state="readonly" if schedule_enabled and frequency == "monthly" else "disabled")
        self.auto_sync_dialog_widgets["month_day"].configure(state="normal" if schedule_enabled and frequency == "monthly" else "disabled")
        for cb in self.auto_sync_dialog_widgets["weekdays"].values():
            cb.configure(state="normal" if schedule_enabled and frequency == "weekly" else "disabled")
        for code, frame_key in (("daily", "daily_frame"), ("weekly", "weekly_frame"), ("monthly", "monthly_frame")):
            frame = self.auto_sync_dialog_widgets[frame_key]
            frame.pack_forget()
            if schedule_enabled and frequency == code:
                frame.pack(fill="x", anchor="e" if self.language == "fa" else "w")
        # One-time schedule leaves the trigger-detail area intentionally uncluttered.

    def _auto_sync_frequency_changed(self) -> None:
        self._auto_sync_schedule_controls_state()
        self._auto_sync_dialog_mark_dirty()

    def _auto_sync_trigger_changed(self) -> None:
        self._auto_sync_schedule_controls_state()
        self._auto_sync_dialog_mark_dirty()

    def _auto_sync_expiry_toggle(self) -> None:
        expiry_active = self.auto_sync_dialog_vars["enabled"].get() and self.auto_sync_dialog_vars["expiry_enabled"].get()
        self.auto_sync_dialog_widgets["expiry_date"].configure(state="normal" if expiry_active else "disabled")
        self.auto_sync_dialog_widgets["expiry_calendar"].configure(state="normal" if expiry_active else "disabled")
        self._auto_sync_dialog_mark_dirty()

    def _auto_sync_dialog_mark_dirty(self) -> None:
        if not self.auto_sync_dialog_widgets or self.auto_sync_setup_pending or getattr(self, "auto_sync_calendar_updating", False):
            return
        current = self._auto_sync_dialog_state()
        original = getattr(self, "auto_sync_dialog_original", {})
        self.auto_sync_dialog_widgets["save"].configure(state="normal" if current != original else "disabled")

    def _refresh_auto_sync_dialog_labels(self) -> None:
        dialog = self.auto_sync_dialog
        if dialog is None:
            return
        try:
            if not dialog.winfo_exists():
                self.auto_sync_dialog = None
                return
            previous_language = getattr(self, "auto_sync_dialog_language", self.language)
            if previous_language != self.language:
                # First parse any text the user may have edited using the old UI calendar.
                current_language = self.language
                try:
                    self.language = previous_language
                    start_value = self._auto_sync_parse_date(self.auto_sync_dialog_vars["start_date"].get())
                    self.auto_sync_dialog_vars["start_date_iso"].set(start_value.isoformat())
                    if self.auto_sync_dialog_vars["expiry_date"].get().strip():
                        expiry_value = self._auto_sync_parse_date(self.auto_sync_dialog_vars["expiry_date"].get())
                        self.auto_sync_dialog_vars["expiry_date_iso"].set(expiry_value.isoformat())
                except ValueError:
                    pass
                finally:
                    self.language = current_language
                self.auto_sync_calendar_updating = True
                try:
                    start_iso = self.auto_sync_dialog_vars["start_date_iso"].get()
                    self.auto_sync_dialog_vars["start_date"].set(self._auto_sync_format_date(dt.date.fromisoformat(start_iso)))
                    expiry_iso = self.auto_sync_dialog_vars["expiry_date_iso"].get()
                    self.auto_sync_dialog_vars["expiry_date"].set(self._auto_sync_format_date(dt.date.fromisoformat(expiry_iso)) if expiry_iso else "")
                    shown_month, shown_day = self._auto_sync_display_month_day(
                        int(self.auto_sync_dialog_vars["month_native"].get()),
                        int(self.auto_sync_dialog_vars["month_day_native"].get()),
                        self.auto_sync_dialog_vars["month_calendar"].get(), start_iso,
                    )
                    self.auto_sync_dialog_vars["month"].set(str(shown_month))
                    self.auto_sync_dialog_vars["month_day"].set(str(shown_day))
                    self._set_auto_sync_month_combo_display(shown_month)
                except (ValueError, TypeError):
                    pass
                finally:
                    self.auto_sync_calendar_updating = False
                self.auto_sync_dialog_language = current_language
                original = getattr(self, "auto_sync_dialog_original", None)
                if isinstance(original, dict):
                    # These are localized display strings; dirty state is tracked by the ISO shadow values.
                    for key in ("start_date", "expiry_date", "month", "month_day"):
                        original[key] = self.auto_sync_dialog_vars[key].get()
            dialog.title(self.t("auto_sync_title"))
            self.auto_sync_dialog_widgets["enabled"].configure(text=self.t("auto_sync_enabled"))
            self.auto_sync_dialog_widgets["schedule_box"].configure(text=self.t("auto_sync_frequency"))
            for code in ("once", "daily", "weekly", "monthly"):
                self.auto_sync_dialog_widgets["frequency_radios"][code].configure(text=self.t("auto_sync_" + code))
            self.auto_sync_dialog_widgets["start_label"].configure(text=self.t("auto_sync_start_short"))
            self.auto_sync_dialog_widgets["daily_label"].configure(text=self.t("auto_sync_recur_every"))
            self.auto_sync_dialog_widgets["daily_unit"].configure(text=self.t("auto_sync_days_unit"))
            self.auto_sync_dialog_widgets["weekly_label"].configure(text=self.t("auto_sync_recur_every"))
            self.auto_sync_dialog_widgets["weekly_unit"].configure(text=self.t("auto_sync_weeks_unit"))
            self.auto_sync_dialog_widgets["weekly_on"].configure(text=self.t("auto_sync_on"))
            self.auto_sync_dialog_widgets["month_day_label"].configure(text=self.t("auto_sync_month_day"))
            self.auto_sync_dialog_widgets["month_label"].configure(text=self.t("auto_sync_of_month"))
            self.auto_sync_dialog_widgets["month"].configure(values=self._auto_sync_month_names(), width=12 if self.language == "fa" else 11)
            self._set_auto_sync_month_combo_display(int(self.auto_sync_dialog_vars["month"].get()))
            self.auto_sync_dialog_widgets["advanced_box"].configure(text=self.t("auto_sync_advanced"))
            self.auto_sync_dialog_widgets["expiry_enable"].configure(text=self.t("auto_sync_expiry_enable"))
            self.auto_sync_dialog_widgets["repeat_count_label"].configure(text=self.t("auto_sync_repeat_count"))
            self.auto_sync_dialog_widgets["trigger_label"].configure(text=self.t("auto_sync_perform_when"))
            day_keys = {"Monday":"monday", "Tuesday":"tuesday", "Wednesday":"wednesday", "Thursday":"thursday", "Friday":"friday", "Saturday":"saturday", "Sunday":"sunday"}
            for day, checkbox in self.auto_sync_dialog_widgets["weekdays"].items():
                checkbox.configure(text=self.t("auto_sync_" + day_keys[day]))
            trigger_keys = {"schedule":"auto_sync_trigger_schedule", "boot":"auto_sync_trigger_boot", "logon":"auto_sync_trigger_logon", "idle":"auto_sync_trigger_idle"}
            for code, rb in self.auto_sync_dialog_widgets["trigger_radios"].items():
                rb.configure(text=self.t(trigger_keys[code]))
            align = "e" if self.language == "fa" else "w"
            justify = "right" if self.language == "fa" else "left"
            side = "right" if self.language == "fa" else "left"
            opposite = "left" if self.language == "fa" else "right"
            schedule_box = self.auto_sync_dialog_widgets["schedule_box"]
            type_frame = self.auto_sync_dialog_widgets["type_frame"]
            details_frame = self.auto_sync_dialog_widgets["details_frame"]
            if self.language == "fa":
                details_frame.grid_configure(row=0, column=0, sticky="nsew")
                type_frame.grid_configure(row=0, column=2, sticky="nsw")
                schedule_box.columnconfigure(0, weight=4)
                schedule_box.columnconfigure(1, weight=0, minsize=8)
                schedule_box.columnconfigure(2, weight=1)
            else:
                type_frame.grid_configure(row=0, column=0, sticky="nse")
                details_frame.grid_configure(row=0, column=2, sticky="nsew")
                schedule_box.columnconfigure(0, weight=1)
                schedule_box.columnconfigure(1, weight=0, minsize=8)
                schedule_box.columnconfigure(2, weight=4)
            for widget in (self.auto_sync_dialog_widgets["daily_frame"], self.auto_sync_dialog_widgets["weekly_frame"], self.auto_sync_dialog_widgets["monthly_frame"]):
                for child in widget.winfo_children():
                    try: child.pack_configure(side=side)
                    except tk.TclError: pass
            for child in self.auto_sync_dialog_widgets["weekly_frame"].winfo_children()[0].winfo_children():
                try: child.pack_configure(side=side)
                except tk.TclError: pass
            for child in self.auto_sync_dialog_widgets["start_row"].winfo_children():
                child.pack_configure(side=side)
            for child in self.auto_sync_dialog_widgets["advanced_row"].winfo_children():
                child.pack_configure(side=side)
            for key in ("status",):
                self.auto_sync_dialog_widgets[key].configure(justify=justify, anchor=align)
            self.auto_sync_dialog_widgets["save"].configure(text=self.t("auto_sync_save"))
            self.auto_sync_dialog_widgets["close"].configure(text=self.t("settings_cancel"))
            self.auto_sync_dialog_widgets["save"].pack_forget()
            self.auto_sync_dialog_widgets["close"].pack_forget()
            if self.language == "fa":
                self.auto_sync_dialog_widgets["close"].pack(side="left", padx=4)
                self.auto_sync_dialog_widgets["save"].pack(side="left", padx=4)
            else:
                self.auto_sync_dialog_widgets["close"].pack(side="right", padx=4)
                self.auto_sync_dialog_widgets["save"].pack(side="right", padx=4)
            # Repack the schedule type pane and trigger options in reading order.
            for rb in self.auto_sync_dialog_widgets["frequency_radios"].values():
                rb.pack_configure(anchor=align)
            visual_days = ("Saturday", "Sunday", "Monday", "Tuesday", "Wednesday", "Thursday", "Friday") if self.language == "fa" else ("Monday", "Tuesday", "Wednesday", "Thursday", "Friday", "Saturday", "Sunday")
            for index, day in enumerate(visual_days):
                cb = self.auto_sync_dialog_widgets["weekdays"][day]
                column = 3 - (index % 4) if self.language == "fa" else index % 4
                cb.grid_configure(row=index // 4, column=column, sticky="e" if self.language == "fa" else "w")
            # Re-pack horizontal groups so their visual order follows RTL/LTR.
            for key in ("start_label", "start_date", "start_calendar", "start_time"):
                self.auto_sync_dialog_widgets[key].pack_configure(side=side)
            for key in ("daily_label", "days_interval", "daily_unit", "weekly_label", "weeks_interval", "weekly_unit", "weekly_on", "month_day_label", "month_day", "month_label", "month"):
                widget = self.auto_sync_dialog_widgets[key]
                try:
                    widget.pack_configure(side=side)
                except tk.TclError:
                    pass
            for key in ("expiry_enable", "expiry_date", "expiry_calendar", "repeat_count_label", "repeat_count"):
                self.auto_sync_dialog_widgets[key].pack_configure(side=side)
            # The four Windows event choices use a compact two-column RTL/LTR grid.
            for index, code in enumerate(("schedule", "boot", "logon", "idle")):
                rb = self.auto_sync_dialog_widgets["trigger_radios"][code]
                column = 1 - (index % 2) if self.language == "fa" else index % 2
                rb.grid_configure(row=index // 2, column=column, sticky="e" if self.language == "fa" else "w")
            self.auto_sync_dialog_widgets["trigger_label"].configure(text=self.t("auto_sync_perform_when"))
            self._set_direction_recursive(dialog, align, justify)
            self._auto_sync_schedule_controls_state()
            self._auto_sync_dialog_mark_dirty()
        except (tk.TclError, KeyError, AttributeError):
            pass

    def _close_auto_sync_dialog(self) -> None:
        if self.auto_sync_setup_pending: return
        calendar_popup = getattr(self, "auto_sync_calendar_popup", None)
        if calendar_popup is not None:
            try:
                if calendar_popup.winfo_exists(): calendar_popup.destroy()
            except tk.TclError: pass
            self.auto_sync_calendar_popup = None
        dialog=self.auto_sync_dialog; self.auto_sync_dialog=None
        try:
            if dialog is not None and dialog.winfo_exists(): dialog.grab_release(); dialog.destroy()
        except tk.TclError: pass
        self.auto_sync_dialog_widgets.clear(); self.auto_sync_dialog_vars.clear(); self.auto_sync_weekday_vars.clear(); self.auto_sync_combo_maps.clear()

    @staticmethod
    def _ps_quote(value: str) -> str:
        return "'" + str(value).replace("'", "''") + "'"

    def _auto_sync_task_action(self) -> tuple[str,str]:
        if getattr(sys,"frozen",False): return os.path.abspath(sys.executable), "--auto-sync-helper"
        pythonw=_windows_pythonw_executable()
        return pythonw, subprocess.list2cmdline([os.path.abspath(__file__),"--auto-sync-helper"])

    def _begin_auto_sync_task_change(self, enabled: bool, config: dict) -> None:
        if os.name!="nt":
            self.auto_sync_dialog_widgets["status"].configure(text=self.t("auto_sync_setup_failed",detail="Windows only")); return
        elevated=admin()
        if enabled and not elevated:
            self.auto_sync_dialog_widgets["status"].configure(text=self.t("auto_sync_admin_required")); return
        marker=os.path.join(tempfile.gettempdir(),f"tst_autosync_{os.getpid()}_{time.time_ns()}.status")
        script_path=marker+".ps1"
        xml_path=marker+".xml"
        task=AUTO_SYNC_TASK_NAME
        try:
            if enabled:
                executable,arguments=self._auto_sync_task_action()
                task_config = dict(config)
                # A packaged EXE can safely run as SYSTEM at boot. In source mode,
                # retain the interactive token because a per-user Python install may
                # not be accessible to Local System before sign-in.
                task_config["run_as_system"] = config.get("trigger_mode") == "boot" and bool(getattr(sys, "frozen", False))
                xml_data=build_auto_sync_task_xml(task_config,executable,arguments,APP_DIR,current_windows_user_sid())
                with open(xml_path,"wb") as xml_file: xml_file.write(xml_data)
                xml_arg=self._ps_quote(xml_path)
                task_arg=self._ps_quote(task)
                run_as_system = "$true" if task_config.get("run_as_system") else "$false"
                script=f"""$ErrorActionPreference = 'Stop'
try {{
  $schtasks = Join-Path $env:SystemRoot 'System32\\schtasks.exe'
  $taskArgs = @('/Create', '/TN', {task_arg}, '/XML', {xml_arg}, '/F')
  if ({run_as_system}) {{ $taskArgs += @('/RU', 'SYSTEM') }}
  $output = & $schtasks @taskArgs 2>&1
  $exitCode = $LASTEXITCODE
  if ($exitCode -ne 0) {{ throw (($output | Out-String).Trim() + ' (exit ' + $exitCode + ')') }}
  Set-Content -LiteralPath {self._ps_quote(marker)} -Value 'OK' -Encoding UTF8
}} catch {{
  Set-Content -LiteralPath {self._ps_quote(marker)} -Value ('ERROR:' + $_.Exception.Message) -Encoding UTF8
  exit 1
}}
"""
            else:
                task_arg=self._ps_quote(task)
                script=f"""$ErrorActionPreference = 'Stop'
try {{
  $scheduled = Get-ScheduledTask -TaskName {task_arg} -ErrorAction SilentlyContinue
  if ($null -ne $scheduled) {{ Unregister-ScheduledTask -InputObject $scheduled -Confirm:$false -ErrorAction Stop }}
  Set-Content -LiteralPath {self._ps_quote(marker)} -Value 'OK' -Encoding UTF8
}} catch {{
  Set-Content -LiteralPath {self._ps_quote(marker)} -Value ('ERROR:' + $_.Exception.Message) -Encoding UTF8
  exit 1
}}
"""
            with open(script_path,"w",encoding="utf-8-sig") as f: f.write(script)
            powershell=os.path.join(os.environ.get("SystemRoot",r"C:\Windows"),"System32","WindowsPowerShell","v1.0","powershell.exe")
            if not os.path.isfile(powershell): powershell="powershell.exe"
            startup_info=subprocess.STARTUPINFO() if hasattr(subprocess,"STARTUPINFO") else None
            if startup_info is not None:
                startup_info.dwFlags|=getattr(subprocess,"STARTF_USESHOWWINDOW",0); startup_info.wShowWindow=0
            if elevated:
                process=subprocess.Popen([powershell,"-NoProfile","-ExecutionPolicy","Bypass","-File",script_path],stdin=subprocess.DEVNULL,stdout=subprocess.DEVNULL,stderr=subprocess.DEVNULL,startupinfo=startup_info,creationflags=getattr(subprocess,"CREATE_NO_WINDOW",0))
                with _ACTIVE_PROCESSES_LOCK: _ACTIVE_PROCESSES.add(process)
            else:
                import ctypes
                launch_code=int(ctypes.windll.shell32.ShellExecuteW(None,"runas",powershell,subprocess.list2cmdline(["-NoProfile","-ExecutionPolicy","Bypass","-File",script_path]),None,0))
                if launch_code<=32: raise OSError(f"Windows elevation request failed (ShellExecute={launch_code})")
                process=None
            self.auto_sync_setup_pending={"marker":marker,"script":script_path,"xml":xml_path,"enabled":enabled,"config":config,"started":time.monotonic(),"process":process}
            self.auto_sync_dialog_widgets["save"].configure(state="disabled")
            self.auto_sync_dialog_widgets["status"].configure(text=self.t("auto_sync_setup_wait"))
            self.after(300,self._poll_auto_sync_task_change)
        except Exception as exc:
            if enabled:
                try: set_auto_sync_startup(False)
                except Exception as rollback_exc: _raw_log("app_unexpected",f"Startup registration rollback failed: {rollback_exc}")
            for path in (marker,script_path,xml_path):
                try:
                    if os.path.exists(path): os.remove(path)
                except OSError: pass
            self.auto_sync_dialog_widgets["status"].configure(text=self.t("auto_sync_setup_failed",detail=str(exc)))

    def _poll_auto_sync_task_change(self) -> None:
        pending=self.auto_sync_setup_pending
        if not pending or self.closing: return
        marker=pending["marker"]
        if os.path.isfile(marker):
            try: content=open(marker,"r",encoding="utf-8-sig").read().strip()
            except OSError as exc: content="ERROR:"+str(exc)
            self._finish_auto_sync_task_change(content); return
        process=pending.get("process")
        if process is not None and process.poll() is not None:
            self._finish_auto_sync_task_change(f"ERROR:PowerShell exited with code {process.returncode}"); return
        if time.monotonic()-pending["started"]>90:
            self._finish_auto_sync_task_change("ERROR:Task Scheduler operation timed out"); return
        self.after(300,self._poll_auto_sync_task_change)

    def _finish_auto_sync_task_change(self, content: str) -> None:
        pending=self.auto_sync_setup_pending or {}
        for path in (pending.get("marker"),pending.get("script"),pending.get("xml")):
            try:
                if path and os.path.exists(path): os.remove(path)
            except OSError: pass
        process=pending.get("process")
        if process is not None:
            with _ACTIVE_PROCESSES_LOCK: _ACTIVE_PROCESSES.discard(process)
            try:
                if process.poll() is None: process.terminate()
            except Exception: pass
        self.auto_sync_setup_pending=None
        enabled=bool(pending.get("enabled"))
        config=pending.get("config",{})
        if not content.startswith("OK"):
            if enabled:
                try: set_auto_sync_startup(False)
                except Exception as rollback_exc: _raw_log("app_unexpected",f"Startup registration rollback failed: {rollback_exc}")
            detail=content.removeprefix("ERROR:") or "UAC approval was cancelled or Task Scheduler returned an error"
            self.auto_sync_dialog_widgets["status"].configure(text=self.t("auto_sync_setup_failed",detail=detail))
            self.auto_sync_dialog_widgets["save"].configure(state="normal")
            return
        try:
            if enabled: set_auto_sync_startup(True)
            else: set_auto_sync_startup(False)
        except Exception as exc:
            self.auto_sync_dialog_widgets["status"].configure(text=self.t("auto_sync_setup_failed",detail=str(exc)))
            self.auto_sync_dialog_widgets["save"].configure(state="normal"); return

        self.settings["auto_sync_enabled"]=enabled
        self.settings["auto_sync_frequency"]=config.get("frequency","daily")
        self.settings["auto_sync_trigger_mode"]=config.get("trigger_mode","schedule")
        self.settings["auto_sync_start_date"]=config.get("start_date",_default_auto_sync_start_values()[0])
        self.settings["auto_sync_start_time"]=config.get("start_time",_default_auto_sync_start_values()[1])
        self.settings["auto_sync_weekdays"]=config.get("weekdays",["Monday"])
        self.settings["auto_sync_month"]=int(config.get("month",1))
        self.settings["auto_sync_month_day"]=int(config.get("month_day",1))
        self.settings["auto_sync_month_calendar"]=config.get("month_calendar", "gregorian")
        self.settings["auto_sync_days_interval"]=int(config.get("days_interval",1))
        self.settings["auto_sync_weeks_interval"]=int(config.get("weeks_interval",1))
        self.settings["auto_sync_expiry_date"]=config.get("expiry_date","")
        self.settings["auto_sync_repeat_count"]=int(config.get("repeat_count",0))
        self.settings["auto_sync_run_count"]=0 if enabled else int(self.settings.get("auto_sync_run_count",0))
        # Keep legacy interval keys for older builds reading the same preferences.
        self.settings["auto_sync_minutes"]=0; self.settings["auto_sync_hours"]=0; self.settings["auto_sync_days"]=1
        self.settings["auto_sync_last_notice_id"]=""
        self.auto_sync_last_result_id=""
        if os.path.isfile(AUTO_SYNC_RESULT_PATH):
            try: os.remove(AUTO_SYNC_RESULT_PATH)
            except OSError as exc: _raw_log("app_unexpected",f"Automatic sync result reset failed: {exc}")
        self._save_preferences()
        self.auto_sync_dialog_original=self._auto_sync_dialog_state()
        self._refresh_auto_sync_status(); self._refresh_tray_menu()
        if enabled:
            if self.auto_sync_watch_after_id is not None:
                try: self.after_cancel(self.auto_sync_watch_after_id)
                except tk.TclError: pass
            self.auto_sync_watch_after_id=self.after(500,self._poll_auto_sync_result)
        elif self.auto_sync_watch_after_id is not None:
            try: self.after_cancel(self.auto_sync_watch_after_id)
            except tk.TclError: pass
            self.auto_sync_watch_after_id=None
        self._close_auto_sync_dialog()
        self._message("info",self.t("settings_saved"),"auto_sync_title")

    def _read_auto_sync_dialog_config(self) -> dict:
        values=self._auto_sync_dialog_state()
        enabled=bool(values["enabled"])
        frequency=values["frequency"]
        trigger_mode=values["trigger_mode"]
        try:
            start_date_value = self._auto_sync_parse_date(values["start_date"])
        except ValueError:
            raise ValueError(self.t("auto_sync_invalid_date"))
        try:
            start_time_value = dt.datetime.strptime(_calendar_ascii_digits(values["start_time"].strip()), "%H:%M").time()
        except ValueError:
            raise ValueError(self.t("auto_sync_invalid_time"))
        start_dt = dt.datetime.combine(start_date_value, start_time_value)
        expiry_date = ""
        if values["expiry_enabled"]:
            try:
                expiry = self._auto_sync_parse_date(values["expiry_date"])
                expiry_date = expiry.isoformat()
            except ValueError:
                raise ValueError(self.t("auto_sync_invalid_date"))
            if expiry < start_dt.date(): raise ValueError(self.t("auto_sync_expiry_before_start"))
        try: repeat_count=int(values["repeat_count"])
        except (TypeError,ValueError): raise ValueError(self.t("auto_sync_count_invalid"))
        if not 0<=repeat_count<=99999: raise ValueError(self.t("auto_sync_count_invalid"))
        weekdays=values["weekdays"]
        if trigger_mode=="schedule" and frequency=="weekly" and not weekdays:
            raise ValueError(self.t("auto_sync_weekday_required"))
        try:
            month = int(values.get("month_native", values["month"]))
            month_day = int(values.get("month_day_native", values["month_day"]))
            month_calendar = str(values.get("month_calendar", self._auto_sync_calendar_kind()))
            if month_calendar not in ("jalali", "gregorian"):
                raise ValueError
        except (TypeError, ValueError):
            raise ValueError(self.t("auto_sync_month_day_invalid"))
        try: days_interval=int(values.get("days_interval", 1)); weeks_interval=int(values.get("weeks_interval", 1))
        except (TypeError,ValueError): raise ValueError(self.t("auto_sync_month_day_invalid"))
        if not 1 <= days_interval <= 365 or not 1 <= weeks_interval <= 52:
            raise ValueError(self.t("auto_sync_month_day_invalid"))
        if not 1 <= month <= 12:
            raise ValueError(self.t("auto_sync_month_day_invalid"))
        if month_calendar == "jalali":
            maximum_day = 31 if month <= 6 else 30
        else:
            maximum_day = (31, 29, 31, 30, 31, 30, 31, 31, 30, 31, 30, 31)[month - 1]
        if not 1 <= month_day <= maximum_day:
            raise ValueError(self.t("auto_sync_month_day_invalid"))
        if enabled and trigger_mode=="schedule" and frequency=="once" and start_dt<=dt.datetime.now():
            raise ValueError(self.t("auto_sync_invalid_time"))
        return {"enabled":enabled,"frequency":frequency,"trigger_mode":trigger_mode,"start_date":start_dt.date().isoformat(),
                "start_time":start_dt.strftime("%H:%M"),"expiry_date":expiry_date,"repeat_count":repeat_count,
                "weekdays":weekdays,"month":month,"month_day":month_day,"month_calendar":month_calendar,
                "days_interval":days_interval,"weeks_interval":weeks_interval}

    def _apply_auto_sync_dialog(self) -> None:
        try: config=self._read_auto_sync_dialog_config()
        except Exception as exc:
            self.auto_sync_dialog_widgets["status"].configure(text=str(exc)); return
        current_enabled=bool(self.settings.get("auto_sync_enabled",False))
        current_config={
            "frequency":self.settings.get("auto_sync_frequency","daily"),"trigger_mode":self.settings.get("auto_sync_trigger_mode","schedule"),
            "start_date":self.settings.get("auto_sync_start_date"),"start_time":self.settings.get("auto_sync_start_time"),
            "expiry_date":self.settings.get("auto_sync_expiry_date",""),"repeat_count":int(self.settings.get("auto_sync_repeat_count",0)),
            "weekdays":self.settings.get("auto_sync_weekdays",["Monday"]),"month":int(self.settings.get("auto_sync_month",1)),
            "month_day":int(self.settings.get("auto_sync_month_day",1)),"month_calendar":self.settings.get("auto_sync_month_calendar","gregorian"),
            "days_interval":int(self.settings.get("auto_sync_days_interval",1)), "weeks_interval":int(self.settings.get("auto_sync_weeks_interval",1))}
        next_config={key:config[key] for key in current_config}
        if current_enabled==config["enabled"] and current_config==next_config:
            self._close_auto_sync_dialog(); return
        if not config["enabled"] and not current_enabled:
            self.settings.update({
                "auto_sync_frequency":config["frequency"],"auto_sync_trigger_mode":config["trigger_mode"],
                "auto_sync_start_date":config["start_date"],"auto_sync_start_time":config["start_time"],
                "auto_sync_expiry_date":config["expiry_date"],"auto_sync_repeat_count":config["repeat_count"],
                "auto_sync_weekdays":config["weekdays"],"auto_sync_month":config["month"],"auto_sync_month_day":config["month_day"],
                "auto_sync_month_calendar":config["month_calendar"],
                "auto_sync_days_interval":config["days_interval"],"auto_sync_weeks_interval":config["weeks_interval"]})
            self._save_preferences(); self._refresh_auto_sync_status(); self._refresh_tray_menu(); self._close_auto_sync_dialog(); return
        self._begin_auto_sync_task_change(config["enabled"],config)

    def _start_auto_sync_runtime(self) -> None:
        if self.closing:
            return
        if self.auto_sync_start_hidden and self.tray_icon is not None:
            try:
                self.iconify()
                self.after_idle(self._minimize_to_tray)
            except tk.TclError as exc:
                _raw_log("app_unexpected", f"Startup-to-tray failed: {exc}")
        self._refresh_auto_sync_status()
        self._refresh_tray_menu()

    def _poll_auto_sync_result(self) -> None:
        # Always inspect one pending helper result, even if a one-shot/count-limited
        # task already disabled auto-sync before the user's desktop session started.
        if self.closing:
            self.auto_sync_watch_after_id = None
            return
        if os.path.isfile(AUTO_SYNC_RESULT_PATH):
            try:
                with open(AUTO_SYNC_RESULT_PATH, "r", encoding="utf-8") as result_file:
                    result = json.load(result_file)
                result_id = str(result.get("id", ""))
                notified_by_helper = bool(result.get("notified_by_helper", False))
                if result_id and result_id != self.auto_sync_last_result_id:
                    self.auto_sync_last_result_id = result_id
                    self.settings["auto_sync_last_notice_id"] = result_id
                    # The helper process persists the run counter independently. Refresh
                    # these two fields before saving the notification id so a stale GUI
                    # copy cannot reset the counter and defeat the configured run limit.
                    try:
                        persisted = load_settings()
                        self.settings["auto_sync_run_count"] = int(persisted.get("auto_sync_run_count", self.settings.get("auto_sync_run_count", 0)))
                        self.settings["auto_sync_enabled"] = bool(persisted.get("auto_sync_enabled", self.settings.get("auto_sync_enabled", False)))
                    except Exception as refresh_exc:
                        _raw_log("app_unexpected", f"Could not refresh automatic-sync counter: {refresh_exc}")
                    if result.get("auto_sync_disabled_after_run"):
                        self.settings["auto_sync_enabled"] = False
                        try: set_auto_sync_startup(False)
                        except Exception as cleanup_exc: _raw_log("app_unexpected", f"Auto-sync startup removal after limit failed: {cleanup_exc}")
                    self._save_preferences()
                    self._refresh_auto_sync_status(); self._refresh_tray_menu()
                    if not notified_by_helper:
                        self._notify_auto_sync_result(result)
            except (OSError, json.JSONDecodeError, AttributeError, TypeError) as exc:
                _raw_log("app_unexpected", f"Reading automatic sync result failed: {exc}")
        if self.settings.get("auto_sync_enabled", False):
            try:
                self.auto_sync_watch_after_id = self.after(2500, self._poll_auto_sync_result)
            except tk.TclError:
                self.auto_sync_watch_after_id = None
        else:
            self.auto_sync_watch_after_id = None

    def _notify_auto_sync_result(self, result: dict) -> None:
        if result.get("ok"):
            message = self.t("auto_sync_success_notification", host=result.get("host") or "-")
        else:
            detail = result.get("error_detail") or result.get("error_key") or "-"
            if result.get("error_key") == "auto_sync_no_server":
                detail = self.t("auto_sync_no_server")
            message = self.t("auto_sync_failure_notification", host=result.get("host") or "-", detail=detail)
        try:
            if self.tray_icon is not None:
                direction_mark = "\u200f" if self.language == "fa" else "\u200e"
                self.tray_icon.notify(direction_mark + message, direction_mark + self.t("auto_sync_title"))
            elif not self.is_in_tray:
                self._message("info", message, "auto_sync_title")
        except Exception as exc:
            _raw_log("app_unexpected", f"Automatic sync notification display failed: {exc}")

    def _initialize_tray_icon(self) -> None:
        if self.closing or os.name != "nt" or self.tray_icon is not None:
            return
        try:
            import pystray
            from PIL import Image, ImageDraw
            icon_file = resource_path("timeserver.ico")
            if os.path.isfile(icon_file):
                with Image.open(icon_file) as source:
                    resampling = getattr(Image, "Resampling", Image)
                    tray_image = source.convert("RGBA").resize((64, 64), resampling.LANCZOS)
            else:
                tray_image = Image.new("RGBA", (64, 64), (35, 125, 65, 255))
                draw = ImageDraw.Draw(tray_image)
                draw.ellipse((12, 12, 52, 52), outline="white", width=4)
                draw.line((32, 32, 32, 19), fill="white", width=4)
                draw.line((32, 32, 43, 37), fill="white", width=4)

            menu = pystray.Menu(
                pystray.MenuItem(lambda item: self.t("tray_open"), self._tray_open_callback, default=True),
                pystray.MenuItem(lambda item: self.t("tray_language"), self._tray_language_callback),
                pystray.MenuItem(lambda item: self._auto_sync_tray_label(), self._tray_auto_sync_callback),
                pystray.Menu.SEPARATOR,
                pystray.MenuItem(lambda item: self.t("tray_exit"), self._tray_exit_callback),
            )
            self.tray_icon = pystray.Icon("TimeServerTester", tray_image, self.t("window_title"), menu)
            # On Windows this integrates pystray with Tk without running a busy polling loop.
            self.tray_icon.run_detached()
        except Exception as exc:
            self.tray_icon = None
            _raw_log("app_unexpected", f"Tray initialization failed: {exc}")

    def _run_on_tk_thread(self, callback) -> None:
        if self.closing:
            return
        try:
            self.after(0, callback)
        except tk.TclError:
            pass

    def _tray_open_callback(self, _icon, _item) -> None:
        self._run_on_tk_thread(self.show_from_tray)

    def _tray_language_callback(self, _icon, _item) -> None:
        self._run_on_tk_thread(self.toggle_language)

    def _tray_auto_sync_callback(self, _icon, _item) -> None:
        def open_panel():
            self.show_from_tray()
            self.after(120, self.open_auto_sync_dialog)
        self._run_on_tk_thread(open_panel)

    def _tray_exit_callback(self, _icon, _item) -> None:
        self._run_on_tk_thread(self.close)

    def _refresh_tray_menu(self) -> None:
        if self.tray_icon is None:
            return
        try:
            self.tray_icon.title = f"{self.t('window_title')} v{APP_VERSION}"
            self.tray_icon.update_menu()
            self._refresh_auto_sync_status()
        except Exception as exc:
            _raw_log("app_unexpected", f"Tray menu update failed: {exc}")

    def _poll_activation_signal(self) -> None:
        """Handle a second launch request without creating a second UI process."""
        self.activation_poll_after_id = None
        if self.closing:
            return
        handle = _SINGLE_INSTANCE_ACTIVATION_EVENT_HANDLE
        if handle and os.name == "nt":
            try:
                import ctypes
                kernel32 = ctypes.WinDLL("kernel32", use_last_error=True)
                kernel32.WaitForSingleObject.argtypes = [ctypes.c_void_p, ctypes.c_uint]
                kernel32.WaitForSingleObject.restype = ctypes.c_uint
                kernel32.ResetEvent.argtypes = [ctypes.c_void_p]
                kernel32.ResetEvent.restype = ctypes.c_bool
                wait_result = kernel32.WaitForSingleObject(handle, 0)
                if wait_result == 0:  # WAIT_OBJECT_0
                    kernel32.ResetEvent(handle)
                    self.show_from_tray()
            except Exception as exc:
                _raw_log("app_unexpected", f"Single-instance activation signal failed: {exc}")
        try:
            self.activation_poll_after_id = self.after(500, self._poll_activation_signal)
        except tk.TclError:
            self.activation_poll_after_id = None

    def _remember_window_state(self, event) -> None:
        if event.widget is not self or self.closing:
            return
        try:
            current = self.state()
            if current in ("normal", "zoomed"):
                self.previous_window_state = current
        except tk.TclError:
            pass

    def _on_unmap(self, event) -> None:
        if event.widget is not self or self.closing:
            return
        try:
            if self.state() == "iconic":
                self.after_idle(self._minimize_to_tray)
        except tk.TclError:
            pass

    def _minimize_to_tray(self) -> None:
        if self.closing or self.state() != "iconic":
            return
        # If tray initialization failed, keep the normal minimized taskbar button
        # rather than hiding the application with no way to restore it.
        if self.tray_icon is None:
            return
        self.is_in_tray = True
        for attr in ("pulse_after_id", "system_theme_after_id"):
            after_id = getattr(self, attr, None)
            if after_id:
                try:
                    self.after_cancel(after_id)
                except tk.TclError:
                    pass
                setattr(self, attr, None)
        try:
            self.withdraw()
        except tk.TclError:
            pass

    def show_from_tray(self) -> None:
        if self.closing:
            return
        self.is_in_tray = False
        try:
            self.deiconify()
            target_state = self.previous_window_state if self.previous_window_state in ("normal", "zoomed") else "normal"
            self.state(target_state)
            self.update_idletasks()
            self.lift()
            self.focus_force()
        except tk.TclError:
            return
        self._schedule_pulse()
        self._schedule_system_theme_check()
        if self.worker_running or self.sync_in_progress or not self.events.empty():
            self._ensure_polling()
        if self.pending_update_release:
            self.after(120, lambda: self._open_update_offer(
                self.pending_update_release, self.pending_update_asset, self.pending_update_checksum_asset
            ) if not self.closing else None)

    def _save_preferences(self) -> None:
        self.settings["language"] = self.language
        self.settings["theme"] = self.theme_mode
        self.settings["concurrency"] = min(20, max(1, int(self.settings.get("concurrency", 20))))
        self.settings["internet_concurrency"] = min(20, max(1, int(self.settings.get("internet_concurrency", 20))))
        self.settings["main_window_percent"] = min(100, max(50, int(self.settings.get("main_window_percent", 75))))
        self.settings["internet_window_percent"] = min(100, max(50, int(self.settings.get("internet_window_percent", 80))))
        self.settings["auto_sync_minutes"] = min(59, max(0, int(self.settings.get("auto_sync_minutes", 0))))
        self.settings["auto_sync_hours"] = min(23, max(0, int(self.settings.get("auto_sync_hours", 0))))
        self.settings["auto_sync_days"] = min(31, max(0, int(self.settings.get("auto_sync_days", 1))))
        self.settings["auto_sync_enabled"] = bool(self.settings.get("auto_sync_enabled", False))
        save_settings(self.settings)

    def toggle_language(self) -> None:
        self.language = "en" if self.language == "fa" else "fa"
        self._save_preferences()
        self.apply_language()
        self._refresh_tray_menu()

    def cycle_theme(self) -> None:
        order = ("system", "light", "dark")
        index = order.index(self.theme_mode) if self.theme_mode in order else 0
        self.theme_mode = order[(index + 1) % len(order)]
        self._save_preferences()
        self.apply_theme(save=False)
        self.apply_language()

    def apply_theme(self, save: bool = False) -> None:
        mode = detect_windows_theme() if self.theme_mode == "system" else self.theme_mode
        self.applied_theme = mode
        if mode == "dark":
            self.colors = {
                "bg": "#1b222b", "surface": "#252e39", "field": "#202832", "fg": "#e7edf3",
                "muted": "#aab5c2", "border": "#3b4653", "heading": "#303b48",
                "stripe": "#293440", "plain": "#222b35", "select": "#315f8a",
                "select_fg": "#ffffff", "green": "#7bd69b", "red": "#ff9292",
                "guide1": "#715b24", "guide2": "#94742a", "button_fg": "#f4f6f8",
            }
        else:
            self.colors = {
                "bg": "#f3f5f7", "surface": "#ffffff", "field": "#ffffff", "fg": "#20252b",
                "muted": "#626d78", "border": "#d4d8dd", "heading": "#e9edf2",
                "stripe": "#f1f3f5", "plain": "#ffffff", "select": "#a9ccf5",
                "select_fg": "#102a43", "green": "#176b35", "red": "#a32626",
                "guide1": "#fff0ad", "guide2": "#ffe08a", "button_fg": "#20252b",
            }
        c = self.colors
        try:
            self.configure(background=c["bg"])
            self.style.configure("TFrame", background=c["bg"])
            self.style.configure("TLabel", background=c["bg"], foreground=c["fg"])
            self.style.configure("TButton", background=c["surface"], foreground=c["fg"], padding=(9, 5))
            self.style.map("TButton", background=[("active", c["heading"]), ("disabled", c["bg"])], foreground=[("disabled", c["muted"])])
            self.style.configure("Guided.TButton", background=c["guide1"], foreground=c["button_fg"], padding=(10, 6), borderwidth=2)
            self.style.map("Guided.TButton", background=[("active", c["guide2"]), ("!disabled", c["guide1"])])
            self.style.configure("TEntry", fieldbackground=c["field"], foreground=c["fg"], insertcolor=c["fg"], bordercolor=c["border"])
            self.style.configure(
                "Treeview", background=c["plain"], fieldbackground=c["plain"],
                foreground=c["fg"], borderwidth=1, relief="flat",
                bordercolor=c["border"], lightcolor=c["border"], darkcolor=c["border"],
            )
            self.style.configure(
                "Treeview.Heading", background=c["heading"], foreground=c["fg"],
                borderwidth=1, relief="flat", bordercolor=c["border"],
                lightcolor=c["border"], darkcolor=c["border"], padding=(7, 4),
            )
            self.style.map("Treeview", background=[("selected", c["select"])], foreground=[("selected", c["select_fg"])])
            self.tree.tag_configure("ok", foreground=c["green"])
            self.tree.tag_configure("bad", foreground=c["red"])
            self.tree.tag_configure("stripe", background=c["stripe"])
            self.tree.tag_configure("plain", background=c["plain"])
            if hasattr(self, "bar"):
                self.bar.set_palette(c)
            self.menu_obj.configure(bg=c["surface"], fg=c["fg"], activebackground=c["select"], activeforeground=c["select_fg"], disabledforeground=c["muted"], borderwidth=1)
            self._style_custom_menu_bar()
        except (tk.TclError, AttributeError):
            pass
        self._schedule_flag_redraw()
        self._refresh_auto_sync_status()
        if save:
            self._save_preferences()
        if self.theme_mode == "system":
            self._schedule_system_theme_check()
        elif self.system_theme_after_id is not None:
            try:
                self.after_cancel(self.system_theme_after_id)
            except tk.TclError:
                pass
            self.system_theme_after_id = None
        self._schedule_pulse()

    def _schedule_pulse(self) -> None:
        if self.pulse_after_id is not None:
            try:
                self.after_cancel(self.pulse_after_id)
            except tk.TclError:
                pass
            self.pulse_after_id = None
        if self.guide_target and not self.closing and not self.is_in_tray:
            self.pulse_after_id = self.after(650, self._pulse_guidance)

    def _pulse_guidance(self) -> None:
        self.pulse_after_id = None
        if self.closing or self.is_in_tray or not self.guide_target:
            return
        self.pulse_phase = not self.pulse_phase
        color = self.colors.get("guide2") if self.pulse_phase else self.colors.get("guide1")
        try:
            self.style.configure("Guided.TButton", background=color)
            self.stop_btn.configure(style="Guided.TButton" if self.worker_running and not self.worker_stop_requested else "TButton")
        except tk.TclError:
            pass
        self.pulse_after_id = self.after(650, self._pulse_guidance)

    def update_guidance(self, target: str | None) -> None:
        self.guide_target = target
        busy = self.worker_running or self.sync_in_progress or self.remote_download_in_progress
        stop_enabled = self.worker_running and not self.worker_stop_requested
        self.stop_btn.configure(
            text=self.t("force_stop_stopping") if self.worker_stop_requested else self.t("force_stop_test"),
            state="normal" if stop_enabled else "disabled",
            style="Guided.TButton" if stop_enabled else "TButton",
        )
        if target == "download":
            self.guidance_lbl.configure(text=self.t("need_import"))
        elif target == "import":
            self.guidance_lbl.configure(text=self.t("need_import"))
        elif target == "start":
            self.guidance_lbl.configure(text=self.t("file_loaded_info"))
        else:
            self.guidance_lbl.configure(text="")
        self._schedule_pulse()

    def _schedule_system_theme_check(self) -> None:
        if self.closing or self.is_in_tray or self.theme_mode != "system" or self.system_theme_after_id is not None:
            return
        self.system_theme_after_id = self.after(SYSTEM_THEME_CHECK_MS, self._check_system_theme)

    def _check_system_theme(self) -> None:
        self.system_theme_after_id = None
        if self.closing or self.is_in_tray:
            return
        if self.theme_mode == "system":
            new_theme = detect_windows_theme()
            if new_theme != self.applied_theme:
                self.apply_theme(save=False)
            self._schedule_system_theme_check()

    def apply_language(self) -> None:
        lang = self.language
        align = "e" if lang == "fa" else "w"
        justify = "right" if lang == "fa" else "left"
        self.title(f"{self.t('window_title')} v{APP_VERSION}")
        self.title_label.configure(text=self.t("window_title"))
        self.version_label.configure(text=self.t("version", version=APP_VERSION))
        self.stop_btn.configure(text=self.t("force_stop_stopping") if self.worker_stop_requested else self.t("force_stop_test"))
        self.admin_lbl.configure(
            text=self.t("admin") if admin() else self.t("not_admin"),
            foreground=self.colors.get("green") if admin() else ("#c58a38" if self.applied_theme == "dark" else "#a15c00"),
        )
        self.file_lbl.configure(anchor=align, justify=justify)
        self.admin_lbl.configure(anchor=align, justify=justify)
        self.stats.configure(anchor=align, justify=justify)
        self.guidance_lbl.configure(anchor=align, justify=justify)
        self.bar.set_direction(lang)
        self.bar.set_palette(self.colors)
        self.filter_title_lbl.configure(text=self.t("filter_title"), anchor=align)
        self.filter_clear_btn.configure(text=self.t("filter_clear"))
        for key, label in self.filter_labels.items():
            label.configure(text=self.t("col_" + key), anchor=align)
            self.filter_entries[key].configure(justify=justify)
        self.column_titles = {column: self.t("col_" + column) for column in COLS}
        for column in COLS:
            heading_text = "" if column == "flag" else self.column_titles[column]
            self.tree.heading(column, text=heading_text, anchor="center" if column == "flag" else align)
        self.tree.configure(displaycolumns=RTL_DISPLAY_COLUMNS if lang == "fa" else LTR_DISPLAY_COLUMNS)
        if lang == "fa":
            for key, column in (("description", 0), ("country", 1), ("stratum", 2), ("server", 3)):
                self.filter_groups[key].grid_configure(row=0, column=column, sticky="ew", padx=3)
            self.filter_tools.grid_configure(row=0, column=4, sticky="e", padx=(7, 0))
            self.y_scroll.grid_configure(row=0, column=0)
            self.tree.grid_configure(row=0, column=1)
            self.x_scroll.grid_configure(row=1, column=1)
            self.title_label.pack_configure(side="right")
            self.version_label.pack_configure(side="right")
            self.actions.pack_configure(side="left")
            self.info.pack_configure(anchor="e")
            # Pack each information/status row in the same logical direction:
            # the primary item starts at the right edge, following items flow left.
            self.file_lbl.pack_configure(side="right", anchor="e")
            self.admin_lbl.pack_configure(side="right", anchor="e")
            self.stats.pack_configure(anchor="e")
            self.guidance_lbl.pack_configure(anchor="e")
            self.footer_lbl.pack_configure(side="right", anchor="e")
            self.network_status_lbl.pack_configure(side="right", anchor="e")
            self.auto_sync_status_lbl.pack_configure(side="right", anchor="e")
        else:
            self.filter_tools.grid_configure(row=0, column=0, sticky="w", padx=(0, 7))
            for key, column in (("server", 1), ("stratum", 2), ("country", 3), ("description", 4)):
                self.filter_groups[key].grid_configure(row=0, column=column, sticky="ew", padx=3)
            self.y_scroll.grid_configure(row=0, column=2)
            self.tree.grid_configure(row=0, column=1)
            self.x_scroll.grid_configure(row=1, column=1)
            self.title_label.pack_configure(side="left")
            self.version_label.pack_configure(side="left")
            self.actions.pack_configure(side="right")
            self.file_lbl.pack_configure(side="left", anchor="w")
            self.admin_lbl.pack_configure(side="left", anchor="w")
            self.stats.pack_configure(anchor="w")
            self.guidance_lbl.pack_configure(anchor="w")
            self.footer_lbl.pack_configure(side="left", anchor="w")
            self.network_status_lbl.pack_configure(side="left", anchor="w")
            self.auto_sync_status_lbl.pack_configure(side="left", anchor="w")
        self.footer_lbl.configure(text=self.t("footer_sync"), anchor=align, justify=justify)
        self.network_status_lbl.configure(anchor=align, justify=justify)
        self.auto_sync_status_lbl.configure(anchor=align, justify=justify)
        self._refresh_auto_sync_status()
        self.menu_obj.entryconfigure(0, label=self.t("sync_menu"))
        self.menu_obj.entryconfigure(1, label=self.t("copy_one_menu"))
        self.menu_obj.entryconfigure(2, label=self.t("copy_healthy_menu"))
        self.menu_obj.entryconfigure(3, label=self.t("copy_table_menu"))
        self._update_file_label()
        self.stats_update()
        self.apply_filters()
        self._refresh_all_rows()
        self.update_filter_count(len(self.tree.get_children("")))
        if self.guide_target in ("import", "download"):
            self.guidance_lbl.configure(text=self.t("need_import"))
        elif self.guide_target == "start":
            self.guidance_lbl.configure(text=self.t("file_loaded_info"))
        if self.network_check_in_progress:
            self.network_status_lbl.configure(text=self.t("network_checking"), foreground="#c58a38")
        elif self.network_status_ok is not None:
            self.network_status_lbl.configure(
                text=self.t("network_ok") if self.network_status_ok else self.t("network_bad"),
                foreground=self.colors.get("green") if self.network_status_ok else self.colors.get("red"),
            )
        # Update directional alignment for labels in currently open modal windows.
        try:
            self.style.configure("TButton", anchor=align)
            self.style.configure("Guided.TButton", anchor=align)
        except tk.TclError:
            pass
        self._set_direction_recursive(self, align, justify)
        self._refresh_about_dialog_labels()
        self._refresh_update_dialog_labels()
        self._refresh_update_offer_dialog()
        self._refresh_settings_dialog_labels()
        self._refresh_auto_sync_dialog_labels()
        self._refresh_remote_dialog_labels()
        self._refresh_network_test_dialog_text()
        self._schedule_network_gridlines()
        self._refresh_tray_menu()
        self._build_menu_bar()
        self._schedule_flag_redraw()

    def _set_direction_recursive(self, widget, anchor: str, justify: str) -> None:
        """Apply RTL/LTR alignment to every supported widget in a window tree.

        Widgets may declare ``_tts_direction_exception = 'ltr'`` (About app name
        and repository link). Internet table URL/category cells are the only
        per-column exceptions; their localized headings keep the normal direction.
        """
        try:
            exception = getattr(widget, "_tts_direction_exception", None)
            local_anchor = "w" if exception == "ltr" else anchor
            local_justify = "left" if exception == "ltr" else justify

            if isinstance(widget, (ttk.Label, tk.Label, tk.Message)):
                try:
                    text_value = str(widget.cget("text"))
                except tk.TclError:
                    text_value = ""
                if text_value not in ("✓", "✖", "⚠", "ⓘ", "?"):
                    widget.configure(anchor=local_anchor, justify=local_justify)
                else:
                    widget.configure(anchor="center", justify="center")
                self._set_pack_anchor(widget, local_anchor)

            elif isinstance(widget, (ttk.Entry, tk.Entry, ttk.Combobox, ttk.Spinbox, tk.Spinbox)):
                if not getattr(widget, "_tts_keep_center", False):
                    widget.configure(justify=local_justify)

            elif isinstance(widget, ttk.Checkbutton):
                widget.configure(style="RTL.TCheckbutton" if anchor == "e" else "TCheckbutton")
                self._set_pack_anchor(widget, local_anchor)

            elif isinstance(widget, ttk.Radiobutton):
                widget.configure(style="RTL.TRadiobutton" if anchor == "e" else "TRadiobutton")
                self._set_pack_anchor(widget, local_anchor)

            elif isinstance(widget, ttk.Button):
                self._set_pack_anchor(widget, local_anchor)

            elif isinstance(widget, ttk.LabelFrame):
                widget.configure(labelanchor="ne" if exception != "ltr" and anchor == "e" else "nw")

            elif isinstance(widget, tk.Listbox):
                widget.configure(justify=local_justify)

            elif isinstance(widget, tk.Text):
                tag_name = "__tts_locale_direction"
                widget.tag_configure(tag_name, justify=local_justify)
                widget.tag_add(tag_name, "1.0", "end-1c")

            elif isinstance(widget, tk.Menubutton):
                widget.configure(anchor=local_anchor, justify=local_justify)
                self._set_pack_anchor(widget, local_anchor)

            elif isinstance(widget, tk.Menu):
                widget.configure(justify=local_justify)

            elif isinstance(widget, ttk.Treeview):
                if widget is self.network_tree:
                    for column in getattr(self, "network_tree_columns", ()):
                        if column in ("url", "category"):
                            widget.column(column, anchor="w")
                        elif column in ("no", "http", "elapsed", "result"):
                            widget.column(column, anchor="center")
                        else:
                            widget.column(column, anchor=local_anchor)
                        if column in ("no", "http", "elapsed", "result"):
                            widget.heading(column, anchor="center")
                        else:
                            widget.heading(column, anchor=anchor)
                elif widget is getattr(self, "tree", None):
                    for column in COLS:
                        if column in ("no", "latency", "stratum", "flag", "sync"):
                            cell_anchor = "center"
                        elif column == "server":
                            # NTP hostnames/IPs are LTR in both UI languages.
                            cell_anchor = "w"
                        else:
                            cell_anchor = local_anchor
                        heading_anchor = "center" if column == "flag" else anchor
                        widget.column(column, anchor=cell_anchor)
                        widget.heading(column, anchor=heading_anchor)

        except (tk.TclError, AttributeError, TypeError):
            pass

        try:
            for child in widget.winfo_children():
                self._set_direction_recursive(child, anchor, justify)
        except (tk.TclError, AttributeError):
            pass

    def _update_file_label(self) -> None:
        if self.file_path:
            self.file_lbl.configure(text=self.t("loaded_file", name=os.path.basename(self.file_path), count=len(self.servers)))
        else:
            self.file_lbl.configure(text=self.t("file_not_loaded"))

    def _country_text(self, country_data: dict | None) -> str:
        """Return only the localized country name; its flag is a separate image column."""
        if not country_data:
            return self.t("pending_country")
        if not isinstance(country_data, dict):
            return str(country_data)
        value = country_data.get(self.language) or country_data.get("en")
        if not value or value == "Unknown":
            value = self.t("unknown_country")
        return str(value)

    def _country_photo(self, country_data: dict | None):
        if not isinstance(country_data, dict):
            return ""
        code = str(country_data.get("code", "")).strip().upper()
        if not code:
            return ""
        if code not in self.flag_images:
            try:
                bitmap = render_country_flag(code)
                self.flag_images[code] = ImageTk.PhotoImage(bitmap, master=self) if bitmap is not None else None
            except Exception as exc:
                _raw_log("flag_icon_failed", f"{code}: {exc}")
                self.flag_images[code] = None
        return self.flag_images.get(code) or ""

    def _set_country_photo(self, item: str, country_data: dict | None) -> None:
        # Treeview supports per-row image only in its special #0 column. The app
        # paints the bitmap in the normal, independently positioned Flag column.
        self._schedule_flag_redraw()

    def _result_description(self, result: dict) -> str:
        if result.get("ok"):
            return self.t("ok")
        key = result.get("error_key") or "unknown_test_error"
        return self.err(key, detail=result.get("error_detail", ""))

    def _refresh_all_rows(self) -> None:
        if not hasattr(self, "tree"):
            return
        for host, result in self.results.items():
            item = self.iid_by_server.get(host)
            if not item:
                continue
            try:
                self.tree.set(item, "country", self._country_text(result.get("country")))
                self._set_country_photo(item, result.get("country"))
                self.tree.set(item, "description", self._result_description(result))
                self.tree.set(item, "sync", self.t("sync_action"))
            except tk.TclError:
                continue
        self._schedule_flag_redraw()

    def _message(self, kind: str, text: str, title_key: str | None = None, on_close=None) -> None:
        """Show a localized in-app message with the selected RTL/LTR direction."""
        title = self.t(title_key or ("error_title" if kind == "error" else "warning_title" if kind == "warning" else "info_title"))
        window = tk.Toplevel(self)
        window.title(title)
        window.transient(self)
        window.resizable(False, False)
        self._set_window_icon(window)
        frame = ttk.Frame(window, padding=18)
        frame.pack(fill="both", expand=True)
        icon_text = "✖" if kind == "error" else "⚠" if kind == "warning" else "ⓘ"
        icon_color = self.colors.get("red", "#b3261e") if kind == "error" else "#c58a38" if kind == "warning" else self.colors.get("fg", "#345")
        ttk.Label(frame, text=icon_text, foreground=icon_color, font=("Segoe UI Symbol", 22, "bold")).pack(pady=(0, 6))
        align = "e" if self.language == "fa" else "w"
        justify = "right" if self.language == "fa" else "left"
        ttk.Label(frame, text=text, wraplength=500, justify=justify, anchor=align).pack(fill="x", pady=(0, 12))
        closed = {"done": False}

        def finish():
            if closed["done"]:
                return
            closed["done"] = True
            try:
                window.grab_release()
                window.destroy()
            except tk.TclError:
                pass
            if callable(on_close):
                try:
                    on_close()
                except Exception as exc:
                    _raw_log("app_unexpected", f"Message close callback failed: {exc}")

        button = ttk.Button(frame, text=self.t("ok"), command=finish)
        button.pack(anchor="center")
        window.protocol("WM_DELETE_WINDOW", finish)
        window.bind("<Return>", lambda _event: (finish(), "break")[1])
        window.bind("<Escape>", lambda _event: (finish(), "break")[1])
        self.center_dialog(window, 540, 190)
        self._set_direction_recursive(window, align, justify)
        window.grab_set()
        window.lift()
        window.focus_force()
        button.focus_set()

    def _ask_yes_no(self, text: str) -> bool:
        """Localized modal confirmation dialog."""
        window = tk.Toplevel(self)
        window.title(self.t("warning_title"))
        window.transient(self)
        window.resizable(False, False)
        self._set_window_icon(window)
        frame = ttk.Frame(window, padding=18)
        frame.pack(fill="both", expand=True)
        align = "e" if self.language == "fa" else "w"
        justify = "right" if self.language == "fa" else "left"
        ttk.Label(frame, text="?", font=("Segoe UI", 24, "bold"), foreground="#c58a38").pack(pady=(0, 6))
        ttk.Label(frame, text=text, wraplength=480, justify=justify, anchor=align).pack(fill="x", pady=(0, 14))
        outcome = {"yes": False}
        buttons = ttk.Frame(frame)
        buttons.pack(anchor=align)
        side = "right" if self.language == "fa" else "left"
        ttk.Button(buttons, text=self.t("yes"), command=lambda: (outcome.__setitem__("yes", True), window.destroy())).pack(side=side, padx=5)
        ttk.Button(buttons, text=self.t("no"), command=window.destroy).pack(side=side, padx=5)
        self.center_dialog(window, 520, 200)
        self._set_direction_recursive(window, align, justify)
        window.protocol("WM_DELETE_WINDOW", window.destroy)
        window.bind("<Escape>", lambda _event: (window.destroy(), "break")[1])
        window.bind("<Alt-F4>", lambda _event: (window.destroy(), "break")[1])
        window.grab_set()
        window.lift()
        window.focus_force()
        self.wait_window(window)
        return outcome["yes"]

    def load(self) -> None:
        if self.worker_running or self.sync_in_progress or self.remote_download_in_progress:
            self._message("info", self.t("busy_import"))
            return
        path = filedialog.askopenfilename(
            parent=self, title=self.t("choose_server_file"),
            filetypes=[(self.t("text_files"), "*.txt"), (self.t("all_files"), "*.*")],
        )
        if not path:
            return
        try:
            hosts = parse_file(path)
            if not hosts:
                self._message("warning", self.err("file_empty"))
                return
            self.servers = hosts
            self.country_by_host.clear()
            self.country_catalog_by_code.clear()
            self.file_path = path
            self.results.clear()
            self.iid_server.clear()
            self.iid_by_server.clear()
            self.ordered_iids.clear()
            self.context_iid = None
            for item in self.tree.get_children(""):
                self.tree.delete(item)
            for variable in self.filter_vars.values():
                variable.set("")
            self.total = len(hosts)
            self.done = self.good = self.bad = 0
            self.test_finalized = False
            self.bar["value"] = 0
            self.stats_update()
            self.update_filter_count(0)
            self.update_guidance("start")
            self._update_file_label()
            self._schedule_flag_redraw()
            self.start()
        except Exception as exc:
            _raw_log("file_read_failed", str(exc))
            self._message("error", self.err("file_read_failed", detail=str(exc)))

    def start(self) -> None:
        if not self.servers:
            self._message("info", self.err("file_import_needed"))
            return
        if self.worker_running or self.sync_in_progress or self.remote_download_in_progress:
            self._message("info", self.t("busy_test"))
            return
        for item in self.tree.get_children(""):
            self.tree.delete(item)
        self.results.clear()
        self.iid_server.clear()
        self.iid_by_server.clear()
        self.ordered_iids.clear()
        self.context_iid = None
        self.total = len(self.servers)
        self.done = self.good = self.bad = 0
        self.workers_finished = 0
        self.next_server_index = 0
        self.test_finalized = False
        self.worker_stop_requested = False
        self.sort_reverse = {column: False for column in COLS}
        self.bar["value"] = 0
        self.stats_update()
        self.stop_event = threading.Event()
        self.worker_country_allowed_snapshot = dict(self.settings.get("country_allowed", {}))
        configured_workers = min(20, max(1, int(self.settings.get("concurrency", 20))))
        self.worker_count = min(configured_workers, max(1, self.total))
        self.worker_running = True
        self.update_guidance(None)
        self._ensure_polling()
        self.worker_threads = []
        for index in range(self.worker_count):
            thread = self._start_background_thread(self._test_worker, name=f"ntp-worker-{index + 1}")
            self.worker_threads.append(thread)

    def stop_test(self) -> None:
        """Force-stop active NTP test workers; in-flight requests finish at their own timeout."""
        if not self.worker_running or self.worker_stop_requested:
            return
        self.worker_stop_requested = True
        self.stop_event.set()
        self.update_guidance(None)
        self.guidance_lbl.configure(text=self.t("force_stop_stopping"))
        self._ensure_polling()

    def _post_event(self, event: tuple) -> bool:
        while not self.closing:
            try:
                self.events.put(event, timeout=0.2)
                return True
            except queue.Full:
                continue
        return False

    def _test_worker(self) -> None:
        try:
            while not self.stop_event.is_set():
                with self.server_index_lock:
                    if self.next_server_index >= len(self.servers):
                        break
                    host = self.servers[self.next_server_index]
                    self.next_server_index += 1
                # Identify protected-service hostnames locally before country
                # lookup. If this category is blocked, no DNS, geolocation or
                # NTP packet is sent for that server.
                if is_military_host(host):
                    country_data = military_country()
                else:
                    country_data = resolve_country(host, self.stop_event)
                if self.stop_event.is_set():
                    break
                if not self._post_event(("country", host, country_data)):
                    break
                if not self._country_is_allowed(country_data, self.worker_country_allowed_snapshot):
                    self._post_event(("test_skipped", host, country_data))
                    continue
                result = test_ntp(host, self.stop_event)
                result["country"] = country_data
                if self.stop_event.is_set() or not self._post_event(("test", result)):
                    break
        except Exception as exc:
            _raw_log("worker_failed", str(exc))
            self._post_event(("worker_error", str(exc)))
        finally:
            self._post_event(("worker_done",))

    def poll(self) -> None:
        if self.closing:
            return
        processed = 0
        while processed < 250:
            try:
                event = self.events.get_nowait()
            except queue.Empty:
                break
            processed += 1
            try:
                event_type = event[0]
                if event_type == "test":
                    self.add_result(event[1])
                elif event_type == "country":
                    self.update_country(event[1], event[2])
                elif event_type == "test_skipped":
                    self.total = max(0, self.total - 1)
                    self.bar["value"] = (self.done / self.total * 100) if self.total else 100
                    self.stats_update()
                elif event_type == "country_catalog_progress":
                    self._country_catalog_progress(event[1], event[2])
                elif event_type == "country_catalog_ready":
                    self.country_catalog_in_progress = False
                    self._build_country_filter_rows(event[1])
                elif event_type == "worker_done":
                    self.workers_finished += 1
                    if self.workers_finished >= self.worker_count:
                        was_stopped = self.worker_stop_requested
                        self.worker_running = False
                        self.worker_stop_requested = False
                        self.worker_threads.clear()
                        if not self.test_finalized:
                            self.test_finalized = True
                            if self.done:
                                self.sort_by_latency_best_first()
                            elif self.total == 0 and not was_stopped:
                                self._message("info", self.t("country_filter_none_allowed"))
                        self.update_guidance(None)
                elif event_type == "worker_error":
                    _raw_log("worker_failed", event[1])
                elif event_type == "sync":
                    self.sync_in_progress = False
                    self.sync_cancel_event = None
                    self.sync_thread = None
                    if not self.sync_dialog_dismissed:
                        self.sync_result(event[1], event[2])
                    self.sync_dialog_dismissed = False
                    self.update_guidance(None)
                elif event_type == "remote_loaded":
                    self._handle_remote_loaded(event[1], event[2])
                elif event_type == "remote_failed":
                    self.remote_download_in_progress = False
                    self.remote_download_thread = None
                    self.update_guidance("download" if not self.servers else "start")
                    self._message("error", self.err(event[1], detail=event[2]))
                    _raw_log(event[1], event[2])
                elif event_type == "network_status":
                    self.network_check_thread = None
                    self._apply_network_status(event[1])
                elif event_type == "network_test_row":
                    self._apply_network_test_row(event[1], event[2], event[3])
                elif event_type == "network_test_complete":
                    self._apply_network_test_complete(event[1], event[2], event[3], event[4])
                elif event_type == "update_download_ready":
                    self._finish_update_install(event[1], event[2], event[3])
                elif event_type == "update_download_failed":
                    self.update_download_in_progress = False
                    self.update_download_cancel_event = None
                    self.update_download_path = None
                    if not self.closing:
                        self._set_update_offer_status(self.t("update_failed", detail=event[1]), enable_install=True)
                        self._message("error", self.t("update_failed", detail=event[1]), "update_title")
            except Exception as exc:
                _raw_log("ui_event_failed", str(exc))
        if self.done >= self.total and self.total and not self.test_finalized:
            self.test_finalized = True
            self.sort_by_latency_best_first()
        elif self.view_dirty:
            self.apply_filters()
        if (self.worker_running or self.sync_in_progress or self.remote_download_in_progress
                or self.network_check_in_progress or self.network_test_in_progress
                or self.update_download_in_progress or not self.events.empty()):
            interval = 500 if self.is_in_tray else POLL_INTERVAL_MS
            self.poll_after_id = self.after(interval, self.poll)
        else:
            self.poll_after_id = None

    def _ensure_polling(self) -> None:
        if self.closing or self.poll_after_id is not None:
            return
        self.poll_after_id = self.after(POLL_INTERVAL_MS, self.poll)

    def add_result(self, result: dict) -> None:
        host = result["server"]
        result["description"] = self._result_description(result)
        if result.get("country") is None:
            result["country"] = None
        self.results[host] = result
        self.done += 1
        if result["ok"]:
            self.good += 1
            latency = f'{result["latency"]:.2f}'
            stratum = str(result["stratum"])
            status_tag = "ok"
        else:
            self.bad += 1
            latency = "—"
            stratum = "—"
            status_tag = "bad"
        item = self.tree.insert(
            "", "end",
            values=(self.done, host, latency, stratum, "", self._country_text(result.get("country")), result["description"], self.t("sync_action")),
            tags=(status_tag, "plain"),
        )
        self.iid_server[item] = host
        self.iid_by_server[host] = item
        self.ordered_iids.append(item)
        self.bar["value"] = self.done / self.total * 100 if self.total else 0
        self.stats_update()
        self.view_dirty = True
        self._schedule_flag_redraw()

    def update_country(self, host: str, country_data: dict) -> None:
        country_data = country_data or unknown_country()
        self.country_by_host[host] = country_data.copy() if isinstance(country_data, dict) else unknown_country()
        code = str(country_data.get("code", "")).strip().upper() if isinstance(country_data, dict) else ""
        if code == "MIL" or (len(code) == 2 and code.isascii() and code.isalpha()):
            self.country_catalog_by_code.setdefault(code, country_data.copy())
        item = self.iid_by_server.get(host)
        if not item:
            return
        self.results[host]["country"] = country_data
        try:
            self.tree.set(item, "country", self._country_text(self.results[host]["country"]))
            self._set_country_photo(item, self.results[host]["country"])
        except tk.TclError:
            return
        self.view_dirty = True
        self._schedule_flag_redraw()

    def stats_update(self) -> None:
        percent = self.done / self.total * 100 if self.total else (100 if self.worker_running is False and self.servers else 0)
        self.stats.configure(text=self.t("stats", total=self.total, done=self.done, percent=percent, good=self.good, bad=self.bad))

    def _renumber_visible_rows(self) -> None:
        visible = self.tree.get_children("")
        for number, item in enumerate(visible, start=1):
            self.tree.set(item, "no", number)
            host = self.iid_server.get(item, "")
            result = self.results.get(host, {})
            status_tag = "ok" if result.get("ok") else "bad"
            stripe_tag = "stripe" if number % 2 == 0 else "plain"
            self.tree.item(item, tags=(status_tag, stripe_tag))
        self.update_filter_count(len(visible))
        self._schedule_flag_redraw()

    def update_filter_count(self, visible: int) -> None:
        if hasattr(self, "filter_count"):
            self.filter_count.configure(text=self.t("filter_count", visible=visible, total=len(self.results)))

    def schedule_filter(self, *_args) -> None:
        if self.closing:
            return
        if self.filter_after_id is not None:
            try:
                self.after_cancel(self.filter_after_id)
            except tk.TclError:
                pass
        self.filter_after_id = self.after(FILTER_DELAY_MS, self.apply_filters)

    def clear_filters(self) -> None:
        for variable in self.filter_vars.values():
            variable.set("")
        self.apply_filters()

    def apply_filters(self) -> None:
        self.filter_after_id = None
        self.view_dirty = False
        if self.closing or not hasattr(self, "tree"):
            return
        filters = {key: variable.get().strip().casefold() for key, variable in self.filter_vars.items() if variable.get().strip()}
        visible_position = 0
        for item in self.ordered_iids:
            host = self.iid_server.get(item, "")
            record = self.results.get(host, {})
            country_data = record.get("country") or self.country_by_host.get(host)
            matches = self._country_is_allowed(country_data)
            for key, query in filters.items():
                if not matches:
                    break
                if key == "country":
                    value = self._country_text(country_data)
                elif key == "description":
                    value = self._result_description(record)
                else:
                    value = str(record.get(key, ""))
                if query not in value.casefold():
                    matches = False
                    break
            try:
                if matches:
                    self.tree.move(item, "", visible_position)
                    visible_position += 1
                else:
                    self.tree.detach(item)
            except tk.TclError:
                continue
        self._renumber_visible_rows()

    def _sort_key(self, item: str, column: str):
        host = self.iid_server.get(item, "")
        result = self.results.get(host, {})
        raw = self.tree.set(item, column)
        if column == "latency":
            latency = result.get("latency")
            return (latency is None, float(latency) if latency is not None else math.inf)
        if column == "no":
            try:
                return int(raw)
            except (TypeError, ValueError):
                return 0
        if column == "stratum":
            try:
                return (0, int(raw))
            except (TypeError, ValueError):
                return (1, math.inf)
        return str(raw).casefold()

    def _select_top_server(self, prefer_healthy: bool = True) -> None:
        """Select the first visible row; after latency sort this is the best server."""
        try:
            visible = list(self.tree.get_children(""))
            selected_item = None
            if prefer_healthy:
                for item in visible:
                    host = self.iid_server.get(item, "")
                    if self.results.get(host, {}).get("ok"):
                        selected_item = item
                        break
            if selected_item is None and visible:
                selected_item = visible[0]
            if selected_item:
                self.tree.selection_set(selected_item)
                self.tree.focus(selected_item)
                self.context_iid = selected_item
                self.tree.see(selected_item)
            else:
                self.tree.selection_remove(self.tree.selection())
                self.context_iid = None
            self._schedule_flag_redraw()
        except tk.TclError:
            pass

    def sort(self, column: str) -> None:
        reverse = self.sort_reverse.get(column, False)
        self.ordered_iids.sort(key=lambda item: self._sort_key(item, column), reverse=reverse)
        self.sort_reverse[column] = not reverse
        self.apply_filters()
        self._select_top_server(prefer_healthy=(column == "latency"))

    def sort_by_latency_best_first(self) -> None:
        self.ordered_iids.sort(key=lambda item: self._sort_key(item, "latency"))
        self.sort_reverse["latency"] = True
        self.apply_filters()
        # The fastest healthy server is now first and is explicitly active.
        self._select_top_server(prefer_healthy=True)

    def selected(self) -> str | None:
        selection = self.tree.selection()
        return self.iid_server.get(selection[0]) if selection else None

    def _display_column_name(self, identify_column: str) -> str | None:
        if not identify_column.startswith("#"):
            return None
        try:
            index = int(identify_column[1:]) - 1
            display_columns = self.tree.cget("displaycolumns")
            if isinstance(display_columns, str):
                display_columns = self.tk.splitlist(display_columns)
            if not display_columns or display_columns == ("#all",):
                display_columns = COLS
            return display_columns[index] if 0 <= index < len(display_columns) else None
        except (ValueError, tk.TclError, TypeError):
            return None

    def click(self, event) -> str | None:
        if self.tree.identify("region", event.x, event.y) != "cell":
            return None
        item = self.tree.identify_row(event.y)
        if not item:
            return None
        self.tree.selection_set(item)
        self.context_iid = item
        column = self._display_column_name(self.tree.identify_column(event.x))
        if column == "sync":
            host = self.iid_server.get(item)
            if host:
                self.sync_server(host)
            return "break"
        return None

    def menu(self, event) -> None:
        item = self.tree.identify_row(event.y)
        self.context_iid = item or None
        if item:
            self.tree.selection_set(item)
            self.menu_obj.entryconfigure(0, state="normal")
            self.menu_obj.entryconfigure(1, state="normal")
        else:
            self.menu_obj.entryconfigure(0, state="disabled")
            self.menu_obj.entryconfigure(1, state="disabled")
        try:
            self.menu_obj.tk_popup(event.x_root, event.y_root)
        finally:
            try:
                self.menu_obj.grab_release()
            except tk.TclError:
                pass

    def sync_context_target(self) -> None:
        host = self.iid_server.get(self.context_iid or "")
        if host:
            self.sync_server(host)
        else:
            self._message("info", self.t("right_click_row"))

    def sync_selected(self) -> None:
        host = self.iid_server.get(self.context_iid or "") or self.selected()
        if host:
            self.sync_server(host)
        else:
            self._message("info", self.t("select_server"))

    def cancel_sync(self) -> None:
        if self.sync_cancel_event:
            self.sync_cancel_event.set()
        if self.sync_wait is not None:
            try:
                self.sync_message_label.configure(text=self.t("cancel_running"))
            except tk.TclError:
                pass

    def _dismiss_sync_wait_dialog(self) -> None:
        """Cancel an active clock sync and close its progress window."""
        self.sync_dialog_dismissed = True
        self.cancel_sync()
        dialog = self.sync_wait
        self.sync_wait = None
        if dialog is not None:
            try:
                dialog.grab_release()
                dialog.destroy()
            except tk.TclError:
                pass

    def sync_server(self, host: str) -> None:
        if self.sync_in_progress:
            self._message("info", self.t("busy_test"))
            return
        if not admin():
            result = {"ok": False, "error_key": "admin_required", "error_detail": ""}
            self.sync_result(host, result)
            return
        result = self.results.get(host)
        if result and not result["ok"]:
            proceed = self._ask_yes_no(self.t("confirm_failed_server"))
            if not proceed:
                return
        dialog = tk.Toplevel(self)
        self._bind_dialog_shortcuts(dialog)
        dialog.title(self.t("sync_title"))
        dialog.transient(self)
        dialog.resizable(False, False)
        content = ttk.Frame(dialog, padding=16)
        content.pack(fill="both", expand=True)
        align = "e" if self.language == "fa" else "w"
        justify = "right" if self.language == "fa" else "left"
        self.sync_message_label = ttk.Label(
            content, text=self.t("sync_running", host=host), anchor=align, justify=justify,
        )
        self.sync_message_label.pack(fill="x", pady=(0, 12))
        cancel_btn = ttk.Button(content, text=self.t("cancel"), command=self.cancel_sync)
        cancel_btn.pack(anchor="center")
        self.center_dialog(dialog, 450, 130)
        dialog.protocol("WM_DELETE_WINDOW", self._dismiss_sync_wait_dialog)
        dialog.bind("<Destroy>", lambda event, target=dialog: self._clear_dialog_reference("sync_wait", target) if event.widget is target else None, add="+")
        self.sync_wait = dialog
        self._set_direction_recursive(dialog, align, justify)
        self.sync_in_progress = True
        self.sync_cancel_event = threading.Event()
        self.update_guidance(None)
        self._ensure_polling()
        cancel_event = self.sync_cancel_event

        def worker() -> None:
            try:
                data = sync_windows(host, cancel_event)
            except Exception as exc:
                data = {"ok": False, "error_key": "sync_worker_failed", "error_detail": str(exc)}
                _raw_log("sync_worker_failed", str(exc))
            self._post_event(("sync", host, data))

        self.sync_dialog_dismissed = False
        self._activate_dialog(dialog, focus_widget=cancel_btn)
        self.sync_thread = self._start_background_thread(worker, name="windows-time-sync")

    def center_dialog(self, window: tk.Toplevel, width: int, height: int) -> None:
        self._set_window_icon(window)
        window.update_idletasks()
        # Prefer the natural content height so compact dialogs do not leave a
        # visually empty strip below their last control.
        natural_width = max(1, window.winfo_reqwidth())
        natural_height = max(1, window.winfo_reqheight())
        width = max(min(width, natural_width + 24), natural_width)
        height = max(natural_height + 10, min(height, natural_height + 18))
        left, top, right, bottom = self._get_monitor_work_area(self)
        work_width, work_height = max(1, right-left), max(1, bottom-top)
        width = min(width, work_width)
        height = min(height, work_height)
        x = left + max(0, (work_width - width) // 2)
        y = top + max(0, (work_height - height) // 2)
        window.geometry(f"{width}x{height}+{max(0, x)}+{max(0, y)}")

    def sync_result(self, host: str, result: dict) -> None:
        if self.sync_wait is not None:
            try:
                self.sync_wait.grab_release()
                self.sync_wait.destroy()
            except tk.TclError:
                pass
            self.sync_wait = None
        window = tk.Toplevel(self)
        self._bind_dialog_shortcuts(window)
        window.title(self.t("sync_result_title"))
        window.transient(self)
        window.resizable(False, False)
        frame = ttk.Frame(window, padding=18)
        frame.pack(fill="both", expand=True)
        align = "e" if self.language == "fa" else "w"
        justify = "right" if self.language == "fa" else "left"
        if not result.get("ok"):
            ttk.Label(frame, text="✖", foreground=self.colors.get("red", "#c62828"), font=("Segoe UI Symbol", 30, "bold")).pack()
            ttk.Label(frame, text=self.t("sync_failed_title"), font=("Segoe UI", 11, "bold"), anchor=align).pack(fill="x")
            key = result.get("error_key", "app_unexpected")
            detail = result.get("error_detail", "")
            text = self.err(key, detail=detail)
            ttk.Label(frame, text=text, wraplength=480, justify=justify, anchor=align).pack(fill="x", pady=8)
            ttk.Button(frame, text=self.t("exit"), command=window.destroy).pack()
            self.center_dialog(window, 520, 230)
            _raw_log(key, detail or host)
        else:
            ttk.Label(frame, text="✓", foreground=self.colors.get("green", "#16803c"), font=("Segoe UI Symbol", 30, "bold")).pack()
            ttk.Label(frame, text=self.t("sync_success_title"), font=("Segoe UI", 11, "bold"), anchor=align).pack(fill="x", pady=(0, 8))
            details = (
                self.t("time_before", value=fmt_time(result["before"])),
                self.t("time_after", value=fmt_time(result["after"])),
                self.t("time_diff", value=fmt_diff(result["diff"])),
                self.t("server_label", host=host),
            )
            for line in details:
                ttk.Label(frame, text=line, anchor=align, justify=justify).pack(fill="x", pady=2)
            if result.get("control_panel_updated"):
                ttk.Label(frame, text=self.t("control_panel_updated"), foreground=self.colors.get("green"), anchor=align).pack(fill="x", pady=(6, 0))
            elif result.get("control_panel_warning"):
                warning = self.t("control_panel_warning", detail=result["control_panel_warning"])
                ttk.Label(frame, text=warning, foreground="#c58a38", wraplength=500, anchor=align, justify=justify).pack(fill="x", pady=(6, 0))
            ttk.Button(frame, text=self.t("ok"), command=window.destroy).pack(pady=(10, 0))
            self.center_dialog(window, 560, 340)
        self._set_direction_recursive(window, align, justify)
        window.grab_set()
        window.lift()
        window.focus_force()
        self.apply_theme(save=False)

    def _copy_to_clipboard(self, value: str) -> None:
        try:
            self.clipboard_clear()
            self.clipboard_append(value)
            self.update_idletasks()
        except Exception as exc:
            _raw_log("clipboard_failed", str(exc))
            self._message("error", self.err("clipboard_failed", detail=str(exc)))

    def copy_selected(self) -> None:
        host = self.iid_server.get(self.context_iid or "") or self.selected()
        if not host:
            self._message("info", self.t("select_server"))
            return
        self._copy_to_clipboard(host)

    def copy_healthy(self) -> None:
        healthy = [host for host, result in self.results.items() if result["ok"]]
        self._copy_to_clipboard("\n".join(healthy))
        self._message("info", self.t("healthy_copied", count=len(healthy)))

    def copy_table(self) -> None:
        if self.language == "fa":
            lines = ["سرور زمان\tسرعت اتصال (ms)\tلایه (Stratum)\tکشور"]
        else:
            lines = ["Time Server\tResponse Time (ms)\tStratum\tCountry"]
        ordered = sorted(self.results.items(), key=lambda pair: (pair[1]["latency"] is None, pair[1]["latency"] if pair[1]["latency"] is not None else math.inf))
        for host, result in ordered:
            latency = f'{result["latency"]:.2f}' if result["ok"] else "FAILED"
            lines.append(f"{host}\t{latency}\t{result.get('stratum', '')}\t{self._country_text(result.get('country'))}")
        self._copy_to_clipboard("\n".join(lines))
        self._message("info", self.t("table_copied"))

    def _export_snapshot(self, columns: tuple[str, ...] | None = None):
        """Snapshot every currently displayed result row, including rows below the viewport."""
        if not hasattr(self, "tree"):
            return (), (), []
        if columns is None:
            columns = COLS
        keys = tuple(key for key in columns if key in COLS)
        headers = tuple(self.column_titles.get(key, self.t("col_" + key)) for key in keys)
        rows = []
        # get_children returns every attached row, not only the rows currently visible
        # in the Treeview viewport. Detached rows are intentionally excluded because
        # they do not belong to the current filtered results table.
        for index, item in enumerate(self.tree.get_children(""), start=1):
            host = self.iid_server.get(item, "")
            record = self.results.get(host)
            if not record:
                continue
            country = record.get("country") or self.country_by_host.get(host) or {}
            code = str(country.get("code", "")).strip().upper() if isinstance(country, dict) else ""
            values = {
                "no": str(self.tree.set(item, "no") or index),
                "server": host,
                "latency": str(self.tree.set(item, "latency") or "—"),
                "stratum": str(self.tree.set(item, "stratum") or "—"),
                "flag": code,
                "country": str(self.tree.set(item, "country") or self._country_text(country)),
                "description": str(self.tree.set(item, "description") or self._result_description(record)),
                "sync": str(self.tree.set(item, "sync") or self.t("sync_action")),
            }
            rows.append({key: values.get(key, "") for key in keys} | {"_country_code": code})
        return keys, headers, rows

    def _default_export_filename(self, extension: str) -> str:
        stamp = dt.datetime.now().strftime("%Y-%m-%d_%H-%M-%S")
        return f"TimeServerTester_{stamp}.{extension.lstrip('.')}"

    def _export_save_path(self, extension: str, filetypes: list[tuple[str, str]]) -> str:
        return filedialog.asksaveasfilename(
            parent=self,
            title=self.t("export_save_dialog"),
            initialfile=self._default_export_filename(extension),
            defaultextension=f".{extension.lstrip('.')}",
            filetypes=filetypes,
            confirmoverwrite=True,
        )

    def _export_quality_value(self, value) -> int:
        try:
            return max(1, min(100, int(float(value))))
        except (TypeError, ValueError):
            return 95

    def open_export_quality_dialog(self, extension: str) -> None:
        """Ask for PNG/JPG quality first, then open the user-editable Save As dialog."""
        extension = extension.lower().lstrip(".")
        if extension not in ("png", "jpg", "jpeg"):
            return
        if not self.tree.get_children(""):
            self._message("info", self.t("export_empty"))
            return
        if extension == "jpeg":
            extension = "jpg"
        dialog = tk.Toplevel(self)
        dialog.title(self.t("export_quality_title"))
        dialog.resizable(False, False)
        self._set_window_icon(dialog)
        direction = "e" if self.language == "fa" else "w"
        justify = "right" if self.language == "fa" else "left"
        outer = ttk.Frame(dialog, padding=14)
        outer.pack(fill="both", expand=True)
        ttk.Label(outer, text=self.t("export_quality_label"), anchor=direction, justify=justify).pack(fill="x")
        row = ttk.Frame(outer)
        row.pack(fill="x", pady=(6, 4))
        value = tk.IntVar(value=95)
        spin = tk.Spinbox(row, from_=1, to=100, width=6, textvariable=value, justify="center")
        spin.pack(side="right" if self.language == "fa" else "left")
        ttk.Label(row, text="%", anchor="center").pack(side="right" if self.language == "fa" else "left", padx=5)
        note_key = "export_quality_png_note" if extension == "png" else "export_quality_jpg_note"
        ttk.Label(outer, text=self.t(note_key), wraplength=390, anchor=direction, justify=justify).pack(fill="x", pady=(3, 10))
        actions = ttk.Frame(outer)
        actions.pack(fill="x")

        def do_export():
            try:
                entered_quality = value.get()
            except (tk.TclError, ValueError):
                entered_quality = 95
            quality = self._export_quality_value(entered_quality)
            try:
                dialog.grab_release()
                dialog.destroy()
            except tk.TclError:
                pass
            self.export_results(extension, quality=quality)

        save_btn = ttk.Button(actions, text=self.t("export_save"), command=do_export)
        cancel_btn = ttk.Button(actions, text=self.t("export_cancel"), command=dialog.destroy)
        if self.language == "fa":
            cancel_btn.pack(side="left", padx=(0, 6))
            save_btn.pack(side="left")
        else:
            save_btn.pack(side="left")
            cancel_btn.pack(side="left", padx=(6, 0))
        dialog.protocol("WM_DELETE_WINDOW", dialog.destroy)
        dialog.bind("<Escape>", lambda _event: (dialog.destroy(), "break")[1])
        dialog.bind("<Return>", lambda _event: (do_export(), "break")[1])
        self.center_dialog(dialog, 430, 175)
        self._set_direction_recursive(dialog, direction, justify)
        self._activate_dialog(dialog, focus_widget=spin)

    def open_export_delimiter_dialog(self) -> None:
        """Ask for the TXT field delimiter, then prompt for a destination filename."""
        if not self.tree.get_children(""):
            self._message("info", self.t("export_empty"))
            return
        dialog = tk.Toplevel(self)
        dialog.title(self.t("export_delimiter_title"))
        dialog.resizable(False, False)
        self._set_window_icon(dialog)
        direction = "e" if self.language == "fa" else "w"
        justify = "right" if self.language == "fa" else "left"
        outer = ttk.Frame(dialog, padding=14)
        outer.pack(fill="both", expand=True)
        ttk.Label(outer, text=self.t("export_delimiter_label"), anchor=direction, justify=justify).pack(fill="x")
        options = [
            self.t("export_delimiter_tab"), self.t("export_delimiter_comma"),
            self.t("export_delimiter_semicolon"), self.t("export_delimiter_pipe"),
        ]
        mapping = {
            options[0]: "\t", options[1]: ",", options[2]: ";", options[3]: "|",
        }
        selected = tk.StringVar(value=options[0])
        combo = ttk.Combobox(outer, state="readonly", values=options, textvariable=selected, width=27)
        combo.pack(anchor=direction, pady=(6, 12))
        actions = ttk.Frame(outer)
        actions.pack(fill="x")

        def do_export():
            delimiter = mapping.get(selected.get(), "\t")
            try:
                dialog.grab_release()
                dialog.destroy()
            except tk.TclError:
                pass
            self.export_results("txt", delimiter=delimiter)

        save_btn = ttk.Button(actions, text=self.t("export_save"), command=do_export)
        cancel_btn = ttk.Button(actions, text=self.t("export_cancel"), command=dialog.destroy)
        if self.language == "fa":
            cancel_btn.pack(side="left", padx=(0, 6))
            save_btn.pack(side="left")
        else:
            save_btn.pack(side="left")
            cancel_btn.pack(side="left", padx=(6, 0))
        dialog.protocol("WM_DELETE_WINDOW", dialog.destroy)
        dialog.bind("<Escape>", lambda _event: (dialog.destroy(), "break")[1])
        dialog.bind("<Return>", lambda _event: (do_export(), "break")[1])
        self.center_dialog(dialog, 390, 155)
        self._set_direction_recursive(dialog, direction, justify)
        self._activate_dialog(dialog, focus_widget=combo)

    def export_results(self, format_name: str, *, quality: int | None = None, delimiter: str | None = None) -> None:
        """Export all rows in the current results table as UTF-8 or a binary workbook/image/PDF."""
        format_name = format_name.lower().lstrip(".")
        if format_name not in {"png", "jpg", "txt", "html", "pdf", "csv", "xlsx", "docx", "json", "jsonl", "xml", "yaml", "toml"}:
            return
        if not self.tree.get_children(""):
            self._message("info", self.t("export_empty"))
            return

        path = self._export_save_path(
            format_name,
            [(f"{format_name.upper()} files", f"*.{format_name}"), (self.t("all_files"), "*.*")],
        )
        if not path:
            return
        try:
            if format_name in ("png", "jpg"):
                self._write_results_image(path, format_name, self._export_quality_value(quality))
            elif format_name == "txt":
                self._write_results_delimited(path, delimiter or "\t")
            elif format_name == "csv":
                self._write_results_delimited(path, ",")
            elif format_name == "html":
                self._write_results_html(path)
            elif format_name == "xlsx":
                self._write_results_xlsx(path)
            elif format_name == "pdf":
                self._write_results_pdf(path)
            elif format_name == "docx":
                self._write_results_docx(path)
            elif format_name == "json":
                self._write_results_json(path)
            elif format_name == "jsonl":
                self._write_results_jsonl(path)
            elif format_name == "xml":
                self._write_results_xml(path)
            elif format_name == "yaml":
                self._write_results_yaml(path)
            elif format_name == "toml":
                self._write_results_toml(path)
            self._message("info", self.t("export_success", path=path))
        except Exception as exc:
            _raw_log("export_failed", f"{format_name.upper()} export failed: {exc}\n{traceback.format_exc()}")
            self._message("error", self.t("export_failed", detail=str(exc)))

    def _export_rows_and_columns(self, physical_order: bool = False):
        columns = tuple(reversed(COLS)) if physical_order and self.language == "fa" else COLS
        return self._export_snapshot(columns)

    def _write_results_delimited(self, path: str, delimiter: str) -> None:
        _columns, headers, rows = self._export_rows_and_columns(False)
        if not delimiter or len(delimiter) != 1:
            raise ValueError("The delimiter must be exactly one character.")
        with open(path, "w", encoding="utf-8-sig", newline="") as handle:
            writer = csv.writer(handle, delimiter=delimiter, quoting=csv.QUOTE_MINIMAL, lineterminator="\r\n")
            writer.writerow(headers)
            for row in rows:
                writer.writerow([row.get(key, "") for key in _columns])

    def _export_visual_text(self, value: str, is_rtl: bool = False) -> str:
        """Shape Persian text for visual renderers; preserve raw UTF-8 in CSV/HTML/XLSX."""
        text = str(value or "")
        if not is_rtl or self.language != "fa":
            return text
        try:
            import arabic_reshaper
            from bidi.algorithm import get_display
            return get_display(arabic_reshaper.reshape(text))
        except ImportError as exc:
            raise RuntimeError("Persian shaping requires arabic-reshaper and python-bidi. Rebuild using requirements-build.txt.") from exc

    def _write_results_html(self, path: str) -> None:
        columns, headers, rows = self._export_rows_and_columns(False)
        rtl = self.language == "fa"
        direction = "rtl" if rtl else "ltr"
        align = "right" if rtl else "left"
        title = self.t("window_title") + " — " + ("نتایج" if rtl else "Results")
        parts = [
            '<!doctype html>',
            f'<html lang="{self.language}" dir="{direction}">',
            '<head><meta charset="utf-8"><meta name="viewport" content="width=device-width, initial-scale=1">',
            f'<title>{html.escape(title)}</title>',
            '<style>body{font-family:Segoe UI,Tahoma,Arial,sans-serif;margin:24px;color:#20252b;background:#fff}',
            f'h1,p{{text-align:{align}}}table{{border-collapse:collapse;width:100%;direction:{direction}}}',
            'th,td{border:1px solid #d4d8dd;padding:7px 9px;vertical-align:middle}th{background:#e9edf2;font-weight:700}',
            'tbody tr:nth-child(even){background:#f4f6f8}td.flag{text-align:center;width:58px}img.flag{width:36px;height:24px;object-fit:contain}',
            f'td,th{{text-align:{align}}}.numeric{{text-align:center}}</style></head>',
            f'<body dir="{direction}"><h1>{html.escape(title)}</h1>',
            f'<p>{html.escape(dt.datetime.now().strftime("%Y-%m-%d %H:%M:%S"))}</p><table><thead><tr>',
        ]
        for key, header in zip(columns, headers):
            parts.append(f'<th>{html.escape(header)}</th>')
        parts.append('</tr></thead><tbody>')
        for row in rows:
            parts.append('<tr>')
            for key in columns:
                value = row.get(key, "")
                if key == "flag":
                    bitmap = render_country_flag(row.get("_country_code", ""), 36, 24)
                    if bitmap is not None:
                        buffer = io.BytesIO()
                        bitmap.save(buffer, format="PNG")
                        encoded = base64.b64encode(buffer.getvalue()).decode("ascii")
                        parts.append(f'<td class="flag"><img class="flag" alt="{html.escape(str(value))}" src="data:image/png;base64,{encoded}"></td>')
                    else:
                        parts.append('<td class="flag"></td>')
                else:
                    cls = ' class="numeric"' if key in ("no", "latency", "stratum", "sync") else ""
                    parts.append(f'<td{cls}>{html.escape(str(value))}</td>')
            parts.append('</tr>')
        parts.append('</tbody></table></body></html>')
        with open(path, "w", encoding="utf-8-sig", newline="") as handle:
            handle.write("\n".join(parts))

    def _structured_export_data(self) -> dict:
        """Return language-aware metadata and typed rows in current Treeview order."""
        columns, headers, rows = self._export_rows_and_columns(False)
        rtl = self.language == "fa"
        records = []
        for row in rows:
            result = self.results.get(str(row.get("server", "")), {})
            try:
                number = int(row.get("no", len(records) + 1))
            except (TypeError, ValueError):
                number = len(records) + 1
            latency = result.get("latency") if result.get("ok") else None
            try:
                latency = float(latency) if latency is not None else None
            except (TypeError, ValueError):
                latency = None
            stratum = result.get("stratum") if result.get("ok") else None
            try:
                stratum = int(stratum) if stratum not in (None, "") else None
            except (TypeError, ValueError):
                stratum = None
            record = {
                "no": number,
                "server": str(row.get("server", "")),
                "latency_ms": latency,
                "stratum": stratum,
                "flag_code": str(row.get("_country_code", "") or "").upper(),
                "country": str(row.get("country", "")),
                "description": str(row.get("description", "")),
                "sync_action": str(row.get("sync", "")),
                "available": bool(result.get("ok")),
            }
            records.append(record)
        return {
            "application": APP,
            "application_version": APP_VERSION,
            "language": self.language,
            "direction": "rtl" if rtl else "ltr",
            "exported_at": dt.datetime.now().astimezone().isoformat(timespec="seconds"),
            "columns": [
                {"key": key, "label": label}
                for key, label in zip(columns, headers)
            ],
            "results": records,
        }

    def _write_results_json(self, path: str) -> None:
        """Write interoperable UTF-8 JSON with stable keys and localized values."""
        payload = self._structured_export_data()
        with open(path, "w", encoding="utf-8", newline="\n") as handle:
            json.dump(payload, handle, ensure_ascii=False, indent=2, allow_nan=False)
            handle.write("\n")

    def _write_results_jsonl(self, path: str) -> None:
        """Write JSON Lines: one metadata record followed by one result per line."""
        payload = self._structured_export_data()
        metadata = {key: value for key, value in payload.items() if key != "results"}
        metadata["record_type"] = "metadata"
        with open(path, "w", encoding="utf-8", newline="\n") as handle:
            handle.write(json.dumps(metadata, ensure_ascii=False, separators=(",", ":"), allow_nan=False))
            handle.write("\n")
            for record in payload["results"]:
                item = {"record_type": "result", **record}
                handle.write(json.dumps(item, ensure_ascii=False, separators=(",", ":"), allow_nan=False))
                handle.write("\n")

    def _write_results_xml(self, path: str) -> None:
        """Write UTF-8 XML with explicit language and text-direction metadata."""
        payload = self._structured_export_data()
        root = ET.Element("timeserver_tester", {
            "application": payload["application"],
            "version": payload["application_version"],
            "language": payload["language"],
            "direction": payload["direction"],
            "exported_at": payload["exported_at"],
        })
        columns_node = ET.SubElement(root, "columns")
        for column in payload["columns"]:
            ET.SubElement(columns_node, "column", {
                "key": str(column["key"]),
                "label": str(column["label"]),
            })
        results_node = ET.SubElement(root, "results")
        for record in payload["results"]:
            result_node = ET.SubElement(results_node, "result", {
                "no": str(record["no"]),
                "available": "true" if record["available"] else "false",
            })
            for key in ("server", "latency_ms", "stratum", "country", "description", "sync_action"):
                value = record.get(key)
                child = ET.SubElement(result_node, key)
                if value is not None:
                    child.text = str(value)
            ET.SubElement(result_node, "flag", {"code": str(record.get("flag_code", ""))})
        tree = ET.ElementTree(root)
        try:
            ET.indent(tree, space="  ")
        except AttributeError:  # defensive fallback; current builder uses Python 3.15
            pass
        tree.write(path, encoding="utf-8", xml_declaration=True)

    def _write_results_yaml(self, path: str) -> None:
        """Write safe, Unicode-preserving YAML without Python-specific object tags."""
        try:
            import yaml
        except ImportError as exc:
            raise RuntimeError("YAML export requires PyYAML. Rebuild using requirements-build.txt.") from exc
        payload = self._structured_export_data()
        text = yaml.safe_dump(
            payload,
            allow_unicode=True,
            sort_keys=False,
            default_flow_style=False,
            indent=2,
            width=120,
        )
        with open(path, "w", encoding="utf-8", newline="\n") as handle:
            handle.write(text)
            if not text.endswith("\n"):
                handle.write("\n")

    def _write_results_toml(self, path: str) -> None:
        """Write TOML 1.0 using Tomli-W; omit null numeric values (TOML has no null)."""
        try:
            import tomli_w
        except ImportError as exc:
            raise RuntimeError("TOML export requires tomli-w. Rebuild using requirements-build.txt.") from exc
        payload = self._structured_export_data()
        # TOML has no null literal. Missing measurements are represented by absent
        # latency_ms/stratum keys while availability and description remain explicit.
        records = []
        for source in payload["results"]:
            record = dict(source)
            if record.get("latency_ms") is None:
                record.pop("latency_ms", None)
            if record.get("stratum") is None:
                record.pop("stratum", None)
            records.append(record)
        document = {
            "application": payload["application"],
            "application_version": payload["application_version"],
            "language": payload["language"],
            "direction": payload["direction"],
            "exported_at": payload["exported_at"],
            "columns": payload["columns"],
            "results": records,
        }
        text = tomli_w.dumps(document)
        with open(path, "w", encoding="utf-8", newline="\n") as handle:
            handle.write(text)
            if not text.endswith("\n"):
                handle.write("\n")

    def _write_results_docx(self, path: str) -> None:
        """Create a real DOCX table, using Word's native bidirectional paragraph/table properties."""
        try:
            from docx import Document
            from docx.enum.section import WD_ORIENT
            from docx.enum.table import WD_CELL_VERTICAL_ALIGNMENT, WD_TABLE_ALIGNMENT
            from docx.enum.text import WD_ALIGN_PARAGRAPH
            from docx.shared import Inches, Pt, RGBColor
            from docx.oxml import OxmlElement
            from docx.oxml.ns import qn
        except ImportError as exc:
            raise RuntimeError("DOCX export requires python-docx. Rebuild using requirements-build.txt.") from exc

        payload = self._structured_export_data()
        columns, headers, rows = self._export_rows_and_columns(False)
        rtl = self.language == "fa"
        font_name = "Tahoma" if rtl else "Arial"
        doc = Document()
        section = doc.sections[0]
        section.orientation = WD_ORIENT.LANDSCAPE
        section.page_width = Inches(11.69)
        section.page_height = Inches(8.27)
        section.top_margin = Inches(0.42)
        section.bottom_margin = Inches(0.42)
        section.left_margin = Inches(0.42)
        section.right_margin = Inches(0.42)
        doc.core_properties.title = self.t("window_title") + (" — نتایج" if rtl else " — Results")
        doc.core_properties.subject = f"TimeServerTester {APP_VERSION}"
        doc.core_properties.author = "Mojtaba Faal"
        doc.core_properties.keywords = f"TimeServerTester, NTP, {payload['language']}, {payload['direction']}"

        def set_run_font(run, *, bold=False, size=8, color="20252B", rtl_text=None):
            run.font.name = font_name
            run.font.size = Pt(size)
            run.font.bold = bold
            run.font.color.rgb = RGBColor.from_string(color)
            r_pr = run._r.get_or_add_rPr()
            r_fonts = r_pr.rFonts
            if r_fonts is None:
                r_fonts = OxmlElement("w:rFonts")
                r_pr.insert(0, r_fonts)
            for attr in ("ascii", "hAnsi", "cs", "eastAsia"):
                r_fonts.set(qn(f"w:{attr}"), font_name)
            use_rtl = rtl if rtl_text is None else bool(rtl_text)
            if use_rtl:
                rtl_el = OxmlElement("w:rtl")
                rtl_el.set(qn("w:val"), "1")
                r_pr.append(rtl_el)
            lang = OxmlElement("w:lang")
            lang.set(qn("w:val"), "fa-IR" if rtl else "en-US")
            lang.set(qn("w:eastAsia"), "fa-IR" if rtl else "en-US")
            r_pr.append(lang)

        def set_paragraph_direction(paragraph, *, alignment=None):
            paragraph.alignment = alignment if alignment is not None else (WD_ALIGN_PARAGRAPH.RIGHT if rtl else WD_ALIGN_PARAGRAPH.LEFT)
            if rtl:
                p_pr = paragraph._p.get_or_add_pPr()
                bidi = OxmlElement("w:bidi")
                bidi.set(qn("w:val"), "1")
                p_pr.append(bidi)

        title = doc.add_paragraph()
        set_paragraph_direction(title)
        title.paragraph_format.space_after = Pt(4)
        title_run = title.add_run(self.t("window_title") + (" — نتایج" if rtl else " — Results"))
        set_run_font(title_run, bold=True, size=16)

        stamp = doc.add_paragraph()
        set_paragraph_direction(stamp)
        stamp.paragraph_format.space_after = Pt(8)
        stamp_run = stamp.add_run(payload["exported_at"])
        set_run_font(stamp_run, size=8, color="5C6670")

        table = doc.add_table(rows=1, cols=len(columns))
        table.style = "Table Grid"
        table.autofit = False
        table.alignment = WD_TABLE_ALIGNMENT.RIGHT if rtl else WD_TABLE_ALIGNMENT.LEFT
        if rtl:
            tbl_pr = table._tbl.tblPr
            bidi_visual = OxmlElement("w:bidiVisual")
            bidi_visual.set(qn("w:val"), "1")
            tbl_pr.append(bidi_visual)

        weights = {"no": 45, "server": 180, "latency": 80, "stratum": 55, "flag": 42, "country": 130, "description": 330, "sync": 75}
        usable_width = 10.85
        total_weight = sum(weights.get(key, 80) for key in columns)
        for cell, key, header in zip(table.rows[0].cells, columns, headers):
            cell.width = Inches(usable_width * weights.get(key, 80) / total_weight)
            cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
            paragraph = cell.paragraphs[0]
            set_paragraph_direction(paragraph, alignment=WD_ALIGN_PARAGRAPH.CENTER)
            run = paragraph.add_run(str(header))
            set_run_font(run, bold=True, size=8)
            tc_pr = cell._tc.get_or_add_tcPr()
            shading = OxmlElement("w:shd")
            shading.set(qn("w:fill"), "E9EDF2")
            tc_pr.append(shading)
        header_tr_pr = table.rows[0]._tr.get_or_add_trPr()
        repeat_header = OxmlElement("w:tblHeader")
        repeat_header.set(qn("w:val"), "true")
        header_tr_pr.append(repeat_header)

        for row_data in rows:
            cells = table.add_row().cells
            for cell, key in zip(cells, columns):
                cell.width = Inches(usable_width * weights.get(key, 80) / total_weight)
                cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
                paragraph = cell.paragraphs[0]
                alignment = WD_ALIGN_PARAGRAPH.CENTER if key in ("no", "latency", "stratum", "flag", "sync") else (WD_ALIGN_PARAGRAPH.RIGHT if rtl else WD_ALIGN_PARAGRAPH.LEFT)
                set_paragraph_direction(paragraph, alignment=alignment)
                if key == "flag":
                    bitmap = render_country_flag(row_data.get("_country_code", ""), 36, 24)
                    if bitmap is not None:
                        buffer = io.BytesIO()
                        bitmap.save(buffer, format="PNG")
                        buffer.seek(0)
                        paragraph.add_run().add_picture(buffer, width=Inches(0.30), height=Inches(0.20))
                else:
                    value = str(row_data.get(key, "") or "")
                    run = paragraph.add_run(value)
                    set_run_font(run, size=7.5, rtl_text=(rtl and key in ("country", "description", "sync")))
                if rtl and key not in ("server",):
                    # Text remains Unicode; Word's native BiDi engine shapes and orders it.
                    pass
        doc.save(path)

    def _font_paths_for_export(self):
        candidates = []
        if os.name == "nt":
            windir = os.environ.get("WINDIR", r"C:\Windows")
            fonts = os.path.join(windir, "Fonts")
            candidates.extend([
                (os.path.join(fonts, "tahoma.ttf"), os.path.join(fonts, "tahomabd.ttf")),
                (os.path.join(fonts, "arial.ttf"), os.path.join(fonts, "arialbd.ttf")),
                (os.path.join(fonts, "segoeui.ttf"), os.path.join(fonts, "segoeuib.ttf")),
            ])
        else:
            candidates.extend([
                # DejaVu includes both Latin server names and Persian/Arabic glyphs.
                ("/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf", "/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf"),
                ("/usr/share/fonts/truetype/noto/NotoSansArabic-Regular.ttf", "/usr/share/fonts/truetype/noto/NotoSansArabic-Bold.ttf"),
            ])
        for regular, bold in candidates:
            if os.path.isfile(regular):
                return regular, bold if os.path.isfile(bold) else regular
        return None, None

    def _write_results_pdf(self, path: str) -> None:
        try:
            from reportlab.lib import colors
            from reportlab.lib.enums import TA_LEFT, TA_RIGHT, TA_CENTER
            from reportlab.lib.pagesizes import A4, landscape
            from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
            from reportlab.pdfbase import pdfmetrics
            from reportlab.pdfbase.ttfonts import TTFont
            from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle, Image as PDFImage
        except ImportError as exc:
            raise RuntimeError("PDF export requires reportlab. Rebuild using requirements-build.txt.") from exc
        regular_path, bold_path = self._font_paths_for_export()
        if not regular_path:
            raise RuntimeError(self.t("export_pdf_font_missing"))
        if self.language == "fa":
            try:
                import arabic_reshaper
                from bidi.algorithm import get_display
            except ImportError as exc:
                raise RuntimeError("Persian PDF shaping requires arabic-reshaper and python-bidi. Rebuild using requirements-build.txt.") from exc
        else:
            arabic_reshaper = None
            get_display = lambda value: value

        # ReportLab's table flows left-to-right. Reversing logical columns in the
        # Persian document places the first logical column at the right edge.
        columns = tuple(reversed(COLS)) if self.language == "fa" else COLS
        _columns, _headers, rows = self._export_snapshot(columns)
        page_size = landscape(A4)
        margin = 22
        doc = SimpleDocTemplate(path, pagesize=page_size, rightMargin=margin, leftMargin=margin, topMargin=28, bottomMargin=24)
        font_name = "TimeServerExportFont"
        bold_name = "TimeServerExportFontBold"
        if font_name not in pdfmetrics.getRegisteredFontNames():
            pdfmetrics.registerFont(TTFont(font_name, regular_path))
        if bold_name not in pdfmetrics.getRegisteredFontNames():
            pdfmetrics.registerFont(TTFont(bold_name, bold_path))
        rtl = self.language == "fa"
        align = TA_RIGHT if rtl else TA_LEFT
        body_style = ParagraphStyle("TSBody", fontName=font_name, fontSize=7.2, leading=9.4, alignment=align, textColor=colors.HexColor("#20252b"), wordWrap="CJK")
        head_style = ParagraphStyle("TSHead", parent=body_style, fontName=bold_name, fontSize=7.5, leading=9, textColor=colors.HexColor("#20252b"), alignment=TA_CENTER)
        title_style = ParagraphStyle("TSTitle", fontName=bold_name, fontSize=14, leading=18, alignment=align, textColor=colors.HexColor("#20252b"))

        def shaped(value: str, rtl_text: bool = True) -> str:
            raw = str(value or "")
            if rtl and rtl_text:
                raw = get_display(arabic_reshaper.reshape(raw))
            return html.escape(raw)

        headers = [self.t("col_" + key) for key in columns]
        table_data = [[Paragraph(shaped(value, rtl_text=rtl), head_style) for value in headers]]
        body_ltr_style = ParagraphStyle("TSBodyLTR", parent=body_style, alignment=TA_LEFT)
        for row in rows:
            output_row = []
            for key in columns:
                if key == "flag":
                    bitmap = render_country_flag(row.get("_country_code", ""), 30, 20)
                    if bitmap is not None:
                        buffer = io.BytesIO()
                        bitmap.save(buffer, format="PNG")
                        buffer.seek(0)
                        output_row.append(PDFImage(buffer, width=30, height=20))
                    else:
                        output_row.append("")
                else:
                    value = row.get(key, "")
                    needs_rtl = rtl and key in ("country", "description", "sync")
                    output_row.append(Paragraph(shaped(value, rtl_text=needs_rtl), body_style if needs_rtl else body_ltr_style))
            table_data.append(output_row)

        weights = {"no": 28, "server": 135, "latency": 52, "stratum": 40, "flag": 34, "country": 70, "description": 180, "sync": 45}
        total_weight = sum(weights[key] for key in columns)
        available = page_size[0] - 2 * margin
        widths = [available * weights[key] / total_weight for key in columns]
        table = Table(table_data, colWidths=widths, repeatRows=1, hAlign="RIGHT" if rtl else "LEFT")
        table.setStyle(TableStyle([
            ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#e9edf2")),
            ("GRID", (0, 0), (-1, -1), 0.45, colors.HexColor("#cfd5dc")),
            ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
            ("ALIGN", (0, 0), (-1, 0), "CENTER"),
            ("LEFTPADDING", (0, 0), (-1, -1), 4),
            ("RIGHTPADDING", (0, 0), (-1, -1), 4),
            ("TOPPADDING", (0, 0), (-1, -1), 4),
            ("BOTTOMPADDING", (0, 0), (-1, -1), 4),
            ("ROWBACKGROUNDS", (0, 1), (-1, -1), [colors.white, colors.HexColor("#f4f6f8")]),
        ]))
        title = self.t("window_title") + (" — نتایج" if rtl else " — Results")
        story = [Paragraph(shaped(title), title_style), Spacer(1, 7), Paragraph(shaped(dt.datetime.now().strftime("%Y-%m-%d %H:%M:%S"), rtl_text=False), body_ltr_style), Spacer(1, 10), table]
        doc.build(story)

    def _write_results_xlsx(self, path: str) -> None:
        try:
            from openpyxl import Workbook
            from openpyxl.styles import Font, PatternFill, Border, Side, Alignment
            from openpyxl.drawing.image import Image as XLImage
        except ImportError as exc:
            raise RuntimeError("XLSX export requires openpyxl. Rebuild using requirements-build.txt.") from exc
        columns, headers, rows = self._export_rows_and_columns(False)
        workbook = Workbook()
        sheet = workbook.active
        sheet.title = "Results"
        sheet.sheet_view.rightToLeft = self.language == "fa"
        sheet.freeze_panes = "A2"
        sheet.auto_filter.ref = f"A1:{__import__('openpyxl').utils.get_column_letter(len(columns))}{len(rows)+1}"
        header_fill = PatternFill("solid", fgColor="E9EDF2")
        stripe_fill = PatternFill("solid", fgColor="F4F6F8")
        thin = Side(style="thin", color="D4D8DD")
        widths = {"no": 8, "server": 32, "latency": 16, "stratum": 12, "flag": 10, "country": 23, "description": 48, "sync": 16}
        for column_index, (key, header) in enumerate(zip(columns, headers), start=1):
            cell = sheet.cell(1, column_index, header)
            cell.font = Font(name="Calibri", size=11, bold=True, color="20252B")
            cell.fill = header_fill
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            cell.border = Border(left=thin, right=thin, top=thin, bottom=thin)
            sheet.column_dimensions[__import__('openpyxl').utils.get_column_letter(column_index)].width = widths.get(key, 18)
        sheet.row_dimensions[1].height = 25
        for row_index, row in enumerate(rows, start=2):
            sheet.row_dimensions[row_index].height = 21
            for column_index, key in enumerate(columns, start=1):
                value = row.get(key, "")
                cell = sheet.cell(row_index, column_index, value if key != "flag" else "")
                cell.font = Font(name="Calibri", size=10, color="20252B")
                horizontal = "center" if key in ("no", "latency", "stratum", "flag", "sync") else ("right" if self.language == "fa" else "left")
                cell.alignment = Alignment(horizontal=horizontal, vertical="center", wrap_text=(key == "description"))
                cell.border = Border(left=thin, right=thin, top=thin, bottom=thin)
                if row_index % 2 == 1:
                    cell.fill = stripe_fill
                if key == "flag":
                    bitmap = render_country_flag(row.get("_country_code", ""), 36, 24)
                    if bitmap is not None:
                        buffer = io.BytesIO()
                        bitmap.save(buffer, format="PNG")
                        image = XLImage(buffer)
                        image.width, image.height = 36, 24
                        cell.value = None
                        sheet.add_image(image, f"{__import__('openpyxl').utils.get_column_letter(column_index)}{row_index}")
        sheet.sheet_properties.pageSetUpPr.fitToPage = True
        sheet.page_setup.fitToWidth = 1
        sheet.page_setup.fitToHeight = 0
        sheet.page_setup.orientation = "landscape"
        workbook.save(path)

    def _write_results_image(self, path: str, extension: str, quality: int) -> None:
        columns, headers, rows = self._export_rows_and_columns(physical_order=True)
        row_height = 34
        margin = 18
        widths = {"no": 58, "server": 245, "latency": 120, "stratum": 86, "flag": 62, "country": 160, "description": 360, "sync": 95}
        column_widths = [widths.get(key, 120) for key in columns]
        image_width = sum(column_widths) + 2 * margin
        image_height = margin + 62 + 38 + len(rows) * row_height + margin
        if image_width * image_height > 70_000_000 or image_height > 60_000:
            raise RuntimeError(self.t("export_image_too_large"))

        regular_path, bold_path = self._font_paths_for_export()
        font_size = 13 if image_width > 1000 else 11
        body_size = 11
        try:
            font = ImageFont.truetype(regular_path, body_size) if regular_path else ImageFont.load_default()
            header_font = ImageFont.truetype(bold_path or regular_path, font_size) if regular_path else ImageFont.load_default()
            title_font = ImageFont.truetype(bold_path or regular_path, 18) if regular_path else ImageFont.load_default()
        except Exception:
            font = header_font = title_font = ImageFont.load_default()
        palette = {
            "background": "#ffffff", "header": "#e9edf2", "border": "#d4d8dd",
            "stripe": "#f4f6f8", "foreground": "#20252b", "muted": "#5c6670",
            "green": "#176b35", "blue": "#245b91",
        }
        image = Image.new("RGB", (image_width, image_height), palette["background"])
        draw = ImageDraw.Draw(image)
        title = self.t("window_title") + (" — نتایج" if self.language == "fa" else " — Results")
        visual_title = self._export_visual_text(title, self.language == "fa")
        draw.text((image_width - margin if self.language == "fa" else margin, margin + 7), visual_title, font=title_font, fill=palette["foreground"], anchor="ra" if self.language == "fa" else "la")
        stamp = dt.datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        draw.text((margin, margin + 39), stamp, font=font, fill=palette["muted"], anchor="la")
        y = margin + 62
        x = margin
        for key, header, width in zip(columns, headers, column_widths):
            draw.rectangle((x, y, x + width, y + 38), fill=palette["header"], outline=palette["border"], width=1)
            text = self._export_visual_text(header, self.language == "fa")
            anchor = "mm" if key in ("no", "latency", "stratum", "flag", "sync") else ("rm" if self.language == "fa" else "lm")
            tx = x + width // 2 if anchor == "mm" else (x + width - 7 if anchor == "rm" else x + 7)
            draw.text((tx, y + 19), text, font=header_font, fill=palette["foreground"], anchor=anchor)
            x += width
        y += 38
        for row_number, row in enumerate(rows):
            x = margin
            row_fill = palette["stripe"] if row_number % 2 else palette["background"]
            for key, width in zip(columns, column_widths):
                draw.rectangle((x, y, x + width, y + row_height), fill=row_fill, outline=palette["border"], width=1)
                if key == "flag":
                    bitmap = render_country_flag(row.get("_country_code", ""), 36, 24)
                    if bitmap is not None:
                        image.paste(bitmap.convert("RGB"), (x + (width - 36) // 2, y + (row_height - 24) // 2))
                elif key == "sync":
                    label = row.get(key, "")
                    visual = self._export_visual_text(label, self.language == "fa")
                    draw.rounded_rectangle((x + 8, y + 6, x + width - 8, y + row_height - 6), radius=5, fill="#e6eff9", outline="#9bb7d5")
                    draw.text((x + width // 2, y + row_height // 2), visual, font=font, fill=palette["blue"], anchor="mm")
                else:
                    raw = row.get(key, "")
                    rtl_text = self.language == "fa" and key in ("country", "description")
                    visual = self._export_visual_text(raw, rtl_text)
                    anchor = "mm" if key in ("no", "latency", "stratum") else ("rm" if rtl_text else "lm")
                    tx = x + width // 2 if anchor == "mm" else (x + width - 7 if anchor == "rm" else x + 7)
                    draw.text((tx, y + row_height // 2), visual, font=font, fill=palette["foreground"], anchor=anchor)
                x += width
            y += row_height
        if extension == "png":
            # Pillow PNG is always lossless; quality is mapped to compression effort.
            compress_level = max(0, min(9, round((100 - quality) * 9 / 100)))
            image.save(path, format="PNG", optimize=False, compress_level=compress_level)
        else:
            image.save(path, format="JPEG", quality=quality, optimize=True, progressive=True, subsampling=0)

    def close(self) -> None:
        """Request cancellation, release UI resources, and wait asynchronously for workers."""
        if self.closing:
            return
        if self.auto_sync_setup_pending is not None:
            self._message("info", self.t("auto_sync_wait_before_exit"), "auto_sync_title")
            return
        if self.reset_cleanup_pending is not None:
            self._message("info", self.t("reset_cleanup_wait"), "settings_title")
            return
        self.closing = True
        self.shutdown_deadline = time.monotonic() + 25.0

        # Tell all cooperative workers to stop before tearing down Tk widgets.
        self.stop_event.set()
        if self.sync_cancel_event is not None:
            self.sync_cancel_event.set()
        if self.network_test_stop_event is not None:
            self.network_test_stop_event.set()
        if self.update_download_cancel_event is not None:
            self.update_download_cancel_event.set()
        self.remote_download_in_progress = False
        self.network_check_in_progress = False
        self.network_test_in_progress = False
        self.update_download_in_progress = False

        self._unregister_update_toast()

        # Stop the tray first so it cannot schedule callbacks into a closing root.
        if self.tray_icon is not None:
            try:
                self.tray_icon.stop()
            except Exception as exc:
                _raw_log("app_unexpected", f"Tray shutdown: {exc}")
            self.tray_icon = None

        # Cancel every Tk timer that belongs to the application.
        for after_id in (
            self.poll_after_id, self.filter_after_id, self.pulse_after_id,
            self.system_theme_after_id, self.flag_redraw_after_id,
            self.gridline_redraw_after_id, self.network_gridline_redraw_after_id,
            self.auto_sync_watch_after_id, self.update_check_after_id,
            self.shutdown_poll_after_id, self.activation_poll_after_id,
        ):
            if after_id:
                try:
                    self.after_cancel(after_id)
                except tk.TclError:
                    pass
        self.poll_after_id = self.filter_after_id = self.pulse_after_id = None
        self.system_theme_after_id = self.flag_redraw_after_id = None
        self.gridline_redraw_after_id = self.network_gridline_redraw_after_id = None
        self.shutdown_poll_after_id = None
        self.activation_poll_after_id = None
        self.update_check_after_id = None
        self.auto_sync_watch_after_id = None

        # Cancel callbacks bound to every widget/window before any Tcl commands disappear.
        for owner_key, callback_ids in list(self._tracked_after_ids.items()):
            for after_id in list(callback_ids):
                try:
                    self.after_cancel(after_id)
                except tk.TclError:
                    pass
        self._tracked_after_ids.clear()

        # Destroy all child top-level windows, including transient dialogs not stored in fields.
        try:
            for child in list(self.winfo_children()):
                if isinstance(child, tk.Toplevel):
                    try:
                        child.grab_release()
                        child.destroy()
                    except tk.TclError:
                        pass
        except tk.TclError:
            pass

        self.sync_wait = None
        self.settings_dialog = None
        self.remote_dialog = None
        self.network_dialog = None
        self.network_tree = None
        self.network_gridline_widgets.clear()
        self.table_gridline_widgets.clear()

        # Stop any child processes (w32time commands, helper processes, etc.).
        kill_active_processes()

        # Drop queued UI events; the workers observe self.closing and will not enqueue more.
        while True:
            try:
                self.events.get_nowait()
            except queue.Empty:
                break

        try:
            self.withdraw()
        except tk.TclError:
            pass
        self._wait_for_background_shutdown()

    def _wait_for_background_shutdown(self) -> None:
        """Let bounded I/O and worker finally-blocks finish without freezing the UI thread."""
        if not self.closing:
            return
        with self.background_threads_lock:
            alive = [thread for thread in self.background_threads if thread.is_alive()]

        if alive and time.monotonic() < self.shutdown_deadline:
            try:
                self.shutdown_poll_after_id = self.after(100, self._wait_for_background_shutdown)
                return
            except tk.TclError:
                pass

        if alive:
            names = ", ".join(f"{thread.name} (alive)" for thread in alive)
            _raw_log("shutdown_thread_timeout", f"Workers did not finish before shutdown deadline: {names}")
        # Remove a partially downloaded updater if the user exits before installation.
        pending_update = self.update_download_path
        self.update_download_path = None
        if pending_update:
            try:
                if os.path.isfile(pending_update):
                    os.remove(pending_update)
            except OSError as exc:
                _raw_log("app_unexpected", f"Pending update cleanup failed: {exc}")
        # A second pass catches any process registered while shutdown was being requested.
        kill_active_processes()
        try:
            self.destroy()
        except tk.TclError:
            pass


_SINGLE_INSTANCE_HANDLE = None
_SINGLE_INSTANCE_ACTIVATION_EVENT_HANDLE = None


def acquire_single_instance() -> bool:
    """Acquire the OS-wide GUI mutex before any interactive application UI is created.

    The mutex name is independent of the executable/script path. Consequently,
    launching another copied installation from another folder cannot create a
    second interactive TimeServerTester instance in any logged-on Windows session.
    The scheduled --auto-sync-helper is a separate, short-lived system worker and
    intentionally bypasses the interactive GUI mutex.
    """
    global _SINGLE_INSTANCE_HANDLE, _SINGLE_INSTANCE_ACTIVATION_EVENT_HANDLE
    if os.name != "nt":
        return True
    import ctypes
    kernel32 = ctypes.WinDLL("kernel32", use_last_error=True)
    create_mutex = kernel32.CreateMutexW
    create_mutex.argtypes = [ctypes.c_void_p, ctypes.c_bool, ctypes.c_wchar_p]
    create_mutex.restype = ctypes.c_void_p
    ctypes.set_last_error(0)
    handle = create_mutex(None, False, SINGLE_INSTANCE_MUTEX_NAME)
    last_error = ctypes.get_last_error()
    if not handle:
        _raw_log("app_unexpected", f"Could not create the single-instance mutex (WinError {last_error}). Refusing a second GUI instance.")
        return False  # Fail closed: never allow a duplicate when exclusivity is uncertain.
    if last_error == 183:  # ERROR_ALREADY_EXISTS
        kernel32.CloseHandle.argtypes = [ctypes.c_void_p]
        kernel32.CloseHandle(handle)
        return False

    create_event = kernel32.CreateEventW
    create_event.argtypes = [ctypes.c_void_p, ctypes.c_bool, ctypes.c_bool, ctypes.c_wchar_p]
    create_event.restype = ctypes.c_void_p
    activation_event = create_event(None, True, False, SINGLE_INSTANCE_ACTIVATION_EVENT_NAME)
    if not activation_event:
        kernel32.CloseHandle.argtypes = [ctypes.c_void_p]
        kernel32.CloseHandle(handle)
        error_code = ctypes.get_last_error()
        _raw_log("app_unexpected", f"Could not create single-instance activation event (WinError {error_code}). Refusing startup.")
        return False
    kernel32.ResetEvent.argtypes = [ctypes.c_void_p]
    kernel32.ResetEvent.restype = ctypes.c_bool
    kernel32.ResetEvent(activation_event)
    kernel32.CloseHandle.argtypes = [ctypes.c_void_p]
    _SINGLE_INSTANCE_HANDLE = (kernel32, handle, activation_event)
    _SINGLE_INSTANCE_ACTIVATION_EVENT_HANDLE = activation_event
    return True


def activate_existing_instance() -> bool:
    """Signal the already-running UI, then let the duplicate launcher exit immediately."""
    if os.name != "nt":
        return False
    try:
        import ctypes
        kernel32 = ctypes.WinDLL("kernel32", use_last_error=True)
        kernel32.OpenEventW.argtypes = [ctypes.c_uint, ctypes.c_bool, ctypes.c_wchar_p]
        kernel32.OpenEventW.restype = ctypes.c_void_p
        event_handle = kernel32.OpenEventW(0x0002, False, SINGLE_INSTANCE_ACTIVATION_EVENT_NAME)  # EVENT_MODIFY_STATE
        if event_handle:
            try:
                kernel32.SetEvent.argtypes = [ctypes.c_void_p]
                kernel32.SetEvent.restype = ctypes.c_bool
                kernel32.CloseHandle.argtypes = [ctypes.c_void_p]
                if kernel32.SetEvent(event_handle):
                    return True
            finally:
                kernel32.CloseHandle.argtypes = [ctypes.c_void_p]
                kernel32.CloseHandle(event_handle)

        # Fallback for an older compatible instance without the activation event.
        settings = load_settings()
        language = settings.get("language", "fa")
        title = f"{tr('window_title', language)} v{APP_VERSION}"
        user32 = ctypes.WinDLL("user32", use_last_error=True)
        user32.FindWindowW.argtypes = [ctypes.c_wchar_p, ctypes.c_wchar_p]
        user32.FindWindowW.restype = ctypes.c_void_p
        user32.ShowWindow.argtypes = [ctypes.c_void_p, ctypes.c_int]
        user32.ShowWindow.restype = ctypes.c_bool
        user32.SetForegroundWindow.argtypes = [ctypes.c_void_p]
        user32.SetForegroundWindow.restype = ctypes.c_bool
        hwnd = user32.FindWindowW(None, title)
        if hwnd:
            user32.ShowWindow(hwnd, 9)  # SW_RESTORE
            user32.SetForegroundWindow(hwnd)
            return True
    except Exception as exc:
        _raw_log("app_unexpected", f"Could not activate the existing application instance: {exc}")
    return False


def _show_standalone_message(title: str, message: str, language: str = "fa") -> None:
    """Show a localized startup message without relying on Windows MessageBox layout."""
    root = None
    try:
        root = tk.Tk()
        root.title(title)
        root.resizable(False, False)
        align = "e" if language == "fa" else "w"
        justify = "right" if language == "fa" else "left"
        try:
            icon_path = resource_path("timeserver.ico")
            if os.path.isfile(icon_path):
                root.iconbitmap(icon_path)
        except Exception:
            pass
        frame = ttk.Frame(root, padding=18)
        frame.pack(fill="both", expand=True)
        label = ttk.Label(frame, text=message, wraplength=460, anchor=align, justify=justify)
        label.pack(fill="x", pady=(0, 14))
        button = ttk.Button(frame, text=tr("ok", language), command=root.destroy)
        button.pack(anchor="center")
        root.update_idletasks()
        width, height = root.winfo_reqwidth(), root.winfo_reqheight()
        sw, sh = root.winfo_screenwidth(), root.winfo_screenheight()
        root.geometry(f"{width}x{height}+{max(0,(sw-width)//2)}+{max(0,(sh-height)//2)}")
        root.bind("<Escape>", lambda _event: root.destroy())
        root.bind("<Return>", lambda _event: root.destroy())
        root.mainloop()
    except Exception as exc:
        _raw_log("app_crash", f"Could not show standalone message: {exc}")
    finally:
        if root is not None:
            try:
                root.destroy()
            except tk.TclError:
                pass


def release_single_instance() -> None:
    global _SINGLE_INSTANCE_HANDLE, _SINGLE_INSTANCE_ACTIVATION_EVENT_HANDLE
    if _SINGLE_INSTANCE_HANDLE is not None:
        kernel32, mutex_handle, event_handle = _SINGLE_INSTANCE_HANDLE
        try:
            kernel32.CloseHandle.argtypes = [__import__("ctypes").c_void_p]
            if event_handle:
                kernel32.CloseHandle(event_handle)
            if mutex_handle:
                kernel32.CloseHandle(mutex_handle)
        except Exception as exc:
            _raw_log("app_unexpected", f"Single-instance handle cleanup failed: {exc}")
        _SINGLE_INSTANCE_HANDLE = None
    _SINGLE_INSTANCE_ACTIVATION_EVENT_HANDLE = None


# Load the editable error dictionary and ensure the first-run log exists before UI creation.
_ensure_log_file()
_install_crash_logging()
ERROR_CATALOG = load_error_catalog()

if __name__ == "__main__":
    try:
        if "--auto-sync-helper" in sys.argv:
            raise SystemExit(run_auto_sync_helper())
        if not acquire_single_instance():
            activate_existing_instance()
            raise SystemExit(0)
        App().mainloop()
    except Exception as exc:
        details = "".join(traceback.format_exception(type(exc), exc, exc.__traceback__))
        _raw_log("app_crash", details)
        try:
            language = detect_system_language()
            _show_standalone_message(tr("error_title", language), error_text("app_unexpected", language, detail=str(exc)), language)
        except Exception:
            pass
    finally:
        release_single_instance()
