#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
更新日期：2026.04.06
批量预览打印工具 V1.2 
"""

import tkinter as tk
from tkinter import ttk, messagebox, scrolledtext
import os
import shutil
import threading
import time
import requests
import json
from http.server import BaseHTTPRequestHandler, HTTPServer
from datetime import datetime
import traceback
import sys
import subprocess
import platform
import queue
from pathlib import Path
from urllib.parse import urlparse
import ctypes

try:
    import win32print
    import win32api
except ImportError:
    win32print = None

# 尝试导入Word COM（用于静默打印/导出）
try:
    import win32com.client
    from win32com.client import constants
    WORD_COM_AVAILABLE = True
except ImportError:
    WORD_COM_AVAILABLE = False

# 全局配置
BASE_SAVE_DIR = os.getcwd()
PORT = 19889
HTTP_SERVER = None
LOG_DIR = os.path.join(BASE_SAVE_DIR, "log")

if not os.path.exists(LOG_DIR):
    os.makedirs(LOG_DIR)

def get_log_file_sequence():
    today = datetime.now().strftime("%Y%m%d")
    count = 1
    while True:
        log_file = os.path.join(LOG_DIR, f"{today}_{count}.log")
        if not os.path.exists(log_file):
            return count
        count += 1

LOG_DATE = datetime.now().strftime("%Y%m%d")
LOG_SEQUENCE = get_log_file_sequence()
LOG_FILE_PATH = os.path.join(LOG_DIR, f"{LOG_DATE}_{LOG_SEQUENCE}.log")

def setup_redirection():
    global LOG_FILE_PATH
    try:
        if not os.path.exists(LOG_DIR):
            os.makedirs(LOG_DIR)
        log_fd = open(LOG_FILE_PATH, 'a', encoding='utf-8')
        sys.stdout = log_fd
        sys.stderr = log_fd
        timestamp = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        sys.stdout.write(f"\n\n========== {timestamp} 程序启动 ==========\n")
        sys.stdout.flush()
    except Exception as e:
        if sys.__stderr__:
            sys.__stderr__.write(f"重定向输出失败: {e}\n")

setup_redirection()

# 花指令（保留原样）
def fake_func1():
    import random
    a = [random.randint(1, 100) for _ in range(10)]
    b = [x * 2 for x in a if x % 2 == 0]
    c = {k: v for k, v in enumerate(b)}
    del a, b, c

def fake_func2():
    try:
        d = 1 / 1
        if d > 0:
            pass
    except:
        pass

fake_func1()
fake_func2()
_garbage = [b'\x00\x01\x02', 'fake_string', 0xdeadbeef]
if len(_garbage) > 0:
    pass
del _garbage

# 允许的域名列表（内置）
ALLOWED_DOMAINS = [
    "*.hxqcy.com",
    "qcy.gd77hub.com",
    "testqcy.gd77hub.com"
]

def is_domain_allowed(url):
    try:
        parsed_url = urlparse(url)
        domain = parsed_url.netloc
        if ':' in domain:
            domain = domain.split(':')[0]
        allowed_domains = ALLOWED_DOMAINS.copy()
        for allowed_domain in allowed_domains:
            if allowed_domain.startswith('*.'):
                base_domain = allowed_domain[2:]
                if domain.endswith('.' + base_domain) or domain == base_domain:
                    return True
            elif domain == allowed_domain:
                return True
        return False
    except Exception as e:
        print(f"域名检查失败: {e}")
        return False

# HTTP请求处理器
class RequestHandler(BaseHTTPRequestHandler):
    def _is_request_allowed(self):
        origin = self.headers.get('Origin')
        referer = self.headers.get('Referer')
        source = origin or referer
        if not source:
            if self.server.ui_instance:
                self.server.ui_instance.log("❌ 请求解析失败")
            return False
        try:
            parsed = urlparse(source)
            domain = parsed.netloc or parsed.path
            if ':' in domain:
                domain = domain.split(':')[0]
            allowed = is_domain_allowed(f"http://{domain}/")
            if allowed:
                if self.server.ui_instance:
                    self.server.ui_instance.log(f"✅ 允许的来源域名：{domain}")
            else:
                if self.server.ui_instance:
                    self.server.ui_instance.log(f"🚫 拒绝的来源域名：{domain}")
            return allowed
        except Exception as e:
            if self.server.ui_instance:
                self.server.ui_instance.log(f"❌ 解析来源域名失败：{source} -> {e}")
            return False

    def _send_response(self, status_code=200, response_data=None):
        self.send_response(status_code)
        self.send_header('Content-Type', 'application/json; charset=utf-8')
        self.send_header('Access-Control-Allow-Origin', '*')
        self.send_header('Access-Control-Allow-Methods', 'GET, POST, OPTIONS')
        self.send_header('Access-Control-Allow-Headers', 'Content-Type')
        self.end_headers()
        if response_data is None:
            response_data = {"status": "success"}
        self.wfile.write(json.dumps(response_data).encode('utf-8'))

    def do_OPTIONS(self):
        self._send_response(200)

    def do_GET(self):
        try:
            if self.path == '/api/connect':
                if not self._is_request_allowed():
                    self._send_response(403, {"status": "error", "msg": "域名未授权"})
                    return
                if self.server.ui_instance:
                    self.server.ui_instance.log("✅ 收到发送端连接测试请求")
                self._send_response(200, {"status": "success", "msg": "已连接"})
            else:
                self._send_response(404, {"status": "error", "msg": "接口不存在"})
        except Exception as e:
            error_msg = f"GET请求处理失败：{str(e)}"
            self._send_response(500, {"status": "error", "msg": error_msg})
            try:
                with open(LOG_FILE_PATH, 'a', encoding='utf-8') as f:
                    f.write(f"[{datetime.now()}] {error_msg}\n")
                    traceback.print_exc(file=f)
            except:
                pass

    def do_POST(self):
        try:
            if self.path == '/api/printDoc':
                if not self._is_request_allowed():
                    self._send_response(403, {"status": "error", "msg": "域名未授权"})
                    return
                content_length = int(self.headers.get('Content-Length', 0))
                post_data = self.rfile.read(content_length).decode('utf-8')
                data = json.loads(post_data) if post_data else {}
                if "file_list" not in data:
                    self._send_response(400, {"status": "error", "msg": "缺少file_list参数"})
                    return
                file_urls = data["file_list"]
                notice_id = data.get("noticeId", "")
                if self.server.ui_instance:
                    self.server.ui_instance.log(f"📥 收到打印请求：{len(file_urls)}个文件，noticeId：{notice_id}")
                allowed_file_count = 0
                for idx, file_url in enumerate(file_urls):
                    if not file_url.endswith(".docx"):
                        if self.server.ui_instance:
                            self.server.ui_instance.log(f"❌ 跳过非docx文件：{file_url}")
                        continue
                    allowed_file_count += 1
                    today = datetime.now().strftime("%Y%m%d")
                    date_dir = os.path.join(BASE_SAVE_DIR, "received_documents", today)
                    if not os.path.exists(date_dir):
                        os.makedirs(date_dir)
                    file_name = os.path.basename(file_url)
                    name, ext = os.path.splitext(file_name)
                    receive_datetime = datetime.now().strftime("%Y%m%d_%H%M%S")
                    save_name = f"{name}{ext}" if self.server.ui_instance.unique_names else f"{name}{ext}"
                    save_path = os.path.join(date_dir, save_name)
                    threading.Thread(
                        target=self.download_file,
                        args=(file_url, save_path, save_name, receive_datetime),
                        daemon=True
                    ).start()
                if self.server.ui_instance:
                    self.server.ui_instance.log(f"✅ 接收任务提交完成：{allowed_file_count}/{len(file_urls)}个文件符合要求")
                self._send_response(200, {"status": "success", "msg": "文件接收任务已提交"})
            else:
                self._send_response(404, {"status": "error", "msg": "接口不存在"})
        except Exception as e:
            error_msg = f"POST请求处理失败：{str(e)}"
            try:
                with open(LOG_FILE_PATH, 'a', encoding='utf-8') as f:
                    f.write(f"[{datetime.now()}] {error_msg}\n")
                    traceback.print_exc(file=f)
            except:
                pass
            self._send_response(500, {"status": "error", "msg": error_msg})

    def download_file(self, file_url, save_path, save_name, receive_datetime):
        try:
            if self.server.ui_instance:
                self.server.ui_instance.log(f"📥 开始下载：{file_url} → 接收时间[{receive_datetime}]")
            response = requests.get(file_url, timeout=30, stream=True)
            response.raise_for_status()
            with open(save_path, 'wb') as f:
                for chunk in response.iter_content(chunk_size=4096):
                    if chunk:
                        f.write(chunk)
            if self.server.ui_instance:
                doc_info = {
                    'path': save_path,
                    'name': save_name,
                    'size': os.path.getsize(save_path),
                    'date': datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                    'status': '待打印',
                    'receive_datetime': receive_datetime,
                    'source_url': file_url
                }
                self.server.ui_instance.document_queue.put(doc_info)
        except Exception as e:
            error_msg = f"下载失败：{file_url} -> {str(e)}"
            if self.server.ui_instance:
                self.server.ui_instance.log(f"❌ {error_msg}")
            try:
                with open(LOG_FILE_PATH, 'a', encoding='utf-8') as f:
                    f.write(f"[{datetime.now()}] {error_msg}\n")
                    traceback.print_exc(file=f)
            except:
                pass

# 文档打印机类（修正版：PDF打印机无弹窗）
class DocumentPrinter:
    def __init__(self, ui_instance=None):
        self.ui_instance = ui_instance
        self.default_printer = self.get_system_default_printer()

    def get_system_default_printer(self):
        if platform.system() != "Windows" or not win32print:
            return None
        try:
            return win32print.GetDefaultPrinter()
        except Exception as e:
            if self.ui_instance:
                self.ui_instance.log(f"获取默认打印机失败：{str(e)}")
            return None

    def get_printer_list(self):
        if platform.system() != "Windows" or not win32print:
            return []
        try:
            printers = []
            for printer_info in win32print.EnumPrinters(win32print.PRINTER_ENUM_LOCAL | win32print.PRINTER_ENUM_CONNECTIONS):
                printers.append(printer_info[2])
            return printers
        except Exception as e:
            if self.ui_instance:
                self.ui_instance.log(f"获取打印机列表失败：{str(e)}")
            return []

    def print_document(self, file_path, printer_name=None):
        """
        后台静默打印或导出PDF（无弹窗）
        - 普通打印机：使用 Word COM 静默打印
        - PDF打印机：直接导出PDF文件到 print/ 目录
        """
        try:
            if not printer_name:
                printer_name = self.default_printer
            if not printer_name:
                if self.ui_instance:
                    self.ui_instance.log("❌ 未选择打印机")
                return False

            file_name = os.path.basename(file_path)
            if self.ui_instance:
                self.ui_instance.log(f"🖨️ 开始后台处理：{file_name} → {printer_name}")

            # 检测是否为 PDF 虚拟打印机
            is_pdf_printer = any(keyword in printer_name.lower() for keyword in
                                 ['pdf', 'adobe pdf', 'microsoft print to pdf', 'foxit pdf', 'cute pdf'])

            if WORD_COM_AVAILABLE:
                word = None
                try:
                    word = win32com.client.Dispatch("Word.Application")
                    word.Visible = False
                    word.DisplayAlerts = False

                    doc = word.Documents.Open(file_path)

                    if is_pdf_printer:
                        # 直接导出为 PDF（无弹窗）
                        print_dir = os.path.join(BASE_SAVE_DIR, "print")
                        if not os.path.exists(print_dir):
                            os.makedirs(print_dir)

                        base_name = os.path.splitext(file_name)[0]
                        output_pdf = os.path.join(print_dir, f"{base_name}.pdf")
                        counter = 1
                        while os.path.exists(output_pdf):
                            output_pdf = os.path.join(print_dir, f"{base_name}_{counter}.pdf")
                            counter += 1

                        # 使用 ExportAsFixedFormat 导出为 PDF
                        doc.ExportAsFixedFormat(
                            OutputFileName=output_pdf,
                            ExportFormat=17,          # wdExportFormatPDF
                            OpenAfterExport=False,
                            OptimizeFor=0,            # wdExportOptimizeForPrint
                            Range=0,                  # wdExportAllDocument
                            From=1, To=1,
                            Item=0,                   # wdExportDocumentContent
                            IncludeDocProps=True,
                            KeepIRM=True,
                            CreateBookmarks=0,        # wdExportCreateNoBookmarks
                            DocStructureTags=True,
                            BitmapMissingFonts=True,
                            UseISO19005_1=False
                        )
                        if self.ui_instance:
                            self.ui_instance.log(f"✅ PDF 已导出至：{output_pdf}")
                    else:
                        # 真实打印机：静默打印
                        doc.PrintOut(
                            Background=False,
                            PrinterName=printer_name
                        )
                        if self.ui_instance:
                            self.ui_instance.log(f"✅ 打印任务已提交：{file_name}")

                    doc.Close(SaveChanges=False)
                    return True

                except Exception as e:
                    if self.ui_instance:
                        self.ui_instance.log(f"⚠️ Word COM 处理失败，尝试回退方法：{str(e)}")
                    return self._fallback_print(file_path, printer_name)
                finally:
                    if word:
                        word.Quit()
            else:
                return self._fallback_print(file_path, printer_name)

        except Exception as e:
            if self.ui_instance:
                self.ui_instance.log(f"❌ 处理失败：{str(e)}")
            return False

    def _fallback_print(self, file_path, printer_name=None):
        """回退打印方法（可能弹窗）"""
        try:
            if platform.system() == "Windows":
                if printer_name:
                    win32api.ShellExecute(0, "print", file_path, f'"{printer_name}"', ".", 0)
                else:
                    os.startfile(file_path, "print")
                if self.ui_instance:
                    self.ui_instance.log(f"✅ 使用系统打印方式提交：{os.path.basename(file_path)}")
                return True
            else:
                if self.ui_instance:
                    self.ui_instance.log("非 Windows 系统不支持打印")
                return False
        except Exception as e:
            if self.ui_instance:
                self.ui_instance.log(f"回退打印也失败：{str(e)}")
            return False

    # ========== 设置默认打印机相关方法（保留原样）==========
    def set_default_printer(self, printer_name):
        if platform.system() != "Windows" or not win32print:
            return False
        try:
            is_admin = self.is_windows_admin()
            if not is_admin:
                if self.ui_instance:
                    self.ui_instance.log("⚠️ 需要管理员权限来设置默认打印机")
                return self.set_default_printer_via_powershell(printer_name)
            win32print.SetDefaultPrinter(printer_name)
            self.default_printer = printer_name
            if self.ui_instance:
                self.ui_instance.log(f"🖨️ 默认打印机已设置为：{printer_name}")
            return True
        except Exception as e:
            if self.ui_instance:
                self.ui_instance.log(f"设置默认打印机失败：{str(e)}")
            return self.set_default_printer_via_powershell(printer_name)

    def is_windows_admin(self):
        if platform.system() != "Windows":
            return False
        try:
            return ctypes.windll.shell32.IsUserAnAdmin()
        except:
            return False

    def set_default_printer_via_powershell(self, printer_name):
        try:
            if platform.system() != "Windows":
                return False
            powershell_cmd = f"powershell -Command \"(New-Object -ComObject WScript.Network).SetDefaultPrinter('{printer_name}')\""
            result = subprocess.run(powershell_cmd, shell=True, capture_output=True, text=True, timeout=10)
            if result.returncode == 0:
                self.default_printer = printer_name
                if self.ui_instance:
                    self.ui_instance.log(f"🖨️ 通过PowerShell设置默认打印机为：{printer_name}")
                return True
            else:
                if self.ui_instance:
                    self.ui_instance.log(f"PowerShell设置默认打印机失败：{result.stderr}")
                return self.set_default_printer_via_rundll32(printer_name)
        except Exception as e:
            if self.ui_instance:
                self.ui_instance.log(f"PowerShell设置打印机失败：{str(e)}")
            return False

    def set_default_printer_via_rundll32(self, printer_name):
        try:
            import tempfile
            import atexit
            vbs_script = f'''
            Set objNetwork = CreateObject("WScript.Network")
            objNetwork.SetDefaultPrinter "{printer_name}"
            '''
            with tempfile.NamedTemporaryFile(mode='w', suffix='.vbs', delete=False) as f:
                f.write(vbs_script)
                vbs_file = f.name
            atexit.register(os.unlink, vbs_file)
            result = subprocess.run(['cscript', '//Nologo', vbs_file], capture_output=True, text=True, timeout=10)
            if result.returncode == 0:
                self.default_printer = printer_name
                if self.ui_instance:
                    self.ui_instance.log(f"🖨️ 通过VBS脚本设置默认打印机为：{printer_name}")
                return True
            else:
                if self.ui_instance:
                    self.ui_instance.log(f"VBS脚本设置默认打印机失败：{result.stderr}")
                return False
        except Exception as e:
            if self.ui_instance:
                self.ui_instance.log(f"VBS脚本设置打印机失败：{str(e)}")
            return False

# 全局异常捕获
def setup_global_exception_handler(ui_instance=None):
    def handle_exception(exc_type, exc_value, exc_traceback):
        if issubclass(exc_type, KeyboardInterrupt):
            sys.__excepthook__(exc_type, exc_value, exc_traceback)
            return
        error_msg = f"[{datetime.now()}] 未捕获异常：\n"
        error_msg += ''.join(traceback.format_exception(exc_type, exc_value, exc_traceback))
        with open(LOG_FILE_PATH, 'a', encoding='utf-8') as f:
            f.write(error_msg + "\n" + "="*50 + "\n")
        try:
            root_temp = tk.Tk()
            root_temp.withdraw()
            messagebox.showerror(
                "程序异常",
                f"程序出现错误，已记录日志到：{LOG_FILE_PATH}\n\n错误摘要：{str(exc_value)[:100]}"
            )
            root_temp.destroy()
        except:
            pass
    sys.excepthook = handle_exception

class ModernWordDocReceiverPreviewer:
    def __init__(self):
        self.check_dependencies()
        self.unique_names = True
        self.documents = []
        self.current_index = -1
        self.document_queue = queue.Queue()

        self.root = tk.Tk()
        self.root.title("批量预览打印工具 V1.2")
        self.root.geometry("1600x800")
        self._set_window_icon()
        self.root.protocol("WM_DELETE_WINDOW", self._on_closing)

        self.document_printer = DocumentPrinter(self)

        # 创建 print 输出目录（用于 PDF 打印机自动保存）
        self.print_dir = os.path.join(BASE_SAVE_DIR, "print")
        if not os.path.exists(self.print_dir):
            os.makedirs(self.print_dir)

        self._setup_ui()
        setup_global_exception_handler(self)
        self._start_queue_listener()
        self.start_http_server()
        self._load_existing_documents()
        self.log("👋 程序启动")
        self.log(f"🔐 内置白名单域名：{', '.join(ALLOWED_DOMAINS)}")
        threading.Thread(target=self.load_allowed_domains_from_remote, daemon=True).start()

    def load_allowed_domains_from_remote(self):
        urls = [
            "http://svr.hxqcy.com:20001/license/yzy-2026.txt",
            "https://file.hxqcy.com/license/yzy-2026.txt"
        ]
        for url in urls:
            try:
                response = requests.get(url, timeout=10)
                response.raise_for_status()
                lines = response.text.strip().splitlines()
                domains = []
                for line in lines:
                    line = line.strip()
                    if line and not line.startswith('#'):
                        domains.append(line)
                if domains:
                    global ALLOWED_DOMAINS
                    ALLOWED_DOMAINS = domains
                    self.log(f"✅ 从远程加载白名单域名成功，共{len(domains)}个域名 ")
                    self.log(f"🔐 当前白名单域名：{', '.join(ALLOWED_DOMAINS)}")
                    if not self.documents:
                        self._show_welcome_message()
                    return
                else:
                    self.log(f"⚠️ 远程域名列表为空 (URL: {url})，继续尝试下一个...")
            except Exception as e:
                self.log(f"❌ 加载远程域名列表失败 (URL: {url}): {e}，继续尝试下一个...")
        self.log("⚠️ 所有远程域名列表加载失败，继续使用默认列表")

    def _set_window_icon(self):
        try:
            if platform.system() == "Windows":
                import ctypes
                ctypes.windll.shell32.SetCurrentProcessExplicitAppUserModelID("DocReceiver.2.0")
        except:
            pass

    def check_dependencies(self):
        required_packages = [("requests", "requests")]
        if platform.system() == "Windows":
            required_packages.append(("win32print", "pywin32"))
        missing = []
        for import_name, pkg_name in required_packages:
            try:
                __import__(import_name)
            except ImportError:
                missing.append(pkg_name)
        if missing:
            messagebox.showerror(
                "缺少依赖",
                f"请先安装以下必要依赖：\n{', '.join(missing)}\n\n安装命令：\npip install {' '.join(missing)}"
            )
            sys.exit(1)
        if not WORD_COM_AVAILABLE:
            self.log("⚠️ 未找到 win32com.client，静默打印功能将使用系统回退方式。")

    def _setup_ui(self):
        main_frame = ttk.Frame(self.root, padding="10")
        main_frame.grid(row=0, column=0, sticky=(tk.W, tk.E, tk.N, tk.S))
        self.root.columnconfigure(0, weight=1)
        self.root.rowconfigure(0, weight=1)
        main_frame.columnconfigure(1, weight=1)
        main_frame.rowconfigure(1, weight=1)

        toolbar = ttk.Frame(main_frame)
        toolbar.grid(row=0, column=0, columnspan=3, sticky=(tk.W, tk.E), pady=(0, 10))

        ttk.Button(toolbar, text="刷新列表", command=self._refresh_document_list).pack(side=tk.LEFT, padx=2)
        ttk.Button(toolbar, text="清空列表", command=self._clear_list).pack(side=tk.LEFT, padx=2)
        ttk.Separator(toolbar, orient=tk.VERTICAL).pack(side=tk.LEFT, padx=10, fill=tk.Y)
        ttk.Button(toolbar, text=" 全选 (Ctrl+A) ", command=self._select_all).pack(side=tk.LEFT, padx=2)
        ttk.Button(toolbar, text="批量预览选中", command=self._batch_preview_selected).pack(side=tk.LEFT, padx=2)
        ttk.Button(toolbar, text="批量打印选中", command=self._print_selected_multiple).pack(side=tk.LEFT, padx=2)
        ttk.Button(toolbar, text="批量删除选中", command=self._delete_selected).pack(side=tk.LEFT, padx=2)
        ttk.Separator(toolbar, orient=tk.VERTICAL).pack(side=tk.LEFT, padx=10, fill=tk.Y)

        ttk.Label(toolbar, text="打印机:").pack(side=tk.LEFT, padx=2)
        self.printer_var = tk.StringVar()
        printers = self.document_printer.get_printer_list()
        self.printer_combo = ttk.Combobox(toolbar, textvariable=self.printer_var,
                                          values=printers, state="readonly", width=20)
        if self.document_printer.default_printer:
            self.printer_var.set(self.document_printer.default_printer)
        self.printer_combo.pack(side=tk.LEFT, padx=2)
        ttk.Button(toolbar, text="刷新打印机", command=self._refresh_printers).pack(side=tk.LEFT, padx=2)
        if platform.system() == "Windows":
            ttk.Button(toolbar, text=" 设置默认打印机 ", command=self._set_default_printer).pack(side=tk.LEFT, padx=2)

        self.status_label = ttk.Label(toolbar, text="就绪")
        self.status_label.pack(side=tk.RIGHT, padx=10)

        left_frame = ttk.Frame(main_frame)
        left_frame.grid(row=1, column=0, sticky=(tk.W, tk.E, tk.N, tk.S), padx=(0, 10))
        list_header = ttk.Frame(left_frame)
        list_header.pack(fill=tk.X, pady=(0, 5))
        ttk.Label(list_header, text="接收文档列表", font=("Arial", 10, "bold")).pack(side=tk.LEFT)
        self.doc_count_label = ttk.Label(list_header, text="0 个文档")
        self.doc_count_label.pack(side=tk.RIGHT)

        list_container = ttk.Frame(left_frame)
        list_container.pack(fill=tk.BOTH, expand=True)
        columns = ("name", "date", "size", "status")
        self.tree = ttk.Treeview(list_container, columns=columns, show="headings", height=20)
        self.tree.heading("name", text="文件名")
        self.tree.heading("date", text="接收时间")
        self.tree.heading("size", text="大小")
        self.tree.heading("status", text="状态")
        self.tree.column("name", width=250, minwidth=150)
        self.tree.column("date", width=140, minwidth=100)
        self.tree.column("size", width=80, minwidth=60)
        self.tree.column("status", width=80, minwidth=60)

        tree_scroll_y = ttk.Scrollbar(list_container, orient=tk.VERTICAL, command=self.tree.yview)
        tree_scroll_x = ttk.Scrollbar(list_container, orient=tk.HORIZONTAL, command=self.tree.xview)
        self.tree.configure(yscrollcommand=tree_scroll_y.set, xscrollcommand=tree_scroll_x.set)
        self.tree.grid(row=0, column=0, sticky=(tk.W, tk.E, tk.N, tk.S))
        tree_scroll_y.grid(row=0, column=1, sticky=(tk.N, tk.S))
        tree_scroll_x.grid(row=1, column=0, sticky=(tk.W, tk.E))
        list_container.columnconfigure(0, weight=1)
        list_container.rowconfigure(0, weight=1)

        self.tree.bind('<<TreeviewSelect>>', self._on_document_select)
        self.tree.bind('<Double-Button-1>', self._on_double_click)
        self.tree.bind('<Control-a>', self._select_all)
        self.tree.bind('<Control-A>', self._select_all)
        self.tree.bind('<Button-3>', self._show_context_menu)
        self.context_menu = tk.Menu(self.root, tearoff=0)
        self.context_menu.add_command(label="预览文档", command=self._preview_selected)
        self.context_menu.add_command(label="打开文档", command=self._open_selected_file)
        self.context_menu.add_command(label="打开所在文件夹", command=self._open_file_location)
        self.context_menu.add_separator()
        self.context_menu.add_command(label="打印文档", command=self._print_selected)
        self.context_menu.add_command(label="删除文档", command=self._delete_selected)
        self.context_menu.add_separator()
        self.context_menu.add_command(label="全选 (Ctrl+A)", command=self._select_all)
        self.context_menu.add_separator()
        self.context_menu.add_command(label="刷新列表", command=self._refresh_document_list)

        right_frame = ttk.Frame(main_frame)
        right_frame.grid(row=1, column=1, sticky=(tk.W, tk.E, tk.N, tk.S))
        control_frame = ttk.Frame(right_frame)
        control_frame.pack(fill=tk.X, pady=(0, 5))
        nav_frame = ttk.Frame(control_frame)
        nav_frame.pack(side=tk.LEFT)
        self.prev_btn = ttk.Button(nav_frame, text="◀ 上一个", command=self._prev_document, width=8, state=tk.DISABLED)
        self.prev_btn.pack(side=tk.LEFT, padx=2)
        self.next_btn = ttk.Button(nav_frame, text="下一个 ▶", command=self._next_document, width=8, state=tk.DISABLED)
        self.next_btn.pack(side=tk.LEFT, padx=2)
        self.page_label = ttk.Label(control_frame, text="文档 0/0")
        self.page_label.pack(side=tk.LEFT, padx=20)
        action_frame = ttk.Frame(control_frame)
        action_frame.pack(side=tk.RIGHT)
        ttk.Button(action_frame, text="打印", command=self._print_current).pack(side=tk.LEFT, padx=2)

        preview_container = ttk.LabelFrame(right_frame, text="文档预览")
        preview_container.pack(fill=tk.BOTH, expand=True)
        self.preview_area = tk.Frame(preview_container, bg="white")
        self.preview_area.pack(fill=tk.BOTH, expand=True, padx=2, pady=2)
        self._create_text_preview()

        self.batch_preview_list = []
        self.batch_current_idx = 0

        info_frame = ttk.Frame(main_frame)
        info_frame.grid(row=2, column=0, columnspan=3, sticky=(tk.W, tk.E), pady=(10, 0))
        self.server_status = ttk.Label(info_frame, text="HTTP服务器: 正在启动...", foreground="blue")
        self.server_status.pack(side=tk.LEFT, padx=5)
        self.log_status = ttk.Label(info_frame, text=f"日志文件: {os.path.basename(LOG_FILE_PATH)}", foreground="gray")
        self.log_status.pack(side=tk.LEFT, padx=20)
        self.path_label = ttk.Label(info_frame, text="", foreground="gray")
        self.path_label.pack(side=tk.RIGHT, padx=5)
        self.root.minsize(900, 600)

    def _get_domain_list_display(self):
        domains = ALLOWED_DOMAINS.copy()
        if not domains:
            return "无"
        return "\n".join(f" {d}" for d in domains)

    def _set_default_printer(self):
        printer_name = self.printer_var.get()
        if not printer_name:
            messagebox.showwarning("警告", "请先选择打印机")
            return
        if not messagebox.askyesno("确认", f"确定要将默认打印机设置为 '{printer_name}' 吗？"):
            return
        success = self.document_printer.set_default_printer(printer_name)
        if success:
            self.log(f"✅ 默认打印机已设置为：{printer_name}")
            self._update_status(f"默认打印机已设置为：{printer_name}")
            self._refresh_printers()
        else:
            self.log(f"❌ 设置默认打印机失败：{printer_name}")
            if platform.system() == "Windows":
                if not self.document_printer.is_windows_admin():
                    if messagebox.askyesno("权限提示", "设置默认打印机需要管理员权限。\n\n是否要以管理员身份重新启动程序？"):
                        self._restart_as_admin()

    def _restart_as_admin(self):
        try:
            if platform.system() != "Windows":
                return
            script_path = sys.argv[0]
            import win32api, win32con, win32process
            self.root.quit()
            win32api.ShellExecute(None, "runas", sys.executable, f'"{script_path}"', None, win32con.SW_SHOWNORMAL)
        except Exception as e:
            self.log(f"重新启动失败：{str(e)}")
            messagebox.showerror("错误", f"无法以管理员身份重启程序：{str(e)}")

    def _on_double_click(self, event):
        item = self.tree.identify_row(event.y)
        if item:
            self.tree.selection_set(item)
            self._preview_selected()

    def _select_all(self, event=None):
        all_items = self.tree.get_children()
        if all_items:
            self.tree.selection_set(all_items)
            self._update_status(f"已选中 {len(all_items)} 个文档")
            if len(all_items) == 1:
                self._on_document_select(None)
        return "break"

    def _create_text_preview(self):
        for widget in self.preview_area.winfo_children():
            widget.destroy()
        self.preview_text = scrolledtext.ScrolledText(self.preview_area, wrap=tk.WORD, bg="white", font=("Consolas", 10))
        self.preview_text.pack(fill=tk.BOTH, expand=True)
        self.preview_text.config(state=tk.DISABLED)
        self._show_welcome_message()

    def _start_queue_listener(self):
        def check_queue():
            try:
                while True:
                    try:
                        doc_info = self.document_queue.get_nowait()
                        self._add_document_to_list(doc_info)
                        self._update_status(f"接收到新文档: {doc_info.get('name', '未命名')}")
                        if len(self.documents) == 1:
                            self._select_first_document()
                    except queue.Empty:
                        break
            except Exception as e:
                self.log(f"队列监听错误: {e}")
            self.root.after(100, check_queue)
        check_queue()

    def _load_existing_documents(self):
        try:
            received_dir = os.path.join(BASE_SAVE_DIR, "received_documents")
            if not os.path.exists(received_dir):
                return
            files = []
            for root, dirs, filenames in os.walk(received_dir):
                for filename in filenames:
                    if filename.lower().endswith('.docx'):
                        file_path = os.path.join(root, filename)
                        files.append(file_path)
            files.sort(key=lambda x: os.path.getmtime(x), reverse=True)
            for file_path in files:
                stat = os.stat(file_path)
                rel_path = os.path.relpath(file_path, received_dir)
                date_folder = rel_path.split(os.sep)[0] if os.sep in rel_path else "未知日期"
                doc_info = {
                    'path': file_path,
                    'name': os.path.basename(file_path),
                    'size': stat.st_size,
                    'date': datetime.fromtimestamp(stat.st_mtime).strftime("%Y-%m-%d %H:%M:%S"),
                    'status': '待打印',
                    'receive_date': date_folder
                }
                self._add_document_to_list(doc_info, show_preview=False)
            self._update_doc_count()
            if self.documents:
                self._select_first_document()
        except Exception as e:
            self.log(f"加载文档失败: {e}")

    def _select_first_document(self):
        if self.documents:
            items = self.tree.get_children()
            if items:
                self.tree.selection_set(items[0])
                self._on_document_select(None)

    def _add_document_to_list(self, doc_info, show_preview=True):
        for i, doc in enumerate(self.documents):
            if doc['path'] == doc_info['path']:
                self.documents[i] = doc_info
                self._update_tree_item(i, doc_info)
                if show_preview and i == self.current_index:
                    self._preview_document_info(doc_info)
                return
        self.documents.append(doc_info)
        size_str = self._format_file_size(doc_info['size'])
        values = (doc_info['name'], doc_info.get('date', '-'), size_str, doc_info.get('status', '待打印'))
        self.tree.insert("", tk.END, values=values)
        self._update_doc_count()

    def _format_file_size(self, size_bytes):
        if size_bytes < 1024:
            return f"{size_bytes} B"
        elif size_bytes < 1024 * 1024:
            return f"{size_bytes/1024:.1f} KB"
        elif size_bytes < 1024 * 1024 * 1024:
            return f"{size_bytes/(1024*1024):.1f} MB"
        else:
            return f"{size_bytes/(1024*1024*1024):.1f} GB"

    def _update_doc_count(self):
        count = len(self.documents)
        self.doc_count_label.config(text=f"{count} 个文档")

    def _update_tree_item(self, index, doc_info):
        items = self.tree.get_children()
        if index < len(items):
            size_str = self._format_file_size(doc_info['size'])
            values = (doc_info['name'], doc_info.get('date', '-'), size_str, doc_info.get('status', '待打印'))
            self.tree.item(items[index], values=values)

    def _on_document_select(self, event):
        selection = self.tree.selection()
        if selection:
            if len(selection) == 1:
                index = self.tree.index(selection[0])
                if 0 <= index < len(self.documents):
                    self.current_index = index
                    doc_info = self.documents[index]
                    self._preview_document_info(doc_info)
                    self.page_label.config(text=f"文档 {self.current_index + 1}/{len(self.documents)}")
                    short_path = doc_info['path']
                    if len(short_path) > 60:
                        short_path = "..." + short_path[-57:]
                    self.path_label.config(text=short_path)
            else:
                self.page_label.config(text=f"已选中 {len(selection)} 个文档")
                self.path_label.config(text="多文档选择")
                self.preview_text.config(state=tk.NORMAL)
                self.preview_text.delete(1.0, tk.END)
                self.preview_text.insert(1.0, f"已选中 {len(selection)} 个文档\n\n可以进行批量打印、删除或预览操作。")
                self.preview_text.config(state=tk.DISABLED)

    def _show_context_menu(self, event):
        item = self.tree.identify_row(event.y)
        if item:
            self.tree.selection_set(item)
            self.context_menu.post(event.x_root, event.y_root)

    def _preview_selected(self):
        selection = self.tree.selection()
        if selection:
            if len(selection) == 1:
                index = self.tree.index(selection[0])
                if 0 <= index < len(self.documents):
                    self.current_index = index
                    self._convert_and_preview()
            else:
                self._batch_preview_selected()

    def _open_selected_file(self):
        selection = self.tree.selection()
        if selection:
            index = self.tree.index(selection[0])
            if 0 <= index < len(self.documents):
                doc_info = self.documents[index]
                try:
                    os.startfile(doc_info['path'])
                except:
                    import webbrowser
                    webbrowser.open(f"file://{doc_info['path']}")

    def _open_file_location(self):
        selection = self.tree.selection()
        if selection:
            index = self.tree.index(selection[0])
            if 0 <= index < len(self.documents):
                doc_info = self.documents[index]
                file_path = Path(doc_info['path'])
                try:
                    if platform.system() == "Windows":
                        os.startfile(file_path.parent)
                    elif platform.system() == "Darwin":
                        os.system(f'open "{file_path.parent}"')
                    else:
                        os.system(f'xdg-open "{file_path.parent}"')
                except Exception as e:
                    self.log(f"打开文件夹失败: {e}")

    def _print_selected(self):
        selection = self.tree.selection()
        if selection:
            if len(selection) == 1:
                index = self.tree.index(selection[0])
                if 0 <= index < len(self.documents):
                    self.current_index = index
                    self._print_current()
            else:
                self._print_selected_multiple()

    def _print_selected_multiple(self):
        selection = self.tree.selection()
        if not selection:
            messagebox.showinfo("提示", "请先选择要打印的文档")
            return
        selected_indices = [self.tree.index(item) for item in selection]
        if not messagebox.askyesno("确认", f"确定要打印选中的 {len(selected_indices)} 个文档吗？\n打印将在后台静默进行。"):
            return
        printer_name = self.printer_var.get()
        if not printer_name:
            printer_name = None

        def print_job():
            success_count = 0
            for idx in selected_indices:
                if 0 <= idx < len(self.documents):
                    doc_info = self.documents[idx]
                    try:
                        if self.document_printer.print_document(doc_info['path'], printer_name):
                            self.root.after(0, lambda i=idx: self._mark_document_printed(i))
                            success_count += 1
                    except Exception as e:
                        self.log(f"打印文档失败 {doc_info['name']}: {e}")
            self.root.after(0, lambda: self._update_status(f"打印完成: {success_count}/{len(selected_indices)} 个文档"))

        threading.Thread(target=print_job, daemon=True).start()

    def _mark_document_printed(self, index):
        if 0 <= index < len(self.documents):
            self.documents[index]['status'] = '已打印'
            self._update_tree_item(index, self.documents[index])

    def _preview_document_info(self, doc_info):
        try:
            file_size = self._format_file_size(doc_info['size'])
            file_date = doc_info.get('date', '未知')
            file_status = doc_info.get('status', '待打印')
            source_url = doc_info.get('source_url', '未知')
            info_text = f"""文档信息:
{'-'*40}
文件名: {doc_info['name']}
文件大小: {file_size}
接收时间: {file_date}
文件状态: {file_status}
下载地址: {source_url}
文件路径: {doc_info['path']}

白名单域名:
{self._get_domain_list_display()}

技术支持：+86 15986608549
"""
            self.preview_text.config(state=tk.NORMAL)
            self.preview_text.delete(1.0, tk.END)
            self.preview_text.insert(1.0, info_text)
            self.preview_text.config(state=tk.DISABLED)
        except Exception as e:
            self.log(f"预览文档信息失败: {e}")

    def _update_status(self, message):
        self.status_label.config(text=message)
        self.root.after(3000, lambda: self.status_label.config(text="就绪"))

    def _convert_and_preview(self):
        if 0 <= self.current_index < len(self.documents):
            doc_info = self.documents[self.current_index]
            try:
                file_path = doc_info['path']
                if not file_path.lower().endswith('.docx'):
                    messagebox.showinfo("提示", "只能预览Word文档(.docx格式)")
                    return
                try:
                    import mammoth
                except ImportError:
                    messagebox.showinfo("缺少依赖", "需要安装mammoth库来转换Word文档\n\n安装命令: pip install mammoth")
                    return
                threading.Thread(target=self._convert_docx_to_html, args=(file_path,), daemon=True).start()
            except Exception as e:
                messagebox.showerror("错误", f"预览文档失败: {e}")

    def _convert_docx_to_html(self, file_path):
        try:
            self._update_status("正在转换Word文档...")
            import mammoth
            with open(file_path, "rb") as f:
                def handle_image(img):
                    return {}
                result = mammoth.convert_to_html(f, convert_image=handle_image)
                html_content = result.value if result.value is not None else "<p>无内容</p>"
            styled_html = f"""<!DOCTYPE html>
<html lang="zh-CN">
<head>
    <meta charset="UTF-8">
    <style>
        body {{ max-width: 800px; margin: 0 auto; padding: 40px; background: white; line-height: 1.4; font-size: 14px; font-family: SimSun, SimHei, sans-serif; color: #333; }}
        table {{ border-collapse: collapse; width: 100%; margin: 0; }}
        td, th {{ border: 1px solid #ccc; padding: 8px; text-align: left; }}
        p {{ margin: 0; }}
        h1, h2, h3 {{ color: #333; }}
    </style>
</head>
<body>
    {html_content}
</body>
</html>"""
            self.root.after(0, self._show_html_preview, styled_html, os.path.basename(file_path))
            self._update_status(f"文档转换完成: {os.path.basename(file_path)}")
        except Exception as e:
            self.root.after(0, lambda: messagebox.showerror("转换失败", f"无法转换Word文档: {e}"))
            self.log(f"❌ 文档转换失败: {str(e)}")

    def _show_html_preview(self, html_content, file_name):
        for widget in self.preview_area.winfo_children():
            widget.destroy()
        try:
            from tkinterweb import HtmlFrame
            self.html_frame = HtmlFrame(self.preview_area, horizontal_scrollbar="auto", vertical_scrollbar="auto")
            self.html_frame.pack(fill=tk.BOTH, expand=True)
            self.html_frame.load_html(html_content)
        except ImportError:
            error_text = scrolledtext.ScrolledText(self.preview_area, wrap=tk.WORD, bg="white", font=("Consolas", 10))
            error_text.pack(fill=tk.BOTH, expand=True)
            error_text.insert(1.0, f"HTML预览需要tkinterweb库\n\n安装命令: pip install tkinterweb\n\n转换后的HTML内容:\n\n{html_content[:2000]}...")
            error_text.config(state=tk.DISABLED)

    def _print_current(self):
        if 0 <= self.current_index < len(self.documents):
            doc_info = self.documents[self.current_index]
            printer_name = self.printer_var.get()
            def do_print():
                success = self.document_printer.print_document(doc_info['path'], printer_name)
                if success:
                    self.root.after(0, lambda: self._mark_document_printed(self.current_index))
                    self.root.after(0, lambda: self._update_status(f"已发送打印: {doc_info['name']}"))
                else:
                    self.root.after(0, lambda: messagebox.showwarning("警告", "打印发送失败"))
            threading.Thread(target=do_print, daemon=True).start()

    def _print_all(self):
        if not self.documents:
            messagebox.showinfo("提示", "没有可打印的文档")
            return
        unprinted_docs = [doc for doc in self.documents if doc.get('status') != '已打印']
        if not unprinted_docs:
            messagebox.showinfo("提示", "所有文档都已打印")
            return
        if messagebox.askyesno("确认", f"确定要打印全部 {len(unprinted_docs)} 个未打印的文档吗？\n打印将在后台静默进行。"):
            printer_name = self.printer_var.get()
            if not printer_name:
                printer_name = None
            def print_all_job():
                success_count = 0
                for i, doc_info in enumerate(self.documents):
                    if doc_info.get('status') != '已打印':
                        try:
                            if self.document_printer.print_document(doc_info['path'], printer_name):
                                self.root.after(0, lambda idx=i: self._mark_document_printed(idx))
                                success_count += 1
                        except Exception as e:
                            self.log(f"打印文档失败 {doc_info['name']}: {e}")
                self.root.after(0, lambda: self._update_status(f"打印完成: {success_count}/{len(unprinted_docs)} 个文档"))
            threading.Thread(target=print_all_job, daemon=True).start()

    def _delete_selected(self):
        selection = self.tree.selection()
        if not selection:
            messagebox.showinfo("提示", "请先选择要删除的文档")
            return
        if messagebox.askyesno("确认", f"确定要删除选中的 {len(selection)} 个文档吗？\n文件将从磁盘中永久删除！"):
            deleted_indices = []
            for item in reversed(selection):
                index = self.tree.index(item)
                if 0 <= index < len(self.documents):
                    doc_info = self.documents[index]
                    try:
                        os.unlink(doc_info['path'])
                        deleted_indices.append(index)
                    except Exception as e:
                        self.log(f"删除文件失败 {doc_info['path']}: {e}")
                        messagebox.showwarning("警告", f"无法删除文件: {doc_info['name']}")
                self.tree.delete(item)
            deleted_indices.sort(reverse=True)
            for index in deleted_indices:
                del self.documents[index]
            if self.current_index >= len(self.documents):
                self.current_index = max(0, len(self.documents) - 1)
            self._update_doc_count()
            self._update_status(f"已删除 {len(deleted_indices)} 个文档")
            if self.documents and 0 <= self.current_index < len(self.documents):
                self._preview_document_info(self.documents[self.current_index])
                self.page_label.config(text=f"文档 {self.current_index + 1}/{len(self.documents)}")
            else:
                self._show_welcome_message()
                self.page_label.config(text="文档 0/0")
                self.path_label.config(text="")

    def _show_welcome_message(self):
        welcome_text = f"""欢迎使用
批量预览打印工具 V1.2 (静默打印+PDF自动导出版)

功能说明：
 1. 仅接受来自白名单域名的请求
 2. 文档按接收日期自动归档
 3. 文档支持批量预览及静默打印（后台运行，无弹窗）
 4. PDF 打印机自动保存到 print 文件夹
 5. 支持设置默认打印机（需要管理员权限）

白名单域名：
{self._get_domain_list_display()}

状态信息：
 HTTP服务器：127.0.0.1:19889
 文档保存目录：received_documents/按日期分类
 日志保存目录：log/
 PDF输出目录：print/（仅当使用PDF打印机时）

当接收到文档时，会自动显示在这里。"""
        self.preview_text.config(state=tk.NORMAL)
        self.preview_text.delete(1.0, tk.END)
        self.preview_text.insert(1.0, welcome_text)
        self.preview_text.config(state=tk.DISABLED)

    def _refresh_document_list(self):
        current_selection = self.tree.selection()
        current_index = self.current_index if current_selection else -1
        self.tree.delete(*self.tree.get_children())
        self.documents.clear()
        self._load_existing_documents()
        self._update_status("文档列表已刷新")
        if 0 <= current_index < len(self.documents):
            items = self.tree.get_children()
            if current_index < len(items):
                self.tree.selection_set(items[current_index])
                self._on_document_select(None)

    def _clear_list(self):
        if not self.documents:
            return
        if messagebox.askyesno("确认", "确定要清空文档列表吗？\n注意：这不会删除实际文件，只是从列表中移除。"):
            self.tree.delete(*self.tree.get_children())
            self.documents.clear()
            self.current_index = -1
            self._update_doc_count()
            self._show_welcome_message()
            self.page_label.config(text="文档 0/0")
            self.path_label.config(text="")
            self._update_status("文档列表已清空")

    def _batch_preview_selected(self):
        selection = self.tree.selection()
        if not selection:
            messagebox.showinfo("提示", "请先选择要预览的文档")
            return
        selected_indices = [self.tree.index(item) for item in selection]
        selected_indices.sort()
        self.batch_preview_list = [self.documents[i] for i in selected_indices]
        self.batch_current_idx = 0
        if self.batch_preview_list:
            self.current_index = selected_indices[0]
            self._convert_and_preview()
            self.prev_btn.config(state=tk.NORMAL)
            self.next_btn.config(state=tk.NORMAL)
            self._update_batch_controls()

    def _update_batch_controls(self):
        if self.batch_preview_list:
            total = len(self.batch_preview_list)
            self.page_label.config(text=f"批量预览: {self.batch_current_idx + 1}/{total}")
        else:
            self.page_label.config(text="文档 0/0")

    def _prev_document(self):
        if self.batch_preview_list and self.batch_current_idx > 0:
            self.batch_current_idx -= 1
            self.current_index = self.documents.index(self.batch_preview_list[self.batch_current_idx])
            self._convert_and_preview()
            self._update_batch_controls()

    def _next_document(self):
        if self.batch_preview_list and self.batch_current_idx < len(self.batch_preview_list) - 1:
            self.batch_current_idx += 1
            self.current_index = self.documents.index(self.batch_preview_list[self.batch_current_idx])
            self._convert_and_preview()
            self._update_batch_controls()

    def _refresh_printers(self):
        printers = self.document_printer.get_printer_list()
        self.printer_combo['values'] = printers
        if printers:
            default_printer = self.document_printer.default_printer
            if default_printer and default_printer in printers:
                self.printer_var.set(default_printer)
            else:
                self.printer_var.set(printers[0])
        self._update_status("打印机列表已刷新")

    def _on_closing(self):
        if messagebox.askokcancel("退出", "确定要退出程序吗？"):
            global HTTP_SERVER
            if HTTP_SERVER:
                HTTP_SERVER.shutdown()
                self.log("👋 HTTP服务器已关闭")
            self.log("👋 程序退出")
            self.root.destroy()

    def log(self, msg):
        timestamp = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        log_entry = f"[{timestamp}] {msg}\n"
        try:
            with open(LOG_FILE_PATH, 'a', encoding='utf-8') as f:
                f.write(log_entry)
        except Exception:
            if sys.__stderr__:
                sys.__stderr__.write(log_entry)

    def start_http_server(self):
        def start_server():
            global HTTP_SERVER
            try:
                server_address = ('127.0.0.1', PORT)
                HTTP_SERVER = HTTPServer(server_address, RequestHandler)
                HTTP_SERVER.ui_instance = self
                self.root.after(0, lambda: self.server_status.config(
                    text=f"HTTP服务器: 运行中 (127.0.0.1:{PORT})",
                    foreground="green"
                ))
                self.log(f"🚀 HTTP服务启动：监听 127.0.0.1:{PORT}")
                self.log(f"📁 根保存目录：{BASE_SAVE_DIR}")
                HTTP_SERVER.serve_forever()
            except Exception as e:
                error_msg = f"HTTP服务启动失败：{str(e)}（可能端口被占用）"
                self.root.after(0, lambda: self.server_status.config(text=f"HTTP服务器: 启动失败", foreground="red"))
                self.log(f"❌ {error_msg}")
                self.root.after(0, lambda: messagebox.showerror("HTTP服务错误", error_msg))
        http_thread = threading.Thread(target=start_server, daemon=True)
        http_thread.start()

    def run(self):
        self.root.mainloop()

if __name__ == "__main__":
    app = ModernWordDocReceiverPreviewer()
    app.run()
