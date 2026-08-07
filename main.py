import tkinter as tk
from tkinter import ttk, filedialog, messagebox
import fitz  # PyMuPDF，用于PDF处理
import pandas as pd
import os
import cv2
import numpy as np
from PIL import Image, ImageTk
import math
import tempfile
import shutil
import json
import base64
import time
import urllib.parse
from openpyxl import Workbook
from openpyxl.drawing.image import Image as XLImage
from openpyxl.utils.dataframe import dataframe_to_rows
from openpyxl.utils import get_column_letter
import uuid  # 新增：生成唯一文件名
import threading  # 新增：批量处理线程
import sys
import subprocess

try:
    import requests
except ImportError:
    requests = None

# ===================== 基础配置 =====================
APP_DIR = os.path.dirname(os.path.abspath(__file__))
TEMPLATES_DIR = os.path.join(APP_DIR, "templates")
CONFIG_DIR = os.path.join(APP_DIR, "config")
CONFIG_FILE = os.path.join(CONFIG_DIR, "baidu_ocr.json")

# OCR 引擎标识
OCR_EASY = "easyocr"
OCR_BAIDU_STANDARD = "baidu_standard"   # 通用文字识别（标准版）
OCR_BAIDU_ACCURATE = "baidu_accurate"   # 通用文字识别（高精度版）

OCR_ENGINE_LABELS = {
    OCR_EASY: "EasyOCR（本地）",
    OCR_BAIDU_STANDARD: "百度OCR · 标准版",
    OCR_BAIDU_ACCURATE: "百度OCR · 高精度版",
}

BAIDU_OCR_URLS = {
    OCR_BAIDU_STANDARD: "https://aip.baidubce.com/rest/2.0/ocr/v1/general_basic",
    OCR_BAIDU_ACCURATE: "https://aip.baidubce.com/rest/2.0/ocr/v1/accurate_basic",
}

# EasyOCR 延迟初始化（仅在选用本地引擎时加载）
_easyocr_reader = None

# 临时目录（用于保存截图）
TEMP_DIR = tempfile.mkdtemp(prefix="pdf_ocr_screenshot_")


def ensure_app_dirs():
    """确保模板/配置目录存在"""
    os.makedirs(TEMPLATES_DIR, exist_ok=True)
    os.makedirs(CONFIG_DIR, exist_ok=True)


def get_easyocr_reader():
    """懒加载 EasyOCR"""
    global _easyocr_reader
    if _easyocr_reader is None:
        import easyocr
        _easyocr_reader = easyocr.Reader(['ch_sim', 'en'], gpu=False, verbose=False)
    return _easyocr_reader


def load_app_config():
    """读取本地配置（API Key 等）"""
    ensure_app_dirs()
    default = {
        "baidu_api_key": "",
        "baidu_secret_key": "",
        "default_ocr_engine": OCR_EASY,
    }
    if not os.path.exists(CONFIG_FILE):
        return default
    try:
        with open(CONFIG_FILE, "r", encoding="utf-8") as f:
            data = json.load(f)
        default.update({k: v for k, v in data.items() if k in default})
        return default
    except Exception:
        return default


def save_app_config(config_dict):
    """保存本地配置到 config/baidu_ocr.json"""
    ensure_app_dirs()
    existing = load_app_config()
    existing.update(config_dict)
    with open(CONFIG_FILE, "w", encoding="utf-8") as f:
        json.dump(existing, f, ensure_ascii=False, indent=2)
    return CONFIG_FILE


class BaiduOCRClient:
    """百度 OCR：鉴权 + 标准版/高精度版识别"""

    def __init__(self):
        self.api_key = ""
        self.secret_key = ""
        self.access_token = None
        self.token_expire_at = 0

    def set_keys(self, api_key, secret_key):
        if api_key != self.api_key or secret_key != self.secret_key:
            self.api_key = (api_key or "").strip()
            self.secret_key = (secret_key or "").strip()
            self.access_token = None
            self.token_expire_at = 0

    def has_keys(self):
        return bool(self.api_key and self.secret_key)

    def get_access_token(self, force_refresh=False):
        if requests is None:
            raise RuntimeError("缺少 requests 库，请执行：pip install requests")
        if not self.has_keys():
            raise RuntimeError("未配置百度 API Key / Secret Key")

        now = time.time()
        if (not force_refresh) and self.access_token and now < self.token_expire_at - 60:
            return self.access_token

        url = (
            "https://aip.baidubce.com/oauth/2.0/token"
            f"?grant_type=client_credentials"
            f"&client_id={urllib.parse.quote(self.api_key)}"
            f"&client_secret={urllib.parse.quote(self.secret_key)}"
        )
        resp = requests.get(url, timeout=20)
        data = resp.json()
        if "access_token" not in data:
            err = data.get("error_description") or data.get("error") or str(data)
            raise RuntimeError(f"获取百度 access_token 失败：{err}")

        self.access_token = data["access_token"]
        # 官方约 30 天有效；缺省按 25 天缓存
        expires_in = int(data.get("expires_in", 25 * 24 * 3600))
        self.token_expire_at = now + expires_in
        return self.access_token

    def recognize(self, img_bgr, engine=OCR_BAIDU_STANDARD):
        """对 OpenCV BGR 图片做识别，返回拼接文本"""
        if engine not in BAIDU_OCR_URLS:
            raise ValueError(f"不支持的百度 OCR 引擎：{engine}")

        ok, buf = cv2.imencode(".png", img_bgr)
        if not ok:
            raise RuntimeError("图片编码失败")
        img_b64 = base64.b64encode(buf.tobytes()).decode("utf-8")

        token = self.get_access_token()
        url = f"{BAIDU_OCR_URLS[engine]}?access_token={token}"
        headers = {"Content-Type": "application/x-www-form-urlencoded"}
        payload = {"image": img_b64, "language_type": "CHN_ENG"}

        resp = requests.post(url, headers=headers, data=payload, timeout=30)
        data = resp.json()

        # token 过期时重试一次
        if data.get("error_code") in (110, 111):
            token = self.get_access_token(force_refresh=True)
            url = f"{BAIDU_OCR_URLS[engine]}?access_token={token}"
            resp = requests.post(url, headers=headers, data=payload, timeout=30)
            data = resp.json()

        if "error_code" in data and data.get("error_code") != 0:
            raise RuntimeError(
                f"百度OCR错误 {data.get('error_code')}: {data.get('error_msg', data)}"
            )

        words = [item.get("words", "") for item in data.get("words_result", [])]
        return "".join(words).strip()


baidu_ocr_client = BaiduOCRClient()


# ===================== 工具函数 =====================
def format_date_text(raw_text):
    """
    日期格式化函数：提取前4位为年，第6-7位为月，第9-10位为日，添加中文单位
    :param raw_text: 原始识别文本
    :return: 格式化后的日期字符串/原始文本（不符合格式时）
    """
    try:
        # 先清洗文本，只保留数字
        clean_text = ''.join([c for c in raw_text])
        if len(clean_text) < 10:
            return raw_text
        
        # 提取年、月、日
        year = clean_text[:4]
        month = clean_text[5:7]  # 第6、7位（索引5、6）
        day = clean_text[8:10]   # 第9、10位（索引8、9）
        
        # 格式化日期
        formatted_date = f"{year}年{month}月{day}日"
        return formatted_date
    except Exception as e:
        return raw_text

def cleanup_temp_files():
    """清理临时文件"""
    try:
        shutil.rmtree(TEMP_DIR)
    except:
        pass


def list_template_names():
    """列出 templates 目录下的模板名（不含扩展名）"""
    ensure_app_dirs()
    names = []
    for fname in os.listdir(TEMPLATES_DIR):
        if fname.lower().endswith(".json"):
            names.append(os.path.splitext(fname)[0])
    return sorted(names)


def sanitize_template_filename(name):
    """清理模板文件名中的非法字符"""
    name = (name or "").strip()
    for ch in r'\/:*?"<>|':
        name = name.replace(ch, "_")
    return name


def save_region_template(template_name, areas, ocr_engine):
    """将当前区域设置保存为模板 JSON"""
    ensure_app_dirs()
    safe_name = sanitize_template_filename(template_name)
    if not safe_name:
        raise ValueError("模板名称不能为空")

    payload = {
        "name": safe_name,
        "version": 1,
        "ocr_engine": ocr_engine,
        "areas": [
            {
                "x1": float(a[0]),
                "y1": float(a[1]),
                "x2": float(a[2]),
                "y2": float(a[3]),
                "name": a[4],
                "process_type": a[5],
                "is_date_format": bool(a[6]),
            }
            for a in areas
        ],
    }
    path = os.path.join(TEMPLATES_DIR, f"{safe_name}.json")
    with open(path, "w", encoding="utf-8") as f:
        json.dump(payload, f, ensure_ascii=False, indent=2)
    return path


def load_region_template(template_name):
    """加载模板，返回 (areas_list, ocr_engine, meta)"""
    safe_name = sanitize_template_filename(template_name)
    path = os.path.join(TEMPLATES_DIR, f"{safe_name}.json")
    if not os.path.exists(path):
        raise FileNotFoundError(f"模板不存在：{safe_name}")

    with open(path, "r", encoding="utf-8") as f:
        data = json.load(f)

    areas = []
    for item in data.get("areas", []):
        areas.append((
            float(item["x1"]),
            float(item["y1"]),
            float(item["x2"]),
            float(item["y2"]),
            item.get("name", "区域"),
            item.get("process_type", "ocr"),
            bool(item.get("is_date_format", False)),
        ))
    engine = data.get("ocr_engine", OCR_EASY)
    return areas, engine, data

# ===================== 主应用类 =====================
class PDFOCRApp:
    def __init__(self, root):
        self.root = root
        self.root.title("PDF区域OCR/截图逐个处理工具（日期格式化+Excel版）")
        self.root.geometry("1400x900")
        
        # 注册退出时清理临时文件
        self.root.protocol("WM_DELETE_WINDOW", self._on_closing)
        
        # 核心变量初始化
        self.pdf_folder = ""  # 选中的PDF文件夹
        self.pdf_files = []   # 文件夹内所有PDF文件列表
        self.current_pdf_idx = 0  # 当前PDF在列表中的索引
        self.current_pdf = "" # 当前预览的PDF文件
        self.page = None      # 当前PDF页面（fitz对象）
        self._pdf_doc = None  # 保持文档引用，避免 page 失效
        self.canvas_image = None  # Canvas显示的图片
        self.fit_scale = 1.0  # 适应窗口的基准缩放
        self.zoom_level = 1.0  # 用户缩放倍率（相对 fit_scale）
        self.scale = 1.0      # 当前显示缩放 = fit_scale * zoom_level
        self.view_offset = [10.0, 10.0]  # PDF(0,0) 在画布上的位置（支持平移）
        self.panning = False  # 是否正在平移视图（右键）
        self.pan_start = (0, 0)
        self.selecting = False # 是否正在框选新区域
        self.select_rect = None # 框选的矩形对象（Canvas）
        self.rect_start = (0, 0) # 框选起点（画布坐标）
        self.last_event = None # 记录最后一次鼠标松开事件
        
        # 模板相关（自动保存）
        self.template_ocr_areas = []  # OCR区域模板（切换PDF时继承）
        self.ocr_areas = []           # 当前PDF的OCR区域
        # 审核模式：每个 PDF 可单独保存调整后的区域
        self.pdf_region_overrides = {}
        
        # 区域编辑相关（拖动/缩放）
        self.selected_area_idx = -1   # 选中的区域索引（-1为未选中）
        self.dragging = False         # 是否正在拖动区域
        self.resizing = False         # 是否正在缩放区域
        self.drag_start = (0, 0)      # 拖动起点
        self.resize_handle_size = 8   # 缩放控制点大小
        
        # 逐个处理相关变量
        self.pdf_ocr_results = []  # 所有PDF的最终结果列表（纯文本）
        self.pdf_screenshots = []  # 所有PDF的截图路径（单独存储）
        self.current_ocr_results = {}  # 当前PDF的OCR结果（可编辑）
        self.result_editors = {}  # 保存每个区域的结果编辑框
        self.current_screenshots = {}  # 当前PDF的截图路径（临时存储）
        
        # 模式：manual / auto / review（审核全自动）
        self.process_mode = tk.StringVar(value="manual")
        self.batch_processing = False  # 是否正在批量处理

        # OCR 引擎与百度密钥配置
        ensure_app_dirs()
        self.app_config = load_app_config()
        self.ocr_engine_var = tk.StringVar(
            value=self.app_config.get("default_ocr_engine", OCR_EASY)
        )
        baidu_ocr_client.set_keys(
            self.app_config.get("baidu_api_key", ""),
            self.app_config.get("baidu_secret_key", ""),
        )
        self.baidu_api_key_var = tk.StringVar(value=self.app_config.get("baidu_api_key", ""))
        self.baidu_secret_key_var = tk.StringVar(value=self.app_config.get("baidu_secret_key", ""))
        self.template_name_var = tk.StringVar(value="")
        self.selected_template_var = tk.StringVar(value="")
        
        # 创建UI界面
        self._create_ui()
        
        # 绑定快捷键（改为F2键）
        self._bind_shortcuts()
        
        # 启动时刷新模板列表
        self._refresh_template_list()
        self._update_baidu_config_visibility()
        if self.app_config.get("baidu_api_key"):
            self._show_status("已从本地配置加载百度 OCR 密钥", "success")
    def _on_closing(self):
        """窗口关闭时清理临时文件"""
        # 等待批量处理完成
        if self.batch_processing:
            messagebox.showinfo("提示", "请等待批量处理完成后再关闭程序！")
            return
        cleanup_temp_files()
        self.root.destroy()
    
    def _bind_shortcuts(self):
        """绑定所有快捷键（改为F2键触发）"""
        # 使用bind_all确保全局捕获F2键事件，不受焦点影响
        self.root.bind_all("<F2>", self._on_f2_press)
    
    def _on_f2_press(self, event):
        """F2键按键处理逻辑：根据模式执行不同操作"""
        event.widget.focus_set()
        mode = self.process_mode.get()
        
        if mode == "manual":
            if self.save_next_btn['state'] == tk.NORMAL:
                self._save_and_next()
            elif self.process_current_btn['state'] == tk.NORMAL:
                self._process_current_pdf()
        elif mode == "review":
            if self.review_next_btn['state'] == tk.NORMAL:
                self._review_next_pdf()
        else:
            if self.batch_process_btn['state'] == tk.NORMAL:
                self._start_batch_process()
    
    def _create_ui(self):
        # ========== 顶部操作栏 ==========
        top_frame = ttk.Frame(self.root, padding="10")
        top_frame.pack(fill=tk.X)
        
        # 模式选择
        mode_frame = ttk.LabelFrame(top_frame, text="处理模式", padding="5")
        mode_frame.pack(side=tk.LEFT, padx=5)
        
        ttk.Radiobutton(
            mode_frame,
            text="手动模式",
            variable=self.process_mode,
            value="manual",
            command=self._switch_process_mode
        ).pack(side=tk.LEFT, padx=3)
        
        ttk.Radiobutton(
            mode_frame,
            text="全自动模式",
            variable=self.process_mode,
            value="auto",
            command=self._switch_process_mode
        ).pack(side=tk.LEFT, padx=3)

        ttk.Radiobutton(
            mode_frame,
            text="审核全自动",
            variable=self.process_mode,
            value="review",
            command=self._switch_process_mode
        ).pack(side=tk.LEFT, padx=3)
        
        # 选择文件夹按钮
        ttk.Button(
            top_frame, text="选择PDF文件夹", 
            command=self._select_pdf_folder
        ).pack(side=tk.LEFT, padx=5)
        
        # 手动模式按钮
        self.process_current_btn = ttk.Button(
            top_frame, text="处理当前PDF", 
            command=self._process_current_pdf,
            state=tk.DISABLED
        )
        self.process_current_btn.pack(side=tk.LEFT, padx=5)
        
        self.save_next_btn = ttk.Button(
            top_frame, text="保存并下一个 ", 
            command=self._save_and_next,
            state=tk.DISABLED
        )
        self.save_next_btn.pack(side=tk.LEFT, padx=5)
        
        # 审核模式导航
        self.review_prev_btn = ttk.Button(
            top_frame, text="上一个PDF",
            command=self._review_prev_pdf,
            state=tk.DISABLED
        )
        self.review_prev_btn.pack(side=tk.LEFT, padx=2)

        self.review_next_btn = ttk.Button(
            top_frame, text="下一个PDF",
            command=self._review_next_pdf,
            state=tk.DISABLED
        )
        self.review_next_btn.pack(side=tk.LEFT, padx=2)

        self.review_batch_btn = ttk.Button(
            top_frame, text="审核完成并批量处理",
            command=self._review_finish_and_batch,
            state=tk.DISABLED
        )
        self.review_batch_btn.pack(side=tk.LEFT, padx=5)

        # 全自动 / 审核批量 共用批量按钮（全自动模式显示）
        self.batch_process_btn = ttk.Button(
            top_frame, text="批量处理所有PDF", 
            command=self._start_batch_process,
            state=tk.DISABLED
        )
        self.batch_process_btn.pack(side=tk.LEFT, padx=5)
        
        # 批量处理进度
        self.batch_progress_var = tk.StringVar(value="未开始")
        self.batch_progress_label = ttk.Label(
            top_frame, 
            textvariable=self.batch_progress_var,
            foreground="blue"
        )
        self.batch_progress_label.pack(side=tk.LEFT, padx=10)
        
        # 当前进度显示
        self.progress_label = ttk.Label(top_frame, text="未加载PDF")
        self.progress_label.pack(side=tk.RIGHT, padx=5)
        
        # ========== 中间预览和设置区 ==========
        mid_frame = ttk.Frame(self.root, padding="10")
        mid_frame.pack(fill=tk.BOTH, expand=True)

        # 左侧：缩放工具条 + 画布
        preview_frame = ttk.Frame(mid_frame)
        preview_frame.pack(side=tk.LEFT, fill=tk.BOTH, expand=True, padx=5)

        zoom_bar = ttk.Frame(preview_frame)
        zoom_bar.pack(fill=tk.X, pady=(0, 4))
        ttk.Label(zoom_bar, text="预览：").pack(side=tk.LEFT)
        ttk.Button(zoom_bar, text="放大 +", width=8, command=lambda: self._zoom_by(1.2)).pack(side=tk.LEFT, padx=2)
        ttk.Button(zoom_bar, text="缩小 −", width=8, command=lambda: self._zoom_by(1 / 1.2)).pack(side=tk.LEFT, padx=2)
        ttk.Button(zoom_bar, text="适应窗口", width=10, command=self._zoom_fit).pack(side=tk.LEFT, padx=2)
        self.zoom_label_var = tk.StringVar(value="100%")
        ttk.Label(zoom_bar, textvariable=self.zoom_label_var, width=8).pack(side=tk.LEFT, padx=6)
        ttk.Label(
            zoom_bar,
            text="滚轮缩放 | 右键拖动画布 | 左键框选/拖动区域",
            foreground="gray",
        ).pack(side=tk.LEFT, padx=8)
        
        # PDF预览画布
        self.canvas = tk.Canvas(preview_frame, bg="white", bd=1, relief=tk.SUNKEN)
        self.canvas.pack(fill=tk.BOTH, expand=True)
        self.canvas.bind("<ButtonPress-1>", self._on_canvas_click)
        self.canvas.bind("<B1-Motion>", self._on_canvas_drag)
        self.canvas.bind("<ButtonRelease-1>", self._on_canvas_release)
        self.canvas.bind("<ButtonPress-3>", self._on_pan_start)
        self.canvas.bind("<B3-Motion>", self._on_pan_drag)
        self.canvas.bind("<ButtonRelease-3>", self._on_pan_end)
        self.canvas.bind("<Enter>", self._bind_canvas_wheel)
        self.canvas.bind("<Leave>", self._unbind_canvas_wheel)
        self.canvas.bind("<Configure>", self._on_canvas_configure)
        
        # 区域设置面板（可滚动，容纳模板/OCR配置）
        setting_outer = ttk.Frame(mid_frame)
        setting_outer.pack(side=tk.RIGHT, fill=tk.Y, padx=5)
        setting_outer.config(width=400)
        setting_outer.pack_propagate(False)

        setting_canvas = tk.Canvas(setting_outer, highlightthickness=0, width=380)
        setting_scroll = ttk.Scrollbar(setting_outer, orient=tk.VERTICAL, command=setting_canvas.yview)
        setting_frame = ttk.LabelFrame(setting_canvas, text="区域设置（可拖动/缩放已添加区域）", padding="10")
        setting_frame.bind(
            "<Configure>",
            lambda e: setting_canvas.configure(scrollregion=setting_canvas.bbox("all"))
        )
        setting_canvas.create_window((0, 0), window=setting_frame, anchor=tk.NW, width=370)
        setting_canvas.configure(yscrollcommand=setting_scroll.set)
        setting_scroll.pack(side=tk.RIGHT, fill=tk.Y)
        setting_canvas.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)

        def _on_setting_mousewheel(event):
            setting_canvas.yview_scroll(int(-1 * (event.delta / 120)), "units")

        def _bind_setting_wheel(_event=None):
            setting_canvas.bind_all("<MouseWheel>", _on_setting_mousewheel)

        def _unbind_setting_wheel(_event=None):
            setting_canvas.unbind_all("<MouseWheel>")

        setting_canvas.bind("<Enter>", _bind_setting_wheel)
        setting_canvas.bind("<Leave>", _unbind_setting_wheel)
        setting_frame.bind("<Enter>", _bind_setting_wheel)
        setting_frame.bind("<Leave>", _unbind_setting_wheel)
        
        # 区域名称输入
        ttk.Label(setting_frame, text="区域名称：").pack(anchor=tk.W, pady=5)
        self.area_name = ttk.Entry(setting_frame)
        self.area_name.pack(fill=tk.X, pady=5)
        self.area_name.insert(0, "区域1")
        
        # 新增：处理方式选择（OCR识别/截图保存）
        ttk.Label(setting_frame, text="处理方式：").pack(anchor=tk.W, pady=10)
        self.process_type_var = tk.StringVar(value="ocr")
        ocr_radio = ttk.Radiobutton(
            setting_frame,
            text="OCR识别",
            variable=self.process_type_var,
            value="ocr",
            command=self._update_process_options
        )
        ocr_radio.pack(anchor=tk.W, pady=2)
        screenshot_radio = ttk.Radiobutton(
            setting_frame,
            text="截图保存",
            variable=self.process_type_var,
            value="screenshot",
            command=self._update_process_options
        )
        screenshot_radio.pack(anchor=tk.W, pady=2)

        # OCR 引擎选择
        ttk.Label(setting_frame, text="OCR 引擎：").pack(anchor=tk.W, pady=(10, 2))
        for engine_id, label in OCR_ENGINE_LABELS.items():
            ttk.Radiobutton(
                setting_frame,
                text=label,
                variable=self.ocr_engine_var,
                value=engine_id,
                command=self._on_ocr_engine_changed,
            ).pack(anchor=tk.W, pady=1)

        # 百度 API 配置区（仅选用百度 OCR 时显示）
        self.baidu_config_frame = ttk.LabelFrame(setting_frame, text="百度 OCR 密钥", padding="8")
        # 先不 pack，由 _update_baidu_config_visibility 按引擎决定是否显示
        ttk.Label(self.baidu_config_frame, text="API Key：").pack(anchor=tk.W)
        self.baidu_api_entry = ttk.Entry(self.baidu_config_frame, textvariable=self.baidu_api_key_var, show="*")
        self.baidu_api_entry.pack(fill=tk.X, pady=2)
        ttk.Label(self.baidu_config_frame, text="Secret Key：").pack(anchor=tk.W)
        self.baidu_secret_entry = ttk.Entry(self.baidu_config_frame, textvariable=self.baidu_secret_key_var, show="*")
        self.baidu_secret_entry.pack(fill=tk.X, pady=2)
        ttk.Label(
            self.baidu_config_frame,
            text="也可编辑 config/baidu_ocr.json（已加入 .gitignore）",
            font=("Arial", 8),
            foreground="gray",
            wraplength=330,
        ).pack(anchor=tk.W, pady=2)
        baidu_btn_row = ttk.Frame(self.baidu_config_frame)
        baidu_btn_row.pack(fill=tk.X, pady=4)
        ttk.Button(baidu_btn_row, text="应用密钥", command=self._apply_baidu_keys).pack(side=tk.LEFT, padx=2)
        ttk.Button(baidu_btn_row, text="保存到本地", command=self._save_baidu_keys_local).pack(side=tk.LEFT, padx=2)
        ttk.Button(baidu_btn_row, text="显示/隐藏", command=self._toggle_baidu_key_visibility).pack(side=tk.LEFT, padx=2)
        self._baidu_keys_visible = False
        
        # 日期格式化复选框（仅OCR模式可用）
        self.date_format_var = tk.BooleanVar(value=False)
        self.date_check = ttk.Checkbutton(
            setting_frame, 
            text="是否进行日期格式化", 
            variable=self.date_format_var,
            command=self._show_date_preview
        )
        self.date_check.pack(anchor=tk.W, pady=10)
        
        # 日期操作说明
        ttk.Label(
            setting_frame, 
            text="日期规则：前4位=年，第6-7位=月，第9-10位=日",
            font=("Arial", 9),
            foreground="gray"
        ).pack(anchor=tk.W, pady=2)
        
        # 日期操作预览区（显示格式化过程）
        ttk.Label(setting_frame, text="预览：").pack(anchor=tk.W, pady=5)
        self.preview_label = ttk.Label(
            setting_frame, 
            text="未选择区域/无预览数据",
            wraplength=330,
            font=("Arial", 9),
            foreground="blue"
        )
        self.preview_label.pack(anchor=tk.W, pady=2)
        
        # 添加区域按钮
        ttk.Button(
            setting_frame, text="添加当前区域", 
            command=self._add_ocr_area
        ).pack(fill=tk.X, pady=10)
        
        # 已选区域列表
        ttk.Label(setting_frame, text="已选区域：").pack(anchor=tk.W, pady=5)
        self.area_listbox = tk.Listbox(setting_frame, height=6)
        self.area_listbox.pack(fill=tk.BOTH, expand=True, pady=5)
        
        # 删除选中区域按钮
        ttk.Button(
            setting_frame, text="删除选中区域", 
            command=self._delete_selected_area
        ).pack(fill=tk.X, pady=5)

        # ========== 区域模板管理 ==========
        template_frame = ttk.LabelFrame(setting_frame, text="区域模板（templates 目录）", padding="8")
        template_frame.pack(fill=tk.X, pady=10)
        ttk.Label(template_frame, text="保存为模板名：").pack(anchor=tk.W)
        ttk.Entry(template_frame, textvariable=self.template_name_var).pack(fill=tk.X, pady=2)
        ttk.Button(template_frame, text="保存当前区域为模板", command=self._save_current_template).pack(fill=tk.X, pady=4)
        ttk.Label(template_frame, text="已有模板：").pack(anchor=tk.W, pady=(6, 2))
        self.template_combo = ttk.Combobox(
            template_frame,
            textvariable=self.selected_template_var,
            state="readonly",
        )
        self.template_combo.pack(fill=tk.X, pady=2)
        tpl_btn_row = ttk.Frame(template_frame)
        tpl_btn_row.pack(fill=tk.X, pady=4)
        ttk.Button(tpl_btn_row, text="加载模板", command=self._load_selected_template).pack(side=tk.LEFT, padx=2, fill=tk.X, expand=True)
        ttk.Button(tpl_btn_row, text="刷新列表", command=self._refresh_template_list).pack(side=tk.LEFT, padx=2, fill=tk.X, expand=True)
        ttk.Button(tpl_btn_row, text="打开目录", command=self._open_templates_folder).pack(side=tk.LEFT, padx=2, fill=tk.X, expand=True)
        
        # ========== OCR结果编辑区 ==========
        result_frame = ttk.LabelFrame(self.root, text="结果编辑（仅OCR模式可修改）", padding="10")
        result_frame.pack(fill=tk.X, padx=10, pady=5)
        
        # 结果编辑容器（动态生成）
        self.result_container = ttk.Frame(result_frame)
        self.result_container.pack(fill=tk.X, pady=5)
        
        # ========== 新增：状态栏（替代弹窗） ==========
        status_frame = ttk.Frame(self.root, padding="5")
        status_frame.pack(fill=tk.X, side=tk.BOTTOM)
        
        # 状态栏标签，支持不同颜色提示
        self.status_label = tk.Label(
            status_frame, 
            text="就绪 - 请选择PDF文件夹开始操作 | F2处理/保存 | 支持区域模板持久化 | EasyOCR / 百度OCR标准版 / 百度OCR高精度版 | 手动/全自动模式",
            anchor=tk.W,
            bd=1,
            relief=tk.SUNKEN,
            padx=10,
            pady=2
        )
        self.status_label.pack(fill=tk.X)
        
        # 初始化处理选项状态
        self._update_process_options()
        # 初始化模式切换
        self._switch_process_mode()
    
    def _switch_process_mode(self):
        """切换处理模式，更新UI状态"""
        mode = self.process_mode.get()
        has_pdf = bool(self.pdf_files)
        has_areas = bool(self.template_ocr_areas or self.ocr_areas)

        # 先全部禁用，再按模式开启
        self.process_current_btn.config(state=tk.DISABLED)
        self.save_next_btn.config(state=tk.DISABLED)
        self.batch_process_btn.config(state=tk.DISABLED)
        self.review_prev_btn.config(state=tk.DISABLED)
        self.review_next_btn.config(state=tk.DISABLED)
        self.review_batch_btn.config(state=tk.DISABLED)

        if mode == "manual":
            self.process_current_btn.config(state=tk.NORMAL if has_pdf else tk.DISABLED)
            self.batch_progress_var.set("手动模式：逐个处理并审核 OCR 结果")
            self._show_status("已切换到手动模式：处理当前 PDF → 可改 OCR 结果 → 保存并下一个", "info")
        elif mode == "auto":
            self.batch_process_btn.config(state=tk.NORMAL if has_pdf and has_areas else tk.DISABLED)
            self.batch_progress_var.set("全自动模式：设置好区域后点击批量处理")
            self._show_status("已切换到全自动模式：所有 PDF 共用当前区域模板批量处理", "info")
        else:  # review
            if has_pdf:
                self.review_prev_btn.config(state=tk.NORMAL if self.current_pdf_idx > 0 else tk.DISABLED)
                self.review_next_btn.config(state=tk.NORMAL if self.current_pdf_idx + 1 < len(self.pdf_files) else tk.DISABLED)
                self.review_batch_btn.config(state=tk.NORMAL if has_areas else tk.DISABLED)
            self.batch_progress_var.set("审核全自动：逐页调整框位 → 审核完成并批量处理")
            self._show_status(
                "已切换到审核全自动：逐个查看/拖动调整区域，全部确认后点「审核完成并批量处理」",
                "info",
            )

    # ---------- 坐标变换：区域始终存 PDF 页面坐标，显示时再映射到画布 ----------
    def _sync_display_scale(self):
        self.scale = self.fit_scale * self.zoom_level
        if hasattr(self, "zoom_label_var"):
            self.zoom_label_var.set(f"{int(self.zoom_level * 100)}%")

    def _pdf_to_canvas(self, x, y):
        return (
            x * self.scale + self.view_offset[0],
            y * self.scale + self.view_offset[1],
        )

    def _canvas_to_pdf(self, cx, cy):
        if self.scale == 0:
            return 0.0, 0.0
        return (
            (cx - self.view_offset[0]) / self.scale,
            (cy - self.view_offset[1]) / self.scale,
        )

    def _bind_canvas_wheel(self, _event=None):
        self.canvas.bind_all("<MouseWheel>", self._on_canvas_mousewheel)

    def _unbind_canvas_wheel(self, _event=None):
        self.canvas.unbind_all("<MouseWheel>")

    def _on_canvas_mousewheel(self, event):
        if not self.page:
            return
        factor = 1.15 if event.delta > 0 else 1 / 1.15
        self._zoom_by(factor, center=(event.x, event.y))

    def _on_canvas_configure(self, event):
        # 首次有有效尺寸且已加载 PDF 时自动适应一次
        if self.page and self.fit_scale <= 0:
            self._zoom_fit()

    def _zoom_by(self, factor, center=None):
        """相对当前倍率缩放；center 为画布坐标，缩放后该点下 PDF 内容保持不动"""
        if not self.page:
            return
        old_scale = self.scale
        if center is None:
            center = (self.canvas.winfo_width() / 2, self.canvas.winfo_height() / 2)
        cx, cy = center
        pdf_x, pdf_y = self._canvas_to_pdf(cx, cy)

        new_zoom = max(0.25, min(6.0, self.zoom_level * factor))
        if abs(new_zoom - self.zoom_level) < 1e-6:
            return
        self.zoom_level = new_zoom
        self._sync_display_scale()

        # 保持焦点 PDF 点仍在鼠标/中心下
        self.view_offset[0] = cx - pdf_x * self.scale
        self.view_offset[1] = cy - pdf_y * self.scale
        self._redraw_pdf_image()

    def _zoom_fit(self):
        """按画布尺寸重新计算 fit，并重置偏移"""
        if not self.page:
            return
        self._compute_fit_scale()
        self.zoom_level = 1.0
        self._sync_display_scale()
        self.view_offset = [10.0, 10.0]
        self._redraw_pdf_image()

    def _compute_fit_scale(self):
        page_rect = self.page.rect
        canvas_width = max(self.canvas.winfo_width() - 20, 100)
        canvas_height = max(self.canvas.winfo_height() - 20, 100)
        scale_x = canvas_width / page_rect.width
        scale_y = canvas_height / page_rect.height
        self.fit_scale = min(scale_x, scale_y)

    def _on_pan_start(self, event):
        self.panning = True
        self.pan_start = (event.x, event.y)
        self.selecting = False
        self.dragging = False
        self.resizing = False

    def _on_pan_drag(self, event):
        if not self.panning:
            return
        dx = event.x - self.pan_start[0]
        dy = event.y - self.pan_start[1]
        self.pan_start = (event.x, event.y)
        self.view_offset[0] += dx
        self.view_offset[1] += dy
        # 平移时移动已有图像与区域，避免整页重渲染卡顿
        self.canvas.move("pdf_page", dx, dy)
        self.canvas.move("area_layer", dx, dy)
        if self.select_rect:
            self.canvas.move(self.select_rect, dx, dy)

    def _on_pan_end(self, event):
        self.panning = False
        # 平移结束后用精确坐标重绘区域（图像已 move）
        self._draw_ocr_areas()

    def _update_process_options(self):
        """根据处理方式更新选项可用性"""
        process_type = self.process_type_var.get()
        if process_type == "ocr":
            self.date_check.config(state=tk.NORMAL)
            self.preview_label.config(text="未启用日期格式化（OCR模式）")
        else:
            self.date_check.config(state=tk.DISABLED)
            self.date_format_var.set(False)
            self.preview_label.config(text="截图模式：将直接保存框选区域图片到Excel中")
    
    def _on_ocr_engine_changed(self):
        """切换 OCR 引擎时更新 UI / 密钥状态"""
        self._update_baidu_config_visibility()
        engine = self.ocr_engine_var.get()
        label = OCR_ENGINE_LABELS.get(engine, engine)
        if engine in (OCR_BAIDU_STANDARD, OCR_BAIDU_ACCURATE):
            self._apply_baidu_keys(silent=True)
            if not baidu_ocr_client.has_keys():
                self._show_status(f"已切换到{label}，请填写并应用百度 API Key / Secret Key", "warning")
            else:
                self._show_status(f"已切换到{label}", "info")
        else:
            self._show_status(f"已切换到{label}", "info")

    def _update_baidu_config_visibility(self):
        """仅在选用百度 OCR 时显示密钥配置框"""
        engine = self.ocr_engine_var.get()
        if engine in (OCR_BAIDU_STANDARD, OCR_BAIDU_ACCURATE):
            if not self.baidu_config_frame.winfo_ismapped():
                self.baidu_config_frame.pack(fill=tk.X, pady=8, before=self.date_check)
            self.baidu_config_frame.configure(text="百度 OCR 密钥")
        else:
            if self.baidu_config_frame.winfo_ismapped():
                self.baidu_config_frame.pack_forget()

    def _next_area_name(self):
        """生成下一个不重复的默认区域名（区域1、区域2…）"""
        existing = {a[4] for a in self.ocr_areas}
        n = 1
        while f"区域{n}" in existing:
            n += 1
        return f"区域{n}"

    def _set_area_name_entry(self, name):
        self.area_name.delete(0, tk.END)
        self.area_name.insert(0, name)

    def _apply_baidu_keys(self, silent=False):
        """将界面中的密钥应用到运行时客户端"""
        api_key = self.baidu_api_key_var.get().strip()
        secret_key = self.baidu_secret_key_var.get().strip()
        baidu_ocr_client.set_keys(api_key, secret_key)
        if not silent:
            if baidu_ocr_client.has_keys():
                self._show_status("百度密钥已应用到当前会话（未写入磁盘）", "success")
            else:
                self._show_status("请填写完整的 API Key 与 Secret Key", "warning")

    def _save_baidu_keys_local(self):
        """保存密钥到本地 config/baidu_ocr.json，并记住默认 OCR 引擎"""
        api_key = self.baidu_api_key_var.get().strip()
        secret_key = self.baidu_secret_key_var.get().strip()
        if not api_key or not secret_key:
            self._show_status("保存失败：API Key / Secret Key 不能为空", "warning")
            return
        path = save_app_config({
            "baidu_api_key": api_key,
            "baidu_secret_key": secret_key,
            "default_ocr_engine": self.ocr_engine_var.get(),
        })
        self.app_config = load_app_config()
        baidu_ocr_client.set_keys(api_key, secret_key)
        self._show_status(f"密钥已保存到本地（已 gitignore）：{path}", "success")

    def _toggle_baidu_key_visibility(self):
        """切换密钥明文/掩码显示"""
        self._baidu_keys_visible = not getattr(self, "_baidu_keys_visible", False)
        show = "" if self._baidu_keys_visible else "*"
        self.baidu_api_entry.config(show=show)
        self.baidu_secret_entry.config(show=show)

    def _refresh_template_list(self):
        """刷新 templates 目录下的模板下拉列表"""
        names = list_template_names()
        self.template_combo["values"] = names
        current = self.selected_template_var.get()
        if current in names:
            self.selected_template_var.set(current)
        elif names:
            self.selected_template_var.set(names[0])
        else:
            self.selected_template_var.set("")
        return names

    def _save_current_template(self):
        """保存当前区域设置为模板文件"""
        if not self.ocr_areas:
            self._show_status("警告：当前没有可保存的区域，请先添加区域", "warning")
            return
        name = self.template_name_var.get().strip()
        if not name:
            # 若下拉已有选中名，可作为默认
            name = self.selected_template_var.get().strip() or "默认模板"
            self.template_name_var.set(name)
        try:
            path = save_region_template(name, self.ocr_areas, self.ocr_engine_var.get())
            # 同时把当前区域同步为运行时模板
            self.template_ocr_areas = self.ocr_areas.copy()
            self._refresh_template_list()
            self.selected_template_var.set(sanitize_template_filename(name))
            self._show_status(f"模板已保存：{path}", "success")
            # 更新全自动按钮状态
            if self.process_mode.get() == "auto" and self.pdf_files:
                self.batch_process_btn.config(state=tk.NORMAL)
        except Exception as e:
            self._show_status(f"保存模板失败：{e}", "error")

    def _load_selected_template(self):
        """加载下拉框中选中的模板"""
        name = self.selected_template_var.get().strip()
        if not name:
            self._show_status("警告：没有可加载的模板，请先保存或把 JSON 放到 templates 目录", "warning")
            return
        try:
            areas, engine, meta = load_region_template(name)
            if not areas:
                self._show_status(f"模板「{name}」中没有区域定义", "warning")
                return
            self.ocr_areas = areas
            self.template_ocr_areas = areas.copy()
            if engine in OCR_ENGINE_LABELS:
                self.ocr_engine_var.set(engine)
                self._on_ocr_engine_changed()
            self.template_name_var.set(name)
            self.selected_area_idx = -1
            self._refresh_area_listbox()
            self._draw_ocr_areas()
            if self.process_mode.get() == "auto" and self.pdf_files:
                self.batch_process_btn.config(state=tk.NORMAL)
            elif self.process_mode.get() == "review" and self.pdf_files:
                self.review_batch_btn.config(state=tk.NORMAL)
            self._show_status(
                f"已加载模板「{name}」：{len(areas)} 个区域"
                + (f" | OCR引擎：{OCR_ENGINE_LABELS.get(engine, engine)}" if engine else ""),
                "success",
            )
        except Exception as e:
            self._show_status(f"加载模板失败：{e}", "error")

    def _open_templates_folder(self):
        """打开模板目录"""
        ensure_app_dirs()
        try:
            if os.name == "nt":
                os.startfile(TEMPLATES_DIR)
            elif sys.platform == "darwin":
                subprocess.Popen(["open", TEMPLATES_DIR])
            else:
                subprocess.Popen(["xdg-open", TEMPLATES_DIR])
        except Exception as e:
            self._show_status(f"无法打开目录：{e} | 路径：{TEMPLATES_DIR}", "warning")

    def _show_status(self, message, type="info"):
        """
        显示状态栏信息（替代弹窗）
        :param message: 提示文本
        :param type: 类型（info/warning/error）
        """
        color_map = {
            "info": "black",      # 普通信息-黑色
            "warning": "orange",  # 警告-橙色
            "error": "red",       # 错误-红色
            "success": "green"    # 成功-绿色
        }
        self.status_label.config(text=message, fg=color_map.get(type, "black"))
        # 刷新界面确保信息立即显示
        self.root.update_idletasks()
    
    def _show_date_preview(self):
        """显示日期格式化预览（模拟效果）"""
        if self.process_type_var.get() != "ocr":
            return
        
        if not self.date_format_var.get():
            self.preview_label.config(text="OCR模式：未启用日期格式化")
            return
        
        # 显示示例预览
        example_text = "20251209"  # 示例原始文本
        preview_text = f"OCR模式示例：{example_text} → {format_date_text(example_text)}"
        self.preview_label.config(text=preview_text)
    
    def _select_pdf_folder(self):
        """选择PDF文件夹并加载第一个PDF预览"""
        folder = filedialog.askdirectory(title="选择PDF文件夹")
        if not folder:
            return
        
        self.pdf_folder = folder
        # 获取文件夹内所有PDF文件
        self.pdf_files = [
            f for f in os.listdir(folder) 
            if f.lower().endswith(".pdf")
        ]
        
        if not self.pdf_files:
            self._show_status("警告：所选文件夹中没有PDF文件！", "warning")
            return
        
        # 重置状态（保留已从文件加载的区域模板）
        saved_template = list(self.template_ocr_areas) if self.template_ocr_areas else []
        self.current_pdf_idx = 0
        self.pdf_ocr_results = []
        self.pdf_screenshots = []
        self.current_ocr_results = {}
        self.result_editors = {}
        self.current_screenshots = {}
        self.pdf_region_overrides = {}
        self.template_ocr_areas = saved_template
        self.ocr_areas = saved_template.copy() if saved_template else []
        
        # 加载第一个PDF
        self.current_pdf = os.path.join(folder, self.pdf_files[self.current_pdf_idx])
        self._render_pdf_preview(self.current_pdf)
        
        # 更新进度显示
        self._update_progress_label()
        
        # 根据当前模式更新按钮状态
        self._switch_process_mode()
        
        # 显示提示信息到状态栏
        tip_msg = f"已加载文件夹：{folder} | 共找到{len(self.pdf_files)}个PDF文件 | 提示：1. 设置好第一个PDF的区域后会自动保存为模板 2. 后续PDF可直接拖动/缩放修改继承的区域 3. 支持OCR识别（可日期格式化）和截图保存两种模式 | 快捷键：F2键触发处理/保存 | 当前模式：{self.process_mode.get()}"
        self._show_status(tip_msg, "info")
    
    def _update_progress_label(self):
        """更新进度标签"""
        if self.pdf_files:
            self.progress_label.config(
                text=f"进度：{self.current_pdf_idx + 1}/{len(self.pdf_files)} - 当前：{self.pdf_files[self.current_pdf_idx]}"
            )
            self.root.title(f"PDF区域OCR/截图逐个处理工具 - {self.progress_label['text']}")
        else:
            self.progress_label.config(text="未加载PDF")
    
    def _refresh_area_listbox(self):
        """刷新区域列表框显示"""
        self.area_listbox.delete(0, tk.END)
        for area in self.ocr_areas:
            x1, y1, x2, y2, area_name, process_type, is_date_format = area
            type_note = "【OCR】" if process_type == "ocr" else "【截图】"
            date_note = "【日期格式化】" if (process_type == "ocr" and is_date_format) else ""
            self.area_listbox.insert(
                tk.END, 
                f"{area_name} {type_note}{date_note} | ({int(x1)},{int(y1)})-({int(x2)},{int(y2)})"
            )
        if self.pdf_files and self.ocr_areas:
            if self.process_mode.get() == "auto":
                self.batch_process_btn.config(state=tk.NORMAL)
            elif self.process_mode.get() == "review":
                self.review_batch_btn.config(state=tk.NORMAL)
    
    def _render_pdf_preview(self, pdf_path, reset_view=True):
        """渲染PDF第一页到Canvas预览；区域坐标始终用 PDF 原始坐标存储"""
        # 按文件加载专属区域 / 模板
        fname = os.path.basename(pdf_path)
        if fname in self.pdf_region_overrides:
            self.ocr_areas = [tuple(a) for a in self.pdf_region_overrides[fname]]
        elif self.template_ocr_areas and not self.ocr_areas:
            self.ocr_areas = list(self.template_ocr_areas)
        elif self.template_ocr_areas and self.process_mode.get() == "review":
            # 审核模式下切页：若无专属覆盖则用模板
            if fname not in self.pdf_region_overrides:
                self.ocr_areas = list(self.template_ocr_areas)

        self._clear_result_editors()
        self.current_screenshots = {}
        self.selected_area_idx = -1
        self.select_rect = None
        self.rect_start = (0, 0)
        self.last_event = None

        if self._pdf_doc is not None:
            try:
                self._pdf_doc.close()
            except Exception:
                pass
        self._pdf_doc = fitz.open(pdf_path)
        self.page = self._pdf_doc[0]

        self._compute_fit_scale()
        if reset_view:
            self.zoom_level = 1.0
            self.view_offset = [10.0, 10.0]
        self._sync_display_scale()
        self._redraw_pdf_image()
        self._refresh_area_listbox()
        self._switch_process_mode()

    def _redraw_pdf_image(self):
        """按当前 scale/offset 重绘 PDF 图像与区域框（区域 PDF 坐标不变）"""
        if not self.page:
            return
        self._sync_display_scale()
        pix = self.page.get_pixmap(matrix=fitz.Matrix(self.scale, self.scale))
        img = Image.frombytes("RGB", [pix.width, pix.height], pix.samples)
        self.canvas_image = ImageTk.PhotoImage(img)

        self.canvas.delete("all")
        ox, oy = self.view_offset
        self.canvas.create_image(
            ox, oy,
            anchor=tk.NW,
            image=self.canvas_image,
            tags="pdf_page",
        )
        # scrollregion 覆盖平移后可见范围
        self.canvas.config(
            scrollregion=(
                min(0, ox) - 50,
                min(0, oy) - 50,
                max(pix.width + ox + 50, self.canvas.winfo_width()),
                max(pix.height + oy + 50, self.canvas.winfo_height()),
            )
        )
        self._draw_ocr_areas()

    def _draw_ocr_areas(self):
        """绘制所有已保存的OCR区域到Canvas（PDF坐标 → 画布坐标）"""
        self.canvas.delete("area_layer")
        if not self.ocr_areas or not self.page:
            return

        for idx, area in enumerate(self.ocr_areas):
            x1, y1, x2, y2, area_name, process_type, is_date_format = area
            cv_x1, cv_y1 = self._pdf_to_canvas(x1, y1)
            cv_x2, cv_y2 = self._pdf_to_canvas(x2, y2)

            base_color = "green" if process_type == "screenshot" else "blue"
            color = "red" if idx == self.selected_area_idx else base_color
            width = 3 if idx == self.selected_area_idx else 2

            self.canvas.create_rectangle(
                cv_x1, cv_y1, cv_x2, cv_y2,
                outline=color, width=width,
                tags=("area_layer", f"area_{idx}"),
            )
            type_text = "📷" if process_type == "screenshot" else "🔍"
            self.canvas.create_text(
                cv_x1 + 5, cv_y1 - 10,
                text=f"{type_text} {area_name}",
                anchor=tk.NW,
                fill=color,
                font=("Arial", 9, "bold"),
                tags=("area_layer", f"area_text_{idx}"),
            )

            if idx == self.selected_area_idx:
                handle_size = self.resize_handle_size
                self.canvas.create_rectangle(
                    cv_x2 - handle_size, cv_y2 - handle_size,
                    cv_x2 + handle_size, cv_y2 + handle_size,
                    fill="red", outline="white",
                    tags=("area_layer", f"resize_handle_{idx}"),
                )

    def _on_canvas_click(self, event):
        """画布点击：框选 / 选中区域 / 缩放控制点"""
        if self.panning:
            return
        x, y = event.x, event.y
        self.last_event = event

        self.resizing = False
        for idx, area in enumerate(self.ocr_areas):
            x1, y1, x2, y2, _, _, _ = area
            cv_x2, cv_y2 = self._pdf_to_canvas(x2, y2)
            handle_size = self.resize_handle_size
            if (cv_x2 - handle_size <= x <= cv_x2 + handle_size and
                    cv_y2 - handle_size <= y <= cv_y2 + handle_size):
                self.selected_area_idx = idx
                self.resizing = True
                self.drag_start = (x, y)
                self._draw_ocr_areas()
                return

        self.dragging = False
        for idx, area in enumerate(self.ocr_areas):
            x1, y1, x2, y2, _, _, _ = area
            cv_x1, cv_y1 = self._pdf_to_canvas(x1, y1)
            cv_x2, cv_y2 = self._pdf_to_canvas(x2, y2)
            if cv_x1 <= x <= cv_x2 and cv_y1 <= y <= cv_y2:
                self.selected_area_idx = idx
                self.dragging = True
                self.drag_start = (x, y)
                self._draw_ocr_areas()
                return

        self.selected_area_idx = -1
        self.selecting = True
        self.rect_start = (x, y)  # 画布坐标
        self._draw_ocr_areas()

    def _on_canvas_drag(self, event):
        """画布拖动：框选 / 移动区域 / 调整区域大小（写回 PDF 坐标）"""
        if self.panning:
            return
        x, y = event.x, event.y

        if self.selecting and not self.dragging and not self.resizing:
            if self.select_rect:
                self.canvas.delete(self.select_rect)
            rx1, ry1 = self.rect_start
            self.select_rect = self.canvas.create_rectangle(
                rx1, ry1, x, y,
                outline="red", width=2, dash=(2, 2),
            )
            return

        if self.dragging and self.selected_area_idx >= 0:
            dx = x - self.drag_start[0]
            dy = y - self.drag_start[1]
            self.drag_start = (x, y)
            area = self.ocr_areas[self.selected_area_idx]
            x1, y1, x2, y2, name, process_type, is_date = area
            dx_pdf = dx / self.scale
            dy_pdf = dy / self.scale
            self.ocr_areas[self.selected_area_idx] = (
                x1 + dx_pdf, y1 + dy_pdf,
                x2 + dx_pdf, y2 + dy_pdf,
                name, process_type, is_date,
            )
            self._draw_ocr_areas()
            self._refresh_area_listbox()
            return

        if self.resizing and self.selected_area_idx >= 0:
            area = self.ocr_areas[self.selected_area_idx]
            x1, y1, x2, y2, name, process_type, is_date = area
            new_x2, new_y2 = self._canvas_to_pdf(x, y)
            if new_x2 > x1 + 5 and new_y2 > y1 + 5:
                self.ocr_areas[self.selected_area_idx] = (
                    x1, y1, new_x2, new_y2, name, process_type, is_date,
                )
                self._draw_ocr_areas()
                self._refresh_area_listbox()
                self.drag_start = (x, y)

    def _on_canvas_release(self, event):
        """画布释放：结束框选/拖动，同步模板与审核覆盖"""
        was_editing = self.dragging or self.resizing
        self.selecting = False
        self.dragging = False
        self.resizing = False
        self.last_event = event

        if was_editing and self.selected_area_idx >= 0:
            self.template_ocr_areas = list(self.ocr_areas)
            self._save_current_pdf_override()
            if self.process_mode.get() in ("auto", "review") and self.pdf_files:
                if self.process_mode.get() == "auto":
                    self.batch_process_btn.config(state=tk.NORMAL)
                else:
                    self.review_batch_btn.config(state=tk.NORMAL)

        # 框选后实时预览（仅 OCR+日期格式化）
        if self.process_type_var.get() == "ocr" and self.date_format_var.get() and self.page and self.rect_start != (0, 0):
            try:
                x1, y1 = self.rect_start
                x2, y2 = event.x, event.y
                x1, x2 = sorted([x1, x2])
                y1, y2 = sorted([y1, y2])
                if abs(x2 - x1) < 5 or abs(y2 - y1) < 5:
                    self.preview_label.config(text="框选区域太小，无法预览")
                    return
                pdf_x1, pdf_y1 = self._canvas_to_pdf(x1, y1)
                pdf_x2, pdf_y2 = self._canvas_to_pdf(x2, y2)
                rect = fitz.Rect(pdf_x1, pdf_y1, pdf_x2, pdf_y2)
                pix = self.page.get_pixmap(matrix=fitz.Matrix(2, 2), clip=rect)
                img = cv2.cvtColor(
                    np.frombuffer(pix.samples, dtype=np.uint8).reshape(pix.height, pix.width, 3),
                    cv2.COLOR_RGB2BGR,
                )
                raw_text = self._ocr_single_area(img, is_date_format=False)
                if raw_text.startswith("识别失败"):
                    self.preview_label.config(text=raw_text)
                    return
                if raw_text and raw_text != "无":
                    self.preview_label.config(
                        text=f"识别：{raw_text} → 格式化：{format_date_text(raw_text)}"
                    )
                else:
                    self.preview_label.config(text="框选区域未识别到文本")
            except Exception as e:
                self.preview_label.config(text=f"预览失败：{str(e)}")

    def _save_current_pdf_override(self):
        """把当前区域保存为该 PDF 的审核覆盖（及模板兜底）"""
        if not self.pdf_files:
            return
        fname = self.pdf_files[self.current_pdf_idx]
        if self.ocr_areas:
            self.pdf_region_overrides[fname] = list(self.ocr_areas)
            self.template_ocr_areas = list(self.ocr_areas)
        else:
            self.pdf_region_overrides.pop(fname, None)

    def _review_goto(self, new_idx):
        """审核模式切换 PDF：先保存当前调整"""
        if not self.pdf_files:
            return
        if not (0 <= new_idx < len(self.pdf_files)):
            return
        self._save_current_pdf_override()
        self.current_pdf_idx = new_idx
        self.current_pdf = os.path.join(self.pdf_folder, self.pdf_files[self.current_pdf_idx])
        # 清空再加载，避免误用上一份 ocr_areas
        self.ocr_areas = []
        self._render_pdf_preview(self.current_pdf, reset_view=True)
        self._update_progress_label()
        reviewed = len(self.pdf_region_overrides)
        self._show_status(
            f"审核中：{self.pdf_files[self.current_pdf_idx]} | 已保存调整 {reviewed}/{len(self.pdf_files)} 个文件",
            "info",
        )

    def _review_prev_pdf(self):
        if self.current_pdf_idx > 0:
            self._review_goto(self.current_pdf_idx - 1)

    def _review_next_pdf(self):
        if self.current_pdf_idx + 1 < len(self.pdf_files):
            self._review_goto(self.current_pdf_idx + 1)
        else:
            self._show_status("已是最后一个 PDF，可点击「审核完成并批量处理」", "info")

    def _review_finish_and_batch(self):
        """保存当前页调整后，启动批量（按各 PDF 覆盖区域）"""
        self._save_current_pdf_override()
        if not self.template_ocr_areas and not self.pdf_region_overrides:
            self._show_status("警告：请先设置至少一个区域", "warning")
            return
        confirm = messagebox.askyesno(
            "审核完成并批量处理",
            f"已记录 {len(self.pdf_region_overrides)}/{len(self.pdf_files)} 个文件的区域调整。\n"
            f"未单独调整的文件将使用通用模板。\n是否开始批量处理？",
        )
        if confirm:
            self._start_batch_process(from_review=True)

    def _add_ocr_area(self):
        """添加当前框选的区域到OCR列表（自动保存为模板）"""
        if not self.rect_start or not self.page or not self.last_event:
            self._show_status("警告：请先框选区域！", "warning")
            return

        x1, y1 = self.rect_start
        x2, y2 = self.last_event.x, self.last_event.y
        x1, x2 = sorted([x1, x2])
        y1, y2 = sorted([y1, y2])

        if abs(x2 - x1) < 5 or abs(y2 - y1) < 5:
            self._show_status("警告：框选区域太小，请重新选择！", "warning")
            return

        pdf_x1, pdf_y1 = self._canvas_to_pdf(x1, y1)
        pdf_x2, pdf_y2 = self._canvas_to_pdf(x2, y2)

        area_name = self.area_name.get().strip()
        process_type = self.process_type_var.get()
        is_date_format = self.date_format_var.get() if process_type == "ocr" else False

        if not area_name:
            self._show_status("警告：区域名称不能为空！", "warning")
            return

        rename_note = ""
        if any(area[4] == area_name for area in self.ocr_areas):
            old_name = area_name
            area_name = self._next_area_name()
            self._set_area_name_entry(area_name)
            rename_note = f"（名称「{old_name}」已存在，已自动改为「{area_name}」）"

        area_info = (pdf_x1, pdf_y1, pdf_x2, pdf_y2, area_name, process_type, is_date_format)
        self.ocr_areas.append(area_info)
        self.template_ocr_areas = list(self.ocr_areas)
        self._save_current_pdf_override()

        self._refresh_area_listbox()
        self._draw_ocr_areas()

        if self.select_rect:
            self.canvas.delete(self.select_rect)
            self.select_rect = None

        self._set_area_name_entry(self._next_area_name())
        self.rect_start = (0, 0)
        self.last_event = None

        mode = self.process_mode.get()
        if mode == "auto" and self.pdf_files:
            self.batch_process_btn.config(state=tk.NORMAL)
        elif mode == "review" and self.pdf_files:
            self.review_batch_btn.config(state=tk.NORMAL)

        type_note = "【OCR】" if process_type == "ocr" else "【截图】"
        date_note = "【日期格式化】" if is_date_format else ""
        self._show_status(
            f"成功：已添加区域：{area_name} {type_note}{date_note}{rename_note} | 当前共 {len(self.ocr_areas)} 个区域",
            "success",
        )
    
    def _delete_selected_area(self):
        """删除选中的区域（自动更新模板）"""
        selected_idx = self.area_listbox.curselection()
        if not selected_idx:
            self._show_status("警告：请先选中要删除的区域！", "warning")
            return
        
        idx = selected_idx[0]
        # 获取要删除的区域名称（用于后续清理编辑框）
        del_area_name = self.ocr_areas[idx][4]
        
        # 删除列表项和区域数据
        self.area_listbox.delete(idx)
        del self.ocr_areas[idx]
        
        # 自动更新模板与当前 PDF 覆盖
        self.template_ocr_areas = self.ocr_areas.copy()
        self._save_current_pdf_override()
        
        # 重置选中状态
        self.selected_area_idx = -1
        
        # 只重绘区域，不重新渲染整个PDF
        self._draw_ocr_areas()
        
        # 清空对应结果编辑框和截图
        if del_area_name in self.result_editors:
            del self.result_editors[del_area_name]
        if del_area_name in self.current_screenshots:
            del self.current_screenshots[del_area_name]
        self._clear_result_editors()
        
        if self.pdf_files:
            if self.process_mode.get() == "auto":
                self.batch_process_btn.config(state=tk.NORMAL if self.ocr_areas else tk.DISABLED)
            elif self.process_mode.get() == "review":
                self.review_batch_btn.config(state=tk.NORMAL if self.ocr_areas else tk.DISABLED)
        
        self._show_status(f"成功：已删除区域：{del_area_name} | 模板已自动更新", "success")
    
    def _clear_result_editors(self):
        """清空结果编辑区"""
        for widget in self.result_container.winfo_children():
            widget.destroy()
        self.result_editors = {}
        self.current_ocr_results = {}
    
    def _ocr_single_area(self, img, is_date_format):
        """
        对单个区域图片进行OCR识别（支持 EasyOCR / 百度标准 / 百度高精度）
        :param img: 区域图片（BGR）
        :param is_date_format: 是否进行日期格式化
        :return: 识别结果（格式化后/原始）
        """
        try:
            engine = self.ocr_engine_var.get()
            raw_text = ""

            if engine == OCR_EASY:
                reader = get_easyocr_reader()
                gray = cv2.cvtColor(img, cv2.COLOR_BGR2GRAY)
                thresh = cv2.adaptiveThreshold(
                    gray, 255, cv2.ADAPTIVE_THRESH_GAUSSIAN_C,
                    cv2.THRESH_BINARY_INV, blockSize=15, C=2
                )
                kernel = np.ones((1, 1), np.uint8)
                thresh = cv2.morphologyEx(thresh, cv2.MORPH_OPEN, kernel)
                result = reader.readtext(thresh, detail=0, paragraph=True)
                raw_text = "".join(result).strip()
            elif engine in (OCR_BAIDU_STANDARD, OCR_BAIDU_ACCURATE):
                self._apply_baidu_keys(silent=True)
                if not baidu_ocr_client.has_keys():
                    return "识别失败：未配置百度 API Key / Secret Key"
                raw_text = baidu_ocr_client.recognize(img, engine=engine)
            else:
                return f"识别失败：未知 OCR 引擎 {engine}"
            
            # 日期格式化处理
            if is_date_format and raw_text:
                return format_date_text(raw_text)
            else:
                return raw_text if raw_text else "无"
        except Exception as e:
            return f"识别失败：{str(e)}"
    
    def _capture_screenshot(self, img, area_name, pdf_idx):
        """
        捕获区域截图并保存到临时文件（修复：使用唯一文件名，避免特殊字符）
        :param img: 区域图片
        :param area_name: 区域名称
        :param pdf_idx: PDF索引
        :return: 截图文件路径
        """
        try:
            # 生成唯一的临时文件名（避免特殊字符）
            unique_id = str(uuid.uuid4())[:8]
            temp_filename = f"screenshot_{pdf_idx}_{area_name}_{unique_id}.png"
            # 清理文件名中的非法字符
            temp_filename = temp_filename.replace('/', '_').replace('\\', '_').replace(':', '_').replace('*', '_').replace('?', '_').replace('"', '_').replace('<', '_').replace('>', '_').replace('|', '_')
            temp_path = os.path.join(TEMP_DIR, temp_filename)
            
            # 先转换为PIL Image再保存（修复OpenCV的BGR/RGB问题）
            img_rgb = cv2.cvtColor(img, cv2.COLOR_BGR2RGB)
            pil_img = Image.fromarray(img_rgb)
            pil_img.save(temp_path, format='PNG')
            
            return temp_path
        except Exception as e:
            self._show_status(f"截图保存失败：{area_name} - {str(e)}", "error")
            return ""
    
    def _process_current_pdf(self):
        """处理当前PDF的所有区域（OCR识别或截图保存）"""
        if not self.ocr_areas:
            self._show_status("警告：请先添加至少一个区域！", "warning")
            return
        
        # 清空之前的结果
        self._clear_result_editors()
        self.current_ocr_results = {"文件名": self.pdf_files[self.current_pdf_idx]}
        self.current_screenshots = {}
        
        # 显示处理中提示
        self._show_status("处理中：正在处理当前PDF，请稍候...", "info")
        self.root.update()
        
        try:
            doc = fitz.open(self.current_pdf)
            page = doc[0]
            
            # 遍历所有区域
            for area in self.ocr_areas:
                x1, y1, x2, y2, area_name, process_type, is_date_format = area
                # 提取区域图片
                rect = fitz.Rect(x1, y1, x2, y2)
                pix = page.get_pixmap(
                    matrix=fitz.Matrix(2, 2),  # 放大2倍提升识别率/截图质量
                    clip=rect
                )
                # 转换为OpenCV格式
                img = cv2.cvtColor(
                    np.frombuffer(pix.samples, dtype=np.uint8).reshape(pix.height, pix.width, 3),
                    cv2.COLOR_RGB2BGR
                )
                
                if process_type == "ocr":
                    # OCR识别
                    ocr_result = self._ocr_single_area(img, is_date_format)
                    self.current_ocr_results[area_name] = ocr_result
                    
                    # 生成结果编辑框
                    self._create_result_editor(area_name, ocr_result)
                else:
                    # 截图保存
                    screenshot_path = self._capture_screenshot(img, area_name, self.current_pdf_idx)
                    if screenshot_path:
                        self.current_screenshots[area_name] = screenshot_path
                        self.current_ocr_results[area_name] = ""  # 标记截图列
                        
                        # 显示截图路径（界面上）
                        self._create_screenshot_label(area_name, screenshot_path)
            
            doc.close()
            # 启用保存并下一个按钮
            self.save_next_btn.config(state=tk.NORMAL)
            # 显示完成信息
            ocr_count = sum(1 for a in self.ocr_areas if a[5] == "ocr")
            screenshot_count = len(self.ocr_areas) - ocr_count
            self._show_status(f"成功：当前PDF处理完成！OCR区域：{ocr_count}个，截图区域：{screenshot_count}个 | OCR结果可修改，截图已保存到临时目录", "success")
        
        except Exception as e:
            self._show_status(f"错误：处理当前PDF失败：{str(e)}", "error")
    
    def _create_result_editor(self, area_name, initial_text):
        """创建单个区域的结果编辑框（OCR模式）"""
        # 创建行容器
        row_frame = ttk.Frame(self.result_container)
        row_frame.pack(fill=tk.X, pady=2)
        
        # 区域名称标签
        ttk.Label(row_frame, text=f"{area_name}（OCR）：", width=15, anchor=tk.W).pack(side=tk.LEFT)
        
        # 结果编辑框
        editor = ttk.Entry(row_frame, font=("Arial", 10))
        editor.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=5)
        editor.insert(0, initial_text)
        
        # 保存编辑框引用
        self.result_editors[area_name] = editor
    
    def _create_screenshot_label(self, area_name, screenshot_path):
        """创建截图提示标签（截图模式）"""
        # 创建行容器
        row_frame = ttk.Frame(self.result_container)
        row_frame.pack(fill=tk.X, pady=2)
        
        # 区域名称标签
        ttk.Label(row_frame, text=f"{area_name}（截图）：", width=15, anchor=tk.W).pack(side=tk.LEFT)
        
        # 截图路径标签（自动换行）
        ttk.Label(
            row_frame, 
            text=screenshot_path, 
            foreground="green",
            font=("Arial", 10),
            wraplength=600  # 设置自动换行宽度
        ).pack(side=tk.LEFT, padx=5)
    
    def _save_to_excel(self):
        """将结果保存到Excel文件（修复：正确插入图片并适配尺寸）"""
        excel_path = os.path.join(self.pdf_folder, "PDF处理结果.xlsx")
        
        # 创建工作簿
        wb = Workbook()
        ws = wb.active
        ws.title = "PDF处理结果"
        
        # 步骤1：写入纯文本结果
        df = pd.DataFrame(self.pdf_ocr_results)
        for r in dataframe_to_rows(df, index=False, header=True):
            ws.append(r)
        
        # 步骤2：插入截图到对应单元格（修复核心）
        # 先获取列名和列索引映射
        col_mapping = {col: idx+1 for idx, col in enumerate(df.columns)}
        
        # 遍历每一行（从第二行开始，跳过表头）
        for row_idx, screenshots in enumerate(self.pdf_screenshots, start=2):
            # 遍历当前行的所有截图
            for area_name, path in screenshots.items():
                if area_name in col_mapping and os.path.exists(path):
                    col_idx = col_mapping[area_name]
                    cell_address = f"{get_column_letter(col_idx)}{row_idx}"
                    
                    try:
                        # 用PIL打开图片，避免OpenPyXL的路径问题
                        pil_img = Image.open(path)
                        # 调整图片大小（最大宽度150像素，等比例缩放）
                        max_width = 150
                        max_height = 200
                        width, height = pil_img.size
                        
                        # 等比例缩放
                        if width > max_width:
                            ratio = max_width / width
                            height = int(height * ratio)
                            width = max_width
                        if height > max_height:
                            ratio = max_height / height
                            width = int(width * ratio)
                            height = max_height
                        
                        # 创建OpenPyXL图片对象
                        img = XLImage(path)
                        img.width = width
                        img.height = height
                        
                        # 插入图片到单元格（锚点设为单元格）
                        ws.add_image(img, cell_address)
                        
                        # 修复：正确设置行高和列宽（单位换算）
                        # 列宽：字符单位（1字符≈8.38像素）
                        ws.column_dimensions[get_column_letter(col_idx)].width = max(width / 8, 15)
                        # 行高：磅（1磅≈1.333像素）
                        current_row_height = ws.row_dimensions[row_idx].height or 20
                        new_row_height = height * 0.75 + 10  # 0.75是像素转磅的系数
                        if new_row_height > current_row_height:
                            ws.row_dimensions[row_idx].height = new_row_height
                            
                    except Exception as e:
                        self._show_status(f"插入截图失败：{area_name} - {str(e)}", "warning")
        
        # 保存Excel文件
        wb.save(excel_path)
        return excel_path
    
    def _save_and_next(self):
        """保存当前PDF的结果，切换到下一个PDF - 核心修复：分离存储文本和截图"""
        # 收集手动修改后的结果（仅OCR区域）
        for area_name, editor in self.result_editors.items():
            self.current_ocr_results[area_name] = editor.get().strip()
        
        # 1. 保存纯文本结果到pdf_ocr_results
        self.pdf_ocr_results.append(self.current_ocr_results)
        # 2. 保存截图路径到pdf_screenshots（一一对应）
        self.pdf_screenshots.append(self.current_screenshots)
        
        # 保存到Excel（实时写入，避免数据丢失）
        excel_path = self._save_to_excel()
        
        # 检查是否还有下一个PDF
        if self.current_pdf_idx + 1 < len(self.pdf_files):
            # 切换到下一个PDF
            self.current_pdf_idx += 1
            self.current_pdf = os.path.join(self.pdf_folder, self.pdf_files[self.current_pdf_idx])
            # 渲染新PDF（自动继承模板区域）
            self._render_pdf_preview(self.current_pdf)
            self._update_progress_label()
            
            # 重置按钮状态
            self.save_next_btn.config(state=tk.DISABLED)
            # 显示切换成功信息
            self._show_status(f"成功：已保存当前PDF结果到Excel！已切换到：{self.pdf_files[self.current_pdf_idx]} | 已自动继承区域设置", "success")
        else:
            # 所有PDF处理完成
            # 注意：处理完成后暂不清理临时文件，确保Excel中图片正常显示
            self._show_status(f"成功：所有PDF处理完成！共处理{len(self.pdf_files)}个文件 | 结果已保存到：{excel_path} | 提示：临时截图文件将在关闭程序时自动清理", "success")
            self.process_current_btn.config(state=tk.DISABLED)
            self.save_next_btn.config(state=tk.DISABLED)
    
    # ===================== 全自动 / 审核后批量处理 =====================
    def _get_areas_for_pdf(self, pdf_file):
        """优先使用该 PDF 的审核覆盖区域，否则用通用模板"""
        if pdf_file in self.pdf_region_overrides and self.pdf_region_overrides[pdf_file]:
            return list(self.pdf_region_overrides[pdf_file])
        return list(self.template_ocr_areas)

    def _start_batch_process(self, from_review=False):
        """启动批量处理（在新线程中执行，避免界面卡死）"""
        if not self.pdf_files:
            self._show_status("警告：没有加载任何PDF文件！", "warning")
            return
        
        if not self.template_ocr_areas and not self.pdf_region_overrides:
            self._show_status("警告：请先为第一个PDF设置好OCR/截图区域！", "warning")
            return
        
        if self.batch_processing:
            self._show_status("警告：批量处理正在进行中，请等待！", "warning")
            return
        
        if not from_review:
            confirm = messagebox.askyesno(
                "确认批量处理",
                f"即将批量处理{len(self.pdf_files)}个PDF文件。\n"
                f"已单独调整区域：{len(self.pdf_region_overrides)} 个；其余使用通用模板。\n是否继续？"
            )
            if not confirm:
                return
        
        # 重置结果列表
        self.pdf_ocr_results = []
        self.pdf_screenshots = []
        
        # 启动新线程执行批量处理
        self.batch_processing = True
        self.batch_process_btn.config(state=tk.DISABLED)
        self.review_batch_btn.config(state=tk.DISABLED)
        self._show_status("开始批量处理：正在处理所有PDF文件，请稍候...", "info")
        
        batch_thread = threading.Thread(target=self._batch_process_all_pdfs)
        batch_thread.daemon = True
        batch_thread.start()
    
    def _batch_process_all_pdfs(self):
        """批量处理所有PDF文件（在后台线程中执行）"""
        total_files = len(self.pdf_files)
        
        try:
            for idx, pdf_file in enumerate(self.pdf_files):
                # 更新进度
                progress_msg = f"处理中：{idx+1}/{total_files} - {pdf_file}"
                self.batch_progress_var.set(progress_msg)
                self._show_status(progress_msg, "info")
                
                # 处理单个PDF
                pdf_path = os.path.join(self.pdf_folder, pdf_file)
                pdf_result = {"文件名": pdf_file}
                pdf_screenshots = {}
                
                doc = fitz.open(pdf_path)
                page = doc[0]
                
                areas = self._get_areas_for_pdf(pdf_file)
                if not areas:
                    doc.close()
                    pdf_result["备注"] = "无区域配置"
                    self.pdf_ocr_results.append(pdf_result)
                    self.pdf_screenshots.append({})
                    continue

                for area in areas:
                    x1, y1, x2, y2, area_name, process_type, is_date_format = area
                    rect = fitz.Rect(x1, y1, x2, y2)
                    pix = page.get_pixmap(
                        matrix=fitz.Matrix(2, 2),
                        clip=rect
                    )
                    img = cv2.cvtColor(
                        np.frombuffer(pix.samples, dtype=np.uint8).reshape(pix.height, pix.width, 3),
                        cv2.COLOR_RGB2BGR
                    )
                    
                    if process_type == "ocr":
                        ocr_result = self._ocr_single_area(img, is_date_format)
                        pdf_result[area_name] = ocr_result
                    else:
                        screenshot_path = self._capture_screenshot(img, area_name, idx)
                        if screenshot_path:
                            pdf_screenshots[area_name] = screenshot_path
                            pdf_result[area_name] = ""
                
                doc.close()
                
                self.pdf_ocr_results.append(pdf_result)
                self.pdf_screenshots.append(pdf_screenshots)
                
                if (idx + 1) % 10 == 0:
                    self.root.after(0, lambda: self._save_to_excel())
            
            excel_path = self._save_to_excel()
            self.root.after(0, lambda: self._batch_process_complete(excel_path, total_files))
        
        except Exception as e:
            error_msg = f"批量处理失败：{str(e)}"
            self.root.after(0, lambda: self._show_status(error_msg, "error"))
            self.root.after(0, lambda: self.batch_progress_var.set(f"处理失败：{str(e)}"))
            self.batch_processing = False
            self.root.after(0, lambda: self.batch_process_btn.config(state=tk.NORMAL))
            self.root.after(0, lambda: self.review_batch_btn.config(state=tk.NORMAL))
    
    def _batch_process_complete(self, excel_path, total_files):
        """批量处理完成后的UI更新"""
        self.batch_processing = False
        self.batch_progress_var.set(f"处理完成：共{total_files}个文件")
        self._switch_process_mode()
        self._show_status(f"成功：批量处理完成！共处理{total_files}个PDF文件 | 结果已保存到：{excel_path} | 临时截图文件将在关闭程序时自动清理", "success")
        messagebox.showinfo("批量处理完成", f"已成功处理{total_files}个PDF文件！\n结果文件：{excel_path}")

# ===================== 运行程序 =====================
if __name__ == "__main__":
    # 检查依赖库
    missing_libs = []
    try:
        import fitz
    except ImportError:
        missing_libs.append("pymupdf")
    
    try:
        import openpyxl
    except ImportError:
        missing_libs.append("openpyxl")

    # EasyOCR / requests 按所选引擎按需使用；缺库时启动仍允许，识别时再报错
    soft_missing = []
    try:
        import easyocr  # noqa: F401
    except ImportError:
        soft_missing.append("easyocr（本地 OCR 需要）")
    if requests is None:
        soft_missing.append("requests（百度 OCR 需要）")
    
    if missing_libs:
        # 这里保留最后一个弹窗，因为是启动前的关键依赖提示
        messagebox.showerror(
            "依赖缺失", 
            f"缺少必要的库：{', '.join(missing_libs)}\n请运行以下命令安装：\n"
            f"pip install {' '.join(missing_libs)} pandas opencv-python pillow requests"
        )
    else:
        ensure_app_dirs()
        root = tk.Tk()
        app = PDFOCRApp(root)
        if soft_missing:
            app._show_status(
                f"提示：可选依赖未安装 — {', '.join(soft_missing)} | pip install easyocr requests",
                "warning",
            )
        root.mainloop()