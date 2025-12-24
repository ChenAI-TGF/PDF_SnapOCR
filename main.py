import tkinter as tk
from tkinter import ttk, filedialog, messagebox
import fitz  # PyMuPDF，用于PDF处理
import easyocr
import pandas as pd
import os
import cv2
import numpy as np
from PIL import Image, ImageTk
import math
import tempfile
import shutil
from openpyxl import Workbook
from openpyxl.drawing.image import Image as XLImage
from openpyxl.utils.dataframe import dataframe_to_rows
from openpyxl.utils import get_column_letter
import uuid  # 新增：生成唯一文件名
import threading  # 新增：批量处理线程

# ===================== 基础配置 =====================
# 初始化EasyOCR（中文+英文）
reader = easyocr.Reader(['ch_sim', 'en'], gpu=False, verbose=False)

# 临时目录（用于保存截图）
TEMP_DIR = tempfile.mkdtemp(prefix="pdf_ocr_screenshot_")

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
        self.canvas_image = None  # Canvas显示的图片
        self.scale = 1.0      # PDF渲染缩放比例
        self.selecting = False # 是否正在框选新区域
        self.select_rect = None # 框选的矩形对象（Canvas）
        self.rect_start = (0, 0) # 框选起点
        self.last_event = None # 记录最后一次鼠标松开事件
        
        # 模板相关（自动保存）
        self.template_ocr_areas = []  # OCR区域模板（切换PDF时继承）
        self.ocr_areas = []           # 当前PDF的OCR区域
        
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
        
        # 新增：模式选择变量
        self.process_mode = tk.StringVar(value="manual")  # manual:手动模式, auto:全自动模式
        self.batch_processing = False  # 是否正在批量处理
        
        # 创建UI界面
        self._create_ui()
        
        # 绑定快捷键（改为F2键）
        self._bind_shortcuts()
    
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
        # 阻止事件冒泡，避免冲突
        event.widget.focus_set()
        
        if self.process_mode.get() == "manual":
            # 手动模式：原有逻辑
            if self.save_next_btn['state'] == tk.NORMAL:
                self._save_and_next()
            elif self.process_current_btn['state'] == tk.NORMAL:
                self._process_current_pdf()
        else:
            # 全自动模式：触发批量处理
            if self.batch_process_btn['state'] == tk.NORMAL:
                self._start_batch_process()
    
    def _create_ui(self):
        # ========== 顶部操作栏 ==========
        top_frame = ttk.Frame(self.root, padding="10")
        top_frame.pack(fill=tk.X)
        
        # 新增：模式选择
        mode_frame = ttk.LabelFrame(top_frame, text="处理模式", padding="5")
        mode_frame.pack(side=tk.LEFT, padx=5)
        
        manual_radio = ttk.Radiobutton(
            mode_frame,
            text="手动模式（逐个审核）",
            variable=self.process_mode,
            value="manual",
            command=self._switch_process_mode
        )
        manual_radio.pack(side=tk.LEFT, padx=5)
        
        auto_radio = ttk.Radiobutton(
            mode_frame,
            text="全自动模式（批量处理）",
            variable=self.process_mode,
            value="auto",
            command=self._switch_process_mode
        )
        auto_radio.pack(side=tk.LEFT, padx=5)
        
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
        
        # 新增：全自动模式按钮
        self.batch_process_btn = ttk.Button(
            top_frame, text="批量处理所有PDF", 
            command=self._start_batch_process,
            state=tk.DISABLED
        )
        self.batch_process_btn.pack(side=tk.LEFT, padx=5)
        
        # 新增：批量处理进度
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
        
        # PDF预览画布（修改鼠标事件绑定）
        self.canvas = tk.Canvas(mid_frame, bg="white", bd=1, relief=tk.SUNKEN)
        self.canvas.pack(side=tk.LEFT, fill=tk.BOTH, expand=True, padx=5)
        # 重新绑定鼠标事件（支持区域选择/拖动/缩放）
        self.canvas.bind("<ButtonPress-1>", self._on_canvas_click)
        self.canvas.bind("<B1-Motion>", self._on_canvas_drag)
        self.canvas.bind("<ButtonRelease-1>", self._on_canvas_release)
        
        # 区域设置面板
        setting_frame = ttk.LabelFrame(mid_frame, text="区域设置（可拖动/缩放已添加区域）", padding="10")
        setting_frame.config(width=380)
        setting_frame.pack(side=tk.RIGHT, fill=tk.Y, padx=5)
        setting_frame.pack_propagate(False)
        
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
            wraplength=350,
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
            text="就绪 - 请选择PDF文件夹开始操作 | 快捷键：F2键触发处理/保存 | 支持OCR识别（可日期格式化）和截图保存两种模式 | 支持手动/全自动两种处理模式",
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
        if mode == "manual":
            # 手动模式：显示手动按钮，隐藏批量按钮
            self.process_current_btn.config(state=tk.NORMAL if self.pdf_files else tk.DISABLED)
            self.save_next_btn.config(state=tk.DISABLED)
            self.batch_process_btn.config(state=tk.DISABLED)
            self.batch_progress_var.set("手动模式：逐个处理并审核结果")
            self._show_status("已切换到手动模式：需要逐个处理PDF并审核OCR结果", "info")
        else:
            # 全自动模式：隐藏手动按钮，显示批量按钮
            self.process_current_btn.config(state=tk.DISABLED)
            self.save_next_btn.config(state=tk.DISABLED)
            self.batch_process_btn.config(state=tk.NORMAL if self.pdf_files and self.template_ocr_areas else tk.DISABLED)
            self.batch_progress_var.set("全自动模式：设置好区域后点击批量处理")
            self._show_status("已切换到全自动模式：设置好区域模板后，可批量处理所有PDF", "info")
    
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
        
        # 重置状态
        self.current_pdf_idx = 0
        self.pdf_ocr_results = []
        self.pdf_screenshots = []
        self.current_ocr_results = {}
        self.result_editors = {}
        self.current_screenshots = {}
        self.template_ocr_areas = []  # 初始模板为空
        self.ocr_areas = []
        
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
        # 更新全自动模式按钮状态
        if self.process_mode.get() == "auto" and self.pdf_files:
            self.batch_process_btn.config(state=tk.NORMAL if self.ocr_areas else tk.DISABLED)
    
    def _render_pdf_preview(self, pdf_path):
        """渲染PDF第一页到Canvas预览，继承模板OCR区域"""
        # 继承模板OCR区域（不再清空）
        if self.template_ocr_areas and not self.ocr_areas:
            self.ocr_areas = self.template_ocr_areas.copy()
        # 清空结果编辑区和当前截图
        self._clear_result_editors()
        self.current_screenshots = {}
        
        # 重置选中状态
        self.selected_area_idx = -1
        
        # 打开PDF并获取第一页
        doc = fitz.open(pdf_path)
        self.page = doc[0]
        
        # 获取页面尺寸并计算缩放比例（适配Canvas）
        page_rect = self.page.rect
        canvas_width = self.canvas.winfo_width() - 20
        canvas_height = self.canvas.winfo_height() - 20
        
        # 计算等比例缩放
        if canvas_width == 0 or canvas_height == 0:
            self.scale = 1.0
        else:
            scale_x = canvas_width / page_rect.width
            scale_y = canvas_height / page_rect.height
            self.scale = min(scale_x, scale_y)
        
        # 渲染PDF页面为图片（PNG）
        pix = self.page.get_pixmap(matrix=fitz.Matrix(self.scale, self.scale))
        img = Image.frombytes("RGB", [pix.width, pix.height], pix.samples)
        self.canvas_image = ImageTk.PhotoImage(img)
        
        # 在Canvas上显示图片
        self.canvas.delete("all")
        self.canvas.create_image(
            10, 10, 
            anchor=tk.NW, 
            image=self.canvas_image
        )
        self.canvas.config(scrollregion=(0, 0, pix.width+20, pix.height+20))
        
        # 绘制继承的OCR区域（包含选中状态和缩放控制点）
        self._draw_ocr_areas()
        # 刷新区域列表框
        self._refresh_area_listbox()
    
    def _draw_ocr_areas(self):
        """绘制所有已保存的OCR区域到Canvas（支持选中状态和缩放控制点）"""
        if not self.ocr_areas or not self.page:
            return
        
        # 先清除旧的区域和控制点（保留背景图片）
        for idx in range(len(self.ocr_areas)):
            self.canvas.delete(f"area_{idx}")
            self.canvas.delete(f"resize_handle_{idx}")
            self.canvas.delete(f"area_text_{idx}")
        
        # 遍历所有OCR区域，转换为Canvas坐标并绘制
        for idx, area in enumerate(self.ocr_areas):
            x1, y1, x2, y2, area_name, process_type, is_date_format = area
            # 转换为Canvas坐标（PDF原始坐标 → 缩放后坐标 + Canvas边距）
            cv_x1 = x1 * self.scale + 10
            cv_y1 = y1 * self.scale + 10
            cv_x2 = x2 * self.scale + 10
            cv_y2 = y2 * self.scale + 10
            
            # 选中的区域用红色，未选中用蓝色；截图模式用绿色
            base_color = "green" if process_type == "screenshot" else "blue"
            color = "red" if idx == self.selected_area_idx else base_color
            width = 3 if idx == self.selected_area_idx else 2
            
            # 绘制区域框
            self.canvas.create_rectangle(
                cv_x1, cv_y1, cv_x2, cv_y2,
                outline=color, width=width, tags=f"area_{idx}"
            )
            # 在框选区域左上角显示区域名称和类型
            type_text = "📷" if process_type == "screenshot" else "🔍"
            self.canvas.create_text(
                cv_x1 + 5, cv_y1 - 10,
                text=f"{type_text} {area_name}",
                anchor=tk.NW,
                fill=color,
                font=("Arial", 9, "bold"),
                tags=f"area_text_{idx}"
            )
            
            # 为选中的区域绘制缩放控制点（右下角）
            if idx == self.selected_area_idx:
                handle_size = self.resize_handle_size
                self.canvas.create_rectangle(
                    cv_x2 - handle_size, cv_y2 - handle_size,
                    cv_x2 + handle_size, cv_y2 + handle_size,
                    fill="red", outline="white", tags=f"resize_handle_{idx}"
                )
    
    def _on_canvas_click(self, event):
        """画布点击事件：区分框选新区域、选中已有区域、点击缩放控制点"""
        x, y = event.x, event.y
        self.last_event = event
        
        # 先检查是否点击了缩放控制点
        self.resizing = False
        for idx, area in enumerate(self.ocr_areas):
            x1, y1, x2, y2, _, _, _ = area
            cv_x2 = x2 * self.scale + 10
            cv_y2 = y2 * self.scale + 10
            handle_size = self.resize_handle_size
            
            # 检查是否点击右下角控制点
            if (cv_x2 - handle_size <= x <= cv_x2 + handle_size and
                cv_y2 - handle_size <= y <= cv_y2 + handle_size):
                self.selected_area_idx = idx
                self.resizing = True
                self.drag_start = (x, y)
                self._draw_ocr_areas()
                return
        
        # 检查是否点击了已有区域
        self.dragging = False
        for idx, area in enumerate(self.ocr_areas):
            x1, y1, x2, y2, _, _, _ = area
            cv_x1 = x1 * self.scale + 10
            cv_y1 = y1 * self.scale + 10
            cv_x2 = x2 * self.scale + 10
            cv_y2 = y2 * self.scale + 10
            
            if cv_x1 <= x <= cv_x2 and cv_y1 <= y <= cv_y2:
                self.selected_area_idx = idx
                self.dragging = True
                self.drag_start = (x, y)
                self._draw_ocr_areas()
                return
        
        # 未点击任何区域/控制点，开始框选新区域
        self.selected_area_idx = -1
        self.selecting = True
        self.rect_start = (event.x - 10, event.y - 10)
        self._draw_ocr_areas()  # 重绘清除选中状态
    
    def _on_canvas_drag(self, event):
        """画布拖动事件：区分框选新区域、拖动已有区域、缩放已有区域（优化拖动流畅性）"""
        x, y = event.x, event.y
        
        # 1. 框选新区域
        if self.selecting and not self.dragging and not self.resizing:
            if self.select_rect:
                self.canvas.delete(self.select_rect)
            rx1, ry1 = self.rect_start
            self.select_rect = self.canvas.create_rectangle(
                rx1 + 10, ry1 + 10, x, y,
                outline="red", width=2, dash=(2, 2)
            )
            return
        
        # 2. 拖动已有区域（核心优化：不重新渲染整个PDF，只更新区域坐标并重绘）
        if self.dragging and self.selected_area_idx >= 0:
            # 计算拖动偏移量
            dx = x - self.drag_start[0]
            dy = y - self.drag_start[1]
            
            # 更新拖动起点（累积偏移量）
            self.drag_start = (x, y)
            
            # 获取当前选中区域的坐标
            area = self.ocr_areas[self.selected_area_idx]
            x1, y1, x2, y2, name, process_type, is_date = area
            
            # 转换偏移量为PDF原始坐标
            dx_pdf = dx / self.scale
            dy_pdf = dy / self.scale
            
            # 更新区域坐标
            new_area = (
                x1 + dx_pdf, y1 + dy_pdf,
                x2 + dx_pdf, y2 + dy_pdf,
                name, process_type, is_date
            )
            self.ocr_areas[self.selected_area_idx] = new_area
            
            # 只重绘区域，不重新渲染整个PDF（关键优化）
            self._draw_ocr_areas()
            # 实时更新列表框
            self._refresh_area_listbox()
            return
        
        # 3. 缩放已有区域（核心优化：不重新渲染整个PDF）
        if self.resizing and self.selected_area_idx >= 0:
            # 获取当前选中区域的坐标
            area = self.ocr_areas[self.selected_area_idx]
            x1, y1, x2, y2, name, process_type, is_date = area
            
            # 转换鼠标坐标为PDF原始坐标
            new_x2 = (x - 10) / self.scale
            new_y2 = (y - 10) / self.scale
            
            # 确保缩放后的区域有效（最小尺寸限制）
            if new_x2 > x1 + 5 and new_y2 > y1 + 5:
                new_area = (x1, y1, new_x2, new_y2, name, process_type, is_date)
                self.ocr_areas[self.selected_area_idx] = new_area
                
                # 只重绘区域，不重新渲染整个PDF（关键优化）
                self._draw_ocr_areas()
                # 实时更新列表框
                self._refresh_area_listbox()
                self.drag_start = (x, y)
    
    def _on_canvas_release(self, event):
        """画布释放事件：结束框选/拖动/缩放，更新模板"""
        self.selecting = False
        self.dragging = False
        self.resizing = False
        self.last_event = event  # 保存鼠标松开事件，供添加区域时使用
        
        # 拖动/缩放结束后，更新模板（确保后续PDF继承最新区域）
        if self.selected_area_idx >= 0:
            self.template_ocr_areas = self.ocr_areas.copy()
            # 更新全自动模式按钮状态
            if self.process_mode.get() == "auto" and self.pdf_files:
                self.batch_process_btn.config(state=tk.NORMAL)
        
        # 框选后实时预览（仅OCR+日期格式化模式）
        if self.process_type_var.get() == "ocr" and self.date_format_var.get() and self.page and self.rect_start != (0, 0):
            try:
                x1, y1 = self.rect_start
                x2, y2 = event.x - 10, event.y - 10
                x1, x2 = sorted([x1, x2])
                y1, y2 = sorted([y1, y2])
                
                # 过滤过小的区域
                if abs(x2 - x1) < 5 or abs(y2 - y1) < 5:
                    self.preview_label.config(text="框选区域太小，无法预览")
                    return
                
                # 转换为PDF原始坐标
                pdf_x1 = x1 / self.scale
                pdf_y1 = y1 / self.scale
                pdf_x2 = x2 / self.scale
                pdf_y2 = y2 / self.scale
                
                # 提取区域图片
                rect = fitz.Rect(pdf_x1, pdf_y1, pdf_x2, pdf_y2)
                pix = self.page.get_pixmap(matrix=fitz.Matrix(2, 2), clip=rect)
                img = cv2.cvtColor(
                    np.frombuffer(pix.samples, dtype=np.uint8).reshape(pix.height, pix.width, 3),
                    cv2.COLOR_RGB2BGR
                )
                
                # 识别文本
                gray = cv2.cvtColor(img, cv2.COLOR_BGR2GRAY)
                thresh = cv2.adaptiveThreshold(
                    gray, 255, cv2.ADAPTIVE_THRESH_GAUSSIAN_C,
                    cv2.THRESH_BINARY_INV, blockSize=15, C=2
                )
                kernel = np.ones((1, 1), np.uint8)
                thresh = cv2.morphologyEx(thresh, cv2.MORPH_OPEN, kernel)
                result = reader.readtext(thresh, detail=0, paragraph=True)
                raw_text = "".join(result).strip()
                
                # 显示格式化预览
                if raw_text:
                    preview_text = f"识别：{raw_text} → 格式化：{format_date_text(raw_text)}"
                    self.preview_label.config(text=preview_text)
                else:
                    self.preview_label.config(text="框选区域未识别到文本")
            except Exception as e:
                self.preview_label.config(text=f"预览失败：{str(e)}")
    
    def _add_ocr_area(self):
        """添加当前框选的区域到OCR列表（自动保存为模板）"""
        if not self.rect_start or not self.page or not self.last_event:
            self._show_status("警告：请先框选区域！", "warning")
            return
        
        # 获取框选的坐标（转换为PDF原始坐标）
        x1, y1 = self.rect_start
        x2, y2 = self.last_event.x - 10, self.last_event.y - 10
        
        # 确保坐标顺序正确（左上→右下）
        x1, x2 = sorted([x1, x2])
        y1, y2 = sorted([y1, y2])
        
        # 过滤无效区域（太小的区域不添加）
        if abs(x2 - x1) < 5 or abs(y2 - y1) < 5:
            self._show_status("警告：框选区域太小，请重新选择！", "warning")
            return
        
        # 转换为PDF原始尺寸的坐标
        pdf_x1 = x1 / self.scale
        pdf_y1 = y1 / self.scale
        pdf_x2 = x2 / self.scale
        pdf_y2 = y2 / self.scale
        
        # 获取区域名称、处理方式和日期格式化选项
        area_name = self.area_name.get().strip()
        process_type = self.process_type_var.get()
        is_date_format = self.date_format_var.get() if process_type == "ocr" else False
        
        if not area_name:
            self._show_status("警告：区域名称不能为空！", "warning")
            return
        
        # 检查是否重名
        for i, area in enumerate(self.ocr_areas):
            if area[4] == area_name:
                # 直接覆盖重名区域（不再弹窗确认）
                self.ocr_areas.pop(i)
                self._show_status(f"提示：区域名称「{area_name}」已存在，已自动覆盖", "info")
                break
        
        # 添加到区域列表
        area_info = (pdf_x1, pdf_y1, pdf_x2, pdf_y2, area_name, process_type, is_date_format)
        self.ocr_areas.append(area_info)
        
        # 自动保存为模板
        self.template_ocr_areas = self.ocr_areas.copy()
        
        # 刷新列表框和Canvas
        self._refresh_area_listbox()
        self._draw_ocr_areas()
        
        # 清空临时选框
        if self.select_rect:
            self.canvas.delete(self.select_rect)
            self.select_rect = None
        
        # 更新全自动模式按钮状态
        if self.process_mode.get() == "auto" and self.pdf_files:
            self.batch_process_btn.config(state=tk.NORMAL)
        
        # 显示成功信息
        type_note = "【OCR】" if process_type == "ocr" else "【截图】"
        date_note = "【日期格式化】" if is_date_format else ""
        self._show_status(f"成功：已添加区域：{area_name} {type_note}{date_note} | 模板已自动保存", "success")
    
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
        
        # 自动更新模板
        self.template_ocr_areas = self.ocr_areas.copy()
        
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
        
        # 更新全自动模式按钮状态
        if self.process_mode.get() == "auto" and self.pdf_files:
            self.batch_process_btn.config(state=tk.NORMAL if self.ocr_areas else tk.DISABLED)
        
        self._show_status(f"成功：已删除区域：{del_area_name} | 模板已自动更新", "success")
    
    def _clear_result_editors(self):
        """清空结果编辑区"""
        for widget in self.result_container.winfo_children():
            widget.destroy()
        self.result_editors = {}
        self.current_ocr_results = {}
    
    def _ocr_single_area(self, img, is_date_format):
        """
        对单个区域图片进行OCR识别
        :param img: 区域图片
        :param is_date_format: 是否进行日期格式化
        :return: 识别结果（格式化后/原始）
        """
        try:
            gray = cv2.cvtColor(img, cv2.COLOR_BGR2GRAY)
            thresh = cv2.adaptiveThreshold(
                gray, 255, cv2.ADAPTIVE_THRESH_GAUSSIAN_C,
                cv2.THRESH_BINARY_INV, blockSize=15, C=2
            )
            kernel = np.ones((1, 1), np.uint8)
            thresh = cv2.morphologyEx(thresh, cv2.MORPH_OPEN, kernel)
            result = reader.readtext(thresh, detail=0, paragraph=True)
            raw_text = "".join(result).strip()
            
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
    
    # ===================== 新增：全自动批量处理功能 =====================
    def _start_batch_process(self):
        """启动批量处理（在新线程中执行，避免界面卡死）"""
        if not self.pdf_files:
            self._show_status("警告：没有加载任何PDF文件！", "warning")
            return
        
        if not self.template_ocr_areas:
            self._show_status("警告：请先为第一个PDF设置好OCR/截图区域！", "warning")
            return
        
        if self.batch_processing:
            self._show_status("警告：批量处理正在进行中，请等待！", "warning")
            return
        
        # 确认批量处理
        confirm = messagebox.askyesno(
            "确认批量处理",
            f"即将批量处理{len(self.pdf_files)}个PDF文件，使用当前设置的区域模板。\n是否继续？"
        )
        if not confirm:
            return
        
        # 重置结果列表
        self.pdf_ocr_results = []
        self.pdf_screenshots = []
        
        # 启动新线程执行批量处理
        self.batch_processing = True
        self.batch_process_btn.config(state=tk.DISABLED)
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
                
                # 使用模板区域处理
                for area in self.template_ocr_areas:
                    x1, y1, x2, y2, area_name, process_type, is_date_format = area
                    # 提取区域图片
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
                        # OCR识别
                        ocr_result = self._ocr_single_area(img, is_date_format)
                        pdf_result[area_name] = ocr_result
                    else:
                        # 截图保存
                        screenshot_path = self._capture_screenshot(img, area_name, idx)
                        if screenshot_path:
                            pdf_screenshots[area_name] = screenshot_path
                            pdf_result[area_name] = ""
                
                doc.close()
                
                # 保存结果
                self.pdf_ocr_results.append(pdf_result)
                self.pdf_screenshots.append(pdf_screenshots)
                
                # 每处理10个文件保存一次Excel，避免数据丢失
                if (idx + 1) % 10 == 0:
                    self.root.after(0, lambda: self._save_to_excel())
            
            # 全部处理完成，保存最终Excel
            excel_path = self._save_to_excel()
            
            # 更新UI状态
            self.root.after(0, lambda: self._batch_process_complete(excel_path, total_files))
        
        except Exception as e:
            error_msg = f"批量处理失败：{str(e)}"
            self.root.after(0, lambda: self._show_status(error_msg, "error"))
            self.root.after(0, lambda: self.batch_progress_var.set(f"处理失败：{str(e)}"))
            self.batch_processing = False
            self.root.after(0, lambda: self.batch_process_btn.config(state=tk.NORMAL))
    
    def _batch_process_complete(self, excel_path, total_files):
        """批量处理完成后的UI更新"""
        self.batch_processing = False
        self.batch_progress_var.set(f"处理完成：共{total_files}个文件")
        self.batch_process_btn.config(state=tk.NORMAL)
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
        import easyocr
    except ImportError:
        missing_libs.append("easyocr")
    
    try:
        import openpyxl
    except ImportError:
        missing_libs.append("openpyxl")
    
    if missing_libs:
        # 这里保留最后一个弹窗，因为是启动前的关键依赖提示
        messagebox.showerror(
            "依赖缺失", 
            f"缺少必要的库：{', '.join(missing_libs)}\n请运行以下命令安装：\n"
            f"pip install {' '.join(missing_libs)} pandas opencv-python pillow"
        )
    else:
        root = tk.Tk()
        app = PDFOCRApp(root)
        root.mainloop()