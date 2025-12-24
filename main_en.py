import tkinter as tk
from tkinter import ttk, filedialog, messagebox
import fitz  # PyMuPDF for PDF processing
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
import uuid  # New: Generate unique filenames
import threading  # New: Batch processing thread

# ===================== Basic Configuration =====================
# Initialize EasyOCR (Chinese Simplified + English)
reader = easyocr.Reader(['ch_sim', 'en'], gpu=False, verbose=False)

# Temporary directory (for saving screenshots)
TEMP_DIR = tempfile.mkdtemp(prefix="pdf_ocr_screenshot_")

# ===================== Utility Functions =====================
def format_date_text(raw_text):
    """
    Date formatting function: Extract first 4 digits as year, 6-7th as month, 9-10th as day, add English date format
    :param raw_text: Original recognized text
    :return: Formatted date string/original text (if format not matched)
    """
    try:
        # Clean text - keep only numbers
        clean_text = ''.join([c for c in raw_text if c.isdigit()])
        if len(clean_text) < 10:
            return raw_text
        
        # Extract year, month, day
        year = clean_text[:4]
        month = clean_text[5:7]  # 6th,7th digits (index 5,6)
        day = clean_text[8:10]   # 9th,10th digits (index 8,9)
        
        # Format date (English standard format: YYYY-MM-DD)
        formatted_date = f"{year}-{month}-{day}"
        return formatted_date
    except Exception as e:
        return raw_text

def cleanup_temp_files():
    """Clean up temporary files"""
    try:
        shutil.rmtree(TEMP_DIR)
    except:
        pass

# ===================== Main Application Class =====================
class PDFOCRApp:
    def __init__(self, root):
        self.root = root
        self.root.title("PDF Area OCR/Screenshot Batch Processing Tool (Date Formatting + Excel Version)")
        self.root.geometry("1400x900")
        
        # Register temp file cleanup on exit
        self.root.protocol("WM_DELETE_WINDOW", self._on_closing)
        
        # Core variable initialization
        self.pdf_folder = ""  # Selected PDF folder
        self.pdf_files = []   # List of all PDF files in the folder
        self.current_pdf_idx = 0  # Index of current PDF in list
        self.current_pdf = "" # Currently previewed PDF file
        self.page = None      # Current PDF page (fitz object)
        self.canvas_image = None  # Image displayed on Canvas
        self.scale = 1.0      # PDF rendering scale ratio
        self.selecting = False # Whether selecting new area
        self.select_rect = None # Selected rectangle object (Canvas)
        self.rect_start = (0, 0) # Selection start point
        self.last_event = None # Record last mouse release event
        
        # Template related (auto-save)
        self.template_ocr_areas = []  # OCR area template (inherited when switching PDF)
        self.ocr_areas = []           # OCR areas for current PDF
        
        # Area editing related (drag/resize)
        self.selected_area_idx = -1   # Index of selected area (-1 = not selected)
        self.dragging = False         # Whether dragging area
        self.resizing = False         # Whether resizing area
        self.drag_start = (0, 0)      # Drag start point
        self.resize_handle_size = 8   # Resize handle size
        
        # One-by-one processing variables
        self.pdf_ocr_results = []  # Final results list for all PDFs (text only)
        self.pdf_screenshots = []  # Screenshot paths for all PDFs (separate storage)
        self.current_ocr_results = {}  # OCR results for current PDF (editable)
        self.result_editors = {}  # Save result edit boxes for each area
        self.current_screenshots = {}  # Screenshot paths for current PDF (temporary)
        
        # New: Mode selection variables
        self.process_mode = tk.StringVar(value="manual")  # manual:Manual mode, auto:Auto mode
        self.batch_processing = False  # Whether batch processing is ongoing
        
        # Create UI interface
        self._create_ui()
        
        # Bind shortcuts (changed to F2 key)
        self._bind_shortcuts()
    
    def _on_closing(self):
        """Clean up temporary files when window closes"""
        # Wait for batch processing to complete
        if self.batch_processing:
            messagebox.showinfo("Tip", "Please wait for batch processing to complete before closing the program!")
            return
        cleanup_temp_files()
        self.root.destroy()
    
    def _bind_shortcuts(self):
        """Bind all shortcuts (F2 key to trigger)"""
        # Use bind_all to capture F2 globally (unaffected by focus)
        self.root.bind_all("<F2>", self._on_f2_press)
    
    def _on_f2_press(self, event):
        """F2 key press handler: Execute different operations based on mode"""
        # Prevent event bubbling to avoid conflicts
        event.widget.focus_set()
        
        if self.process_mode.get() == "manual":
            # Manual mode: Original logic
            if self.save_next_btn['state'] == tk.NORMAL:
                self._save_and_next()
            elif self.process_current_btn['state'] == tk.NORMAL:
                self._process_current_pdf()
        else:
            # Auto mode: Trigger batch processing
            if self.batch_process_btn['state'] == tk.NORMAL:
                self._start_batch_process()
    
    def _create_ui(self):
        # ========== Top Operation Bar ==========
        top_frame = ttk.Frame(self.root, padding="10")
        top_frame.pack(fill=tk.X)
        
        # New: Mode selection
        mode_frame = ttk.LabelFrame(top_frame, text="Processing Mode", padding="5")
        mode_frame.pack(side=tk.LEFT, padx=5)
        
        manual_radio = ttk.Radiobutton(
            mode_frame,
            text="Manual Mode (Review One by One)",
            variable=self.process_mode,
            value="manual",
            command=self._switch_process_mode
        )
        manual_radio.pack(side=tk.LEFT, padx=5)
        
        auto_radio = ttk.Radiobutton(
            mode_frame,
            text="Auto Mode (Batch Processing)",
            variable=self.process_mode,
            value="auto",
            command=self._switch_process_mode
        )
        auto_radio.pack(side=tk.LEFT, padx=5)
        
        # Select folder button
        ttk.Button(
            top_frame, text="Select PDF Folder", 
            command=self._select_pdf_folder
        ).pack(side=tk.LEFT, padx=5)
        
        # Manual mode buttons
        self.process_current_btn = ttk.Button(
            top_frame, text="Process Current PDF", 
            command=self._process_current_pdf,
            state=tk.DISABLED
        )
        self.process_current_btn.pack(side=tk.LEFT, padx=5)
        
        self.save_next_btn = ttk.Button(
            top_frame, text="Save & Next ", 
            command=self._save_and_next,
            state=tk.DISABLED
        )
        self.save_next_btn.pack(side=tk.LEFT, padx=5)
        
        # New: Auto mode button
        self.batch_process_btn = ttk.Button(
            top_frame, text="Batch Process All PDFs", 
            command=self._start_batch_process,
            state=tk.DISABLED
        )
        self.batch_process_btn.pack(side=tk.LEFT, padx=5)
        
        # New: Batch processing progress
        self.batch_progress_var = tk.StringVar(value="Not Started")
        self.batch_progress_label = ttk.Label(
            top_frame, 
            textvariable=self.batch_progress_var,
            foreground="blue"
        )
        self.batch_progress_label.pack(side=tk.LEFT, padx=10)
        
        # Current progress display
        self.progress_label = ttk.Label(top_frame, text="No PDF Loaded")
        self.progress_label.pack(side=tk.RIGHT, padx=5)
        
        # ========== Middle Preview and Settings Area ==========
        mid_frame = ttk.Frame(self.root, padding="10")
        mid_frame.pack(fill=tk.BOTH, expand=True)
        
        # PDF preview canvas (modified mouse event binding)
        self.canvas = tk.Canvas(mid_frame, bg="white", bd=1, relief=tk.SUNKEN)
        self.canvas.pack(side=tk.LEFT, fill=tk.BOTH, expand=True, padx=5)
        # Rebind mouse events (support area selection/drag/resize)
        self.canvas.bind("<ButtonPress-1>", self._on_canvas_click)
        self.canvas.bind("<B1-Motion>", self._on_canvas_drag)
        self.canvas.bind("<ButtonRelease-1>", self._on_canvas_release)
        
        # Area settings panel
        setting_frame = ttk.LabelFrame(mid_frame, text="Area Settings (Drag/Resize Added Areas)", padding="10")
        setting_frame.config(width=380)
        setting_frame.pack(side=tk.RIGHT, fill=tk.Y, padx=5)
        setting_frame.pack_propagate(False)
        
        # Area name input
        ttk.Label(setting_frame, text="Area Name:").pack(anchor=tk.W, pady=5)
        self.area_name = ttk.Entry(setting_frame)
        self.area_name.pack(fill=tk.X, pady=5)
        self.area_name.insert(0, "Area 1")
        
        # New: Processing type selection (OCR Recognition/Screenshot Save)
        ttk.Label(setting_frame, text="Processing Type:").pack(anchor=tk.W, pady=10)
        self.process_type_var = tk.StringVar(value="ocr")
        ocr_radio = ttk.Radiobutton(
            setting_frame,
            text="OCR Recognition",
            variable=self.process_type_var,
            value="ocr",
            command=self._update_process_options
        )
        ocr_radio.pack(anchor=tk.W, pady=2)
        screenshot_radio = ttk.Radiobutton(
            setting_frame,
            text="Screenshot Save",
            variable=self.process_type_var,
            value="screenshot",
            command=self._update_process_options
        )
        screenshot_radio.pack(anchor=tk.W, pady=2)
        
        # Date formatting checkbox (only enabled in OCR mode)
        self.date_format_var = tk.BooleanVar(value=False)
        self.date_check = ttk.Checkbutton(
            setting_frame, 
            text="Enable Date Formatting", 
            variable=self.date_format_var,
            command=self._show_date_preview
        )
        self.date_check.pack(anchor=tk.W, pady=10)
        
        # Date operation instructions
        ttk.Label(
            setting_frame, 
            text="Date Rule: First 4 digits=Year, 6-7th=Month, 9-10th=Day",
            font=("Arial", 9),
            foreground="gray"
        ).pack(anchor=tk.W, pady=2)
        
        # Date operation preview area (show formatting process)
        ttk.Label(setting_frame, text="Preview:").pack(anchor=tk.W, pady=5)
        self.preview_label = ttk.Label(
            setting_frame, 
            text="No Area Selected/No Preview Data",
            wraplength=350,
            font=("Arial", 9),
            foreground="blue"
        )
        self.preview_label.pack(anchor=tk.W, pady=2)
        
        # Add area button
        ttk.Button(
            setting_frame, text="Add Current Area", 
            command=self._add_ocr_area
        ).pack(fill=tk.X, pady=10)
        
        # Added areas list
        ttk.Label(setting_frame, text="Added Areas:").pack(anchor=tk.W, pady=5)
        self.area_listbox = tk.Listbox(setting_frame, height=6)
        self.area_listbox.pack(fill=tk.BOTH, expand=True, pady=5)
        
        # Delete selected area button
        ttk.Button(
            setting_frame, text="Delete Selected Area", 
            command=self._delete_selected_area
        ).pack(fill=tk.X, pady=5)
        
        # ========== OCR Result Editing Area ==========
        result_frame = ttk.LabelFrame(self.root, text="Result Editing (Editable in OCR Mode Only)", padding="10")
        result_frame.pack(fill=tk.X, padx=10, pady=5)
        
        # Result editing container (dynamically generated)
        self.result_container = ttk.Frame(result_frame)
        self.result_container.pack(fill=tk.X, pady=5)
        
        # ========== New: Status Bar (replace pop-ups) ==========
        status_frame = ttk.Frame(self.root, padding="5")
        status_frame.pack(fill=tk.X, side=tk.BOTTOM)
        
        # Status bar label (support different color hints)
        self.status_label = tk.Label(
            status_frame, 
            text="Ready - Select PDF Folder to Start | Shortcut: F2 to Trigger Process/Save | Supports OCR Recognition (with Date Formatting) and Screenshot Save | Supports Manual/Auto Processing Modes",
            anchor=tk.W,
            bd=1,
            relief=tk.SUNKEN,
            padx=10,
            pady=2
        )
        self.status_label.pack(fill=tk.X)
        
        # Initialize processing options state
        self._update_process_options()
        # Initialize mode switch
        self._switch_process_mode()
    
    def _switch_process_mode(self):
        """Switch processing mode and update UI state"""
        mode = self.process_mode.get()
        if mode == "manual":
            # Manual mode: Show manual buttons, hide batch button
            self.process_current_btn.config(state=tk.NORMAL if self.pdf_files else tk.DISABLED)
            self.save_next_btn.config(state=tk.DISABLED)
            self.batch_process_btn.config(state=tk.DISABLED)
            self.batch_progress_var.set("Manual Mode: Process and review one by one")
            self._show_status("Switched to Manual Mode: Process PDFs one by one and review OCR results", "info")
        else:
            # Auto mode: Hide manual buttons, show batch button
            self.process_current_btn.config(state=tk.DISABLED)
            self.save_next_btn.config(state=tk.DISABLED)
            self.batch_process_btn.config(state=tk.NORMAL if self.pdf_files and self.template_ocr_areas else tk.DISABLED)
            self.batch_progress_var.set("Auto Mode: Click Batch Process after setting up areas")
            self._show_status("Switched to Auto Mode: Set up area template first, then batch process all PDFs", "info")
    
    def _update_process_options(self):
        """Update option availability based on processing type"""
        process_type = self.process_type_var.get()
        if process_type == "ocr":
            self.date_check.config(state=tk.NORMAL)
            self.preview_label.config(text="OCR Mode: Date Formatting Disabled")
        else:
            self.date_check.config(state=tk.DISABLED)
            self.date_format_var.set(False)
            self.preview_label.config(text="Screenshot Mode: Save selected area image to Excel directly")
    
    def _show_status(self, message, type="info"):
        """
        Show status bar message (replace pop-up dialogs)
        :param message: Hint text
        :param type: Type (info/warning/error/success)
        """
        color_map = {
            "info": "black",      # Normal info - black
            "warning": "orange",  # Warning - orange
            "error": "red",       # Error - red
            "success": "green"    # Success - green
        }
        self.status_label.config(text=message, fg=color_map.get(type, "black"))
        # Refresh interface to ensure message displays immediately
        self.root.update_idletasks()
    
    def _show_date_preview(self):
        """Show date formatting preview (simulation)"""
        if self.process_type_var.get() != "ocr":
            return
        
        if not self.date_format_var.get():
            self.preview_label.config(text="OCR Mode: Date Formatting Disabled")
            return
        
        # Show example preview
        example_text = "20251209"  # Example original text
        preview_text = f"OCR Mode Example: {example_text} → {format_date_text(example_text)}"
        self.preview_label.config(text=preview_text)
    
    def _select_pdf_folder(self):
        """Select PDF folder and load first PDF for preview"""
        folder = filedialog.askdirectory(title="Select PDF Folder")
        if not folder:
            return
        
        self.pdf_folder = folder
        # Get all PDF files in the folder
        self.pdf_files = [
            f for f in os.listdir(folder) 
            if f.lower().endswith(".pdf")
        ]
        
        if not self.pdf_files:
            self._show_status("Warning: No PDF files found in the selected folder!", "warning")
            return
        
        # Reset state
        self.current_pdf_idx = 0
        self.pdf_ocr_results = []
        self.pdf_screenshots = []
        self.current_ocr_results = {}
        self.result_editors = {}
        self.current_screenshots = {}
        self.template_ocr_areas = []  # Initial template empty
        self.ocr_areas = []
        
        # Load first PDF
        self.current_pdf = os.path.join(folder, self.pdf_files[self.current_pdf_idx])
        self._render_pdf_preview(self.current_pdf)
        
        # Update progress display
        self._update_progress_label()
        
        # Update button state based on current mode
        self._switch_process_mode()
        
        # Show tip message in status bar
        tip_msg = f"Loaded Folder: {folder} | Found {len(self.pdf_files)} PDF files | Tips: 1. Area settings for first PDF saved as template automatically 2. Subsequent PDFs inherit template (drag/resize to modify) 3. Supports OCR (with date formatting) and screenshot modes | Shortcut: F2 to process/save | Current Mode: {self.process_mode.get()}"
        self._show_status(tip_msg, "info")
    
    def _update_progress_label(self):
        """Update progress label"""
        if self.pdf_files:
            self.progress_label.config(
                text=f"Progress: {self.current_pdf_idx + 1}/{len(self.pdf_files)} - Current: {self.pdf_files[self.current_pdf_idx]}"
            )
            self.root.title(f"PDF Area OCR/Screenshot Tool - {self.progress_label['text']}")
        else:
            self.progress_label.config(text="No PDF Loaded")
    
    def _refresh_area_listbox(self):
        """Refresh area listbox display"""
        self.area_listbox.delete(0, tk.END)
        for area in self.ocr_areas:
            x1, y1, x2, y2, area_name, process_type, is_date_format = area
            type_note = "[OCR]" if process_type == "ocr" else "[Screenshot]"
            date_note = "[Date Formatting]" if (process_type == "ocr" and is_date_format) else ""
            self.area_listbox.insert(
                tk.END, 
                f"{area_name} {type_note}{date_note} | ({int(x1)},{int(y1)})-({int(x2)},{int(y2)})"
            )
        # Update auto mode button state
        if self.process_mode.get() == "auto" and self.pdf_files:
            self.batch_process_btn.config(state=tk.NORMAL if self.ocr_areas else tk.DISABLED)
    
    def _render_pdf_preview(self, pdf_path):
        """Render first page of PDF to Canvas for preview, inherit template OCR areas"""
        # Inherit template OCR areas (no longer clear)
        if self.template_ocr_areas and not self.ocr_areas:
            self.ocr_areas = self.template_ocr_areas.copy()
        # Clear result editing area and current screenshots
        self._clear_result_editors()
        self.current_screenshots = {}
        
        # Reset selected state
        self.selected_area_idx = -1
        
        # Open PDF and get first page
        doc = fitz.open(pdf_path)
        self.page = doc[0]
        
        # Get page size and calculate scale ratio (adapt to Canvas)
        page_rect = self.page.rect
        canvas_width = self.canvas.winfo_width() - 20
        canvas_height = self.canvas.winfo_height() - 20
        
        # Calculate proportional scaling
        if canvas_width == 0 or canvas_height == 0:
            self.scale = 1.0
        else:
            scale_x = canvas_width / page_rect.width
            scale_y = canvas_height / page_rect.height
            self.scale = min(scale_x, scale_y)
        
        # Render PDF page as image (PNG)
        pix = self.page.get_pixmap(matrix=fitz.Matrix(self.scale, self.scale))
        img = Image.frombytes("RGB", [pix.width, pix.height], pix.samples)
        self.canvas_image = ImageTk.PhotoImage(img)
        
        # Display image on Canvas
        self.canvas.delete("all")
        self.canvas.create_image(
            10, 10, 
            anchor=tk.NW, 
            image=self.canvas_image
        )
        self.canvas.config(scrollregion=(0, 0, pix.width+20, pix.height+20))
        
        # Draw inherited OCR areas (include selected state and resize handles)
        self._draw_ocr_areas()
        # Refresh area listbox
        self._refresh_area_listbox()
    
    def _draw_ocr_areas(self):
        """Draw all saved OCR areas on Canvas (support selected state and resize handles)"""
        if not self.ocr_areas or not self.page:
            return
        
        # Clear old areas and handles first (keep background image)
        for idx in range(len(self.ocr_areas)):
            self.canvas.delete(f"area_{idx}")
            self.canvas.delete(f"resize_handle_{idx}")
            self.canvas.delete(f"area_text_{idx}")
        
        # Iterate all OCR areas, convert to Canvas coordinates and draw
        for idx, area in enumerate(self.ocr_areas):
            x1, y1, x2, y2, area_name, process_type, is_date_format = area
            # Convert to Canvas coordinates (PDF original → scaled + Canvas margin)
            cv_x1 = x1 * self.scale + 10
            cv_y1 = y1 * self.scale + 10
            cv_x2 = x2 * self.scale + 10
            cv_y2 = y2 * self.scale + 10
            
            # Selected area: red, unselected: blue; screenshot mode: green
            base_color = "green" if process_type == "screenshot" else "blue"
            color = "red" if idx == self.selected_area_idx else base_color
            width = 3 if idx == self.selected_area_idx else 2
            
            # Draw area box
            self.canvas.create_rectangle(
                cv_x1, cv_y1, cv_x2, cv_y2,
                outline=color, width=width, tags=f"area_{idx}"
            )
            # Show area name and type at top-left of selected area
            type_text = "📷" if process_type == "screenshot" else "🔍"
            self.canvas.create_text(
                cv_x1 + 5, cv_y1 - 10,
                text=f"{type_text} {area_name}",
                anchor=tk.NW,
                fill=color,
                font=("Arial", 9, "bold"),
                tags=f"area_text_{idx}"
            )
            
            # Draw resize handle (bottom-right) for selected area
            if idx == self.selected_area_idx:
                handle_size = self.resize_handle_size
                self.canvas.create_rectangle(
                    cv_x2 - handle_size, cv_y2 - handle_size,
                    cv_x2 + handle_size, cv_y2 + handle_size,
                    fill="red", outline="white", tags=f"resize_handle_{idx}"
                )
    
    def _on_canvas_click(self, event):
        """Canvas click event: Distinguish select new area, select existing area, click resize handle"""
        x, y = event.x, event.y
        self.last_event = event
        
        # First check if clicking resize handle
        self.resizing = False
        for idx, area in enumerate(self.ocr_areas):
            x1, y1, x2, y2, _, _, _ = area
            cv_x2 = x2 * self.scale + 10
            cv_y2 = y2 * self.scale + 10
            handle_size = self.resize_handle_size
            
            # Check if clicking bottom-right handle
            if (cv_x2 - handle_size <= x <= cv_x2 + handle_size and
                cv_y2 - handle_size <= y <= cv_y2 + handle_size):
                self.selected_area_idx = idx
                self.resizing = True
                self.drag_start = (x, y)
                self._draw_ocr_areas()
                return
        
        # Check if clicking existing area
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
        
        # No area/handle clicked, start selecting new area
        self.selected_area_idx = -1
        self.selecting = True
        self.rect_start = (event.x - 10, event.y - 10)
        self._draw_ocr_areas()  # Redraw to clear selected state
    
    def _on_canvas_drag(self, event):
        """Canvas drag event: Distinguish select new area, drag existing area, resize existing area (optimize drag smoothness)"""
        x, y = event.x, event.y
        
        # 1. Select new area
        if self.selecting and not self.dragging and not self.resizing:
            if self.select_rect:
                self.canvas.delete(self.select_rect)
            rx1, ry1 = self.rect_start
            self.select_rect = self.canvas.create_rectangle(
                rx1 + 10, ry1 + 10, x, y,
                outline="red", width=2, dash=(2, 2)
            )
            return
        
        # 2. Drag existing area (core optimization: no full PDF rerender, only update coordinates and redraw)
        if self.dragging and self.selected_area_idx >= 0:
            # Calculate drag offset
            dx = x - self.drag_start[0]
            dy = y - self.drag_start[1]
            
            # Update drag start point (accumulate offset)
            self.drag_start = (x, y)
            
            # Get current selected area coordinates
            area = self.ocr_areas[self.selected_area_idx]
            x1, y1, x2, y2, name, process_type, is_date = area
            
            # Convert offset to PDF original coordinates
            dx_pdf = dx / self.scale
            dy_pdf = dy / self.scale
            
            # Update area coordinates
            new_area = (
                x1 + dx_pdf, y1 + dy_pdf,
                x2 + dx_pdf, y2 + dy_pdf,
                name, process_type, is_date
            )
            self.ocr_areas[self.selected_area_idx] = new_area
            
            # Only redraw areas, no full PDF rerender (key optimization)
            self._draw_ocr_areas()
            # Update listbox in real-time
            self._refresh_area_listbox()
            return
        
        # 3. Resize existing area (core optimization: no full PDF rerender)
        if self.resizing and self.selected_area_idx >= 0:
            # Get current selected area coordinates
            area = self.ocr_areas[self.selected_area_idx]
            x1, y1, x2, y2, name, process_type, is_date = area
            
            # Convert mouse coordinates to PDF original coordinates
            new_x2 = (x - 10) / self.scale
            new_y2 = (y - 10) / self.scale
            
            # Ensure resized area is valid (minimum size limit)
            if new_x2 > x1 + 5 and new_y2 > y1 + 5:
                new_area = (x1, y1, new_x2, new_y2, name, process_type, is_date)
                self.ocr_areas[self.selected_area_idx] = new_area
                
                # Only redraw areas, no full PDF rerender (key optimization)
                self._draw_ocr_areas()
                # Update listbox in real-time
                self._refresh_area_listbox()
                self.drag_start = (x, y)
    
    def _on_canvas_release(self, event):
        """Canvas release event: End selection/drag/resize, update template"""
        self.selecting = False
        self.dragging = False
        self.resizing = False
        self.last_event = event  # Save mouse release event for area addition
        
        # After drag/resize, update template (ensure subsequent PDFs inherit latest areas)
        if self.selected_area_idx >= 0:
            self.template_ocr_areas = self.ocr_areas.copy()
            # Update auto mode button state
            if self.process_mode.get() == "auto" and self.pdf_files:
                self.batch_process_btn.config(state=tk.NORMAL)
        
        # Real-time preview after selection (only OCR + date formatting mode)
        if self.process_type_var.get() == "ocr" and self.date_format_var.get() and self.page and self.rect_start != (0, 0):
            try:
                x1, y1 = self.rect_start
                x2, y2 = event.x - 10, event.y - 10
                x1, x2 = sorted([x1, x2])
                y1, y2 = sorted([y1, y2])
                
                # Filter too small areas
                if abs(x2 - x1) < 5 or abs(y2 - y1) < 5:
                    self.preview_label.config(text="Selected area is too small for preview")
                    return
                
                # Convert to PDF original coordinates
                pdf_x1 = x1 / self.scale
                pdf_y1 = y1 / self.scale
                pdf_x2 = x2 / self.scale
                pdf_y2 = y2 / self.scale
                
                # Extract area image
                rect = fitz.Rect(pdf_x1, pdf_y1, pdf_x2, pdf_y2)
                pix = self.page.get_pixmap(matrix=fitz.Matrix(2, 2), clip=rect)
                img = cv2.cvtColor(
                    np.frombuffer(pix.samples, dtype=np.uint8).reshape(pix.height, pix.width, 3),
                    cv2.COLOR_RGB2BGR
                )
                
                # Recognize text
                gray = cv2.cvtColor(img, cv2.COLOR_BGR2GRAY)
                thresh = cv2.adaptiveThreshold(
                    gray, 255, cv2.ADAPTIVE_THRESH_GAUSSIAN_C,
                    cv2.THRESH_BINARY_INV, blockSize=15, C=2
                )
                kernel = np.ones((1, 1), np.uint8)
                thresh = cv2.morphologyEx(thresh, cv2.MORPH_OPEN, kernel)
                result = reader.readtext(thresh, detail=0, paragraph=True)
                raw_text = "".join(result).strip()
                
                # Show formatting preview
                if raw_text:
                    preview_text = f"Recognized: {raw_text} → Formatted: {format_date_text(raw_text)}"
                    self.preview_label.config(text=preview_text)
                else:
                    self.preview_label.config(text="No text recognized in selected area")
            except Exception as e:
                self.preview_label.config(text=f"Preview Failed: {str(e)}")
    
    def _add_ocr_area(self):
        """Add currently selected area to OCR list (save as template automatically)"""
        if not self.rect_start or not self.page or not self.last_event:
            self._show_status("Warning: Please select an area first!", "warning")
            return
        
        # Get selected coordinates (convert to PDF original coordinates)
        x1, y1 = self.rect_start
        x2, y2 = self.last_event.x - 10, self.last_event.y - 10
        
        # Ensure coordinate order (top-left → bottom-right)
        x1, x2 = sorted([x1, x2])
        y1, y2 = sorted([y1, y2])
        
        # Filter invalid areas (skip too small areas)
        if abs(x2 - x1) < 5 or abs(y2 - y1) < 5:
            self._show_status("Warning: Selected area is too small, please reselect!", "warning")
            return
        
        # Convert to PDF original size coordinates
        pdf_x1 = x1 / self.scale
        pdf_y1 = y1 / self.scale
        pdf_x2 = x2 / self.scale
        pdf_y2 = y2 / self.scale
        
        # Get area name, processing type and date formatting option
        area_name = self.area_name.get().strip()
        process_type = self.process_type_var.get()
        is_date_format = self.date_format_var.get() if process_type == "ocr" else False
        
        if not area_name:
            self._show_status("Warning: Area name cannot be empty!", "warning")
            return
        
        # Check for duplicate names
        for i, area in enumerate(self.ocr_areas):
            if area[4] == area_name:
                # Overwrite duplicate area directly (no confirmation dialog)
                self.ocr_areas.pop(i)
                self._show_status(f"Tip: Area name '{area_name}' already exists, automatically overwritten", "info")
                break
        
        # Add to area list
        area_info = (pdf_x1, pdf_y1, pdf_x2, pdf_y2, area_name, process_type, is_date_format)
        self.ocr_areas.append(area_info)
        
        # Auto-save as template
        self.template_ocr_areas = self.ocr_areas.copy()
        
        # Refresh listbox and Canvas
        self._refresh_area_listbox()
        self._draw_ocr_areas()
        
        # Clear temporary selection box
        if self.select_rect:
            self.canvas.delete(self.select_rect)
            self.select_rect = None
        
        # Update auto mode button state
        if self.process_mode.get() == "auto" and self.pdf_files:
            self.batch_process_btn.config(state=tk.NORMAL)
        
        # Show success message
        type_note = "[OCR]" if process_type == "ocr" else "[Screenshot]"
        date_note = "[Date Formatting]" if is_date_format else ""
        self._show_status(f"Success: Added area: {area_name} {type_note}{date_note} | Template saved automatically", "success")
    
    def _delete_selected_area(self):
        """Delete selected area (update template automatically)"""
        selected_idx = self.area_listbox.curselection()
        if not selected_idx:
            self._show_status("Warning: Please select an area to delete first!", "warning")
            return
        
        idx = selected_idx[0]
        # Get name of area to delete (for cleaning edit box later)
        del_area_name = self.ocr_areas[idx][4]
        
        # Delete list item and area data
        self.area_listbox.delete(idx)
        del self.ocr_areas[idx]
        
        # Auto-update template
        self.template_ocr_areas = self.ocr_areas.copy()
        
        # Reset selected state
        self.selected_area_idx = -1
        
        # Only redraw areas, no full PDF rerender
        self._draw_ocr_areas()
        
        # Clear corresponding result edit box and screenshot
        if del_area_name in self.result_editors:
            del self.result_editors[del_area_name]
        if del_area_name in self.current_screenshots:
            del self.current_screenshots[del_area_name]
        self._clear_result_editors()
        
        # Update auto mode button state
        if self.process_mode.get() == "auto" and self.pdf_files:
            self.batch_process_btn.config(state=tk.NORMAL if self.ocr_areas else tk.DISABLED)
        
        self._show_status(f"Success: Deleted area: {del_area_name} | Template updated automatically", "success")
    
    def _clear_result_editors(self):
        """Clear result editing area"""
        for widget in self.result_container.winfo_children():
            widget.destroy()
        self.result_editors = {}
        self.current_ocr_results = {}
    
    def _ocr_single_area(self, img, is_date_format):
        """
        Perform OCR recognition on single area image
        :param img: Area image
        :param is_date_format: Whether to enable date formatting
        :return: Recognized result (formatted/original)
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
            
            # Date formatting processing
            if is_date_format and raw_text:
                return format_date_text(raw_text)
            else:
                return raw_text if raw_text else "None"
        except Exception as e:
            return f"Recognition Failed: {str(e)}"
    
    def _capture_screenshot(self, img, area_name, pdf_idx):
        """
        Capture area screenshot and save to temporary file (fixed: use unique filename to avoid special characters)
        :param img: Area image
        :param area_name: Area name
        :param pdf_idx: PDF index
        :return: Screenshot file path
        """
        try:
            # Generate unique temporary filename (avoid special characters)
            unique_id = str(uuid.uuid4())[:8]
            temp_filename = f"screenshot_{pdf_idx}_{area_name}_{unique_id}.png"
            # Clean illegal characters in filename
            temp_filename = temp_filename.replace('/', '_').replace('\\', '_').replace(':', '_').replace('*', '_').replace('?', '_').replace('"', '_').replace('<', '_').replace('>', '_').replace('|', '_')
            temp_path = os.path.join(TEMP_DIR, temp_filename)
            
            # Convert to PIL Image first (fix OpenCV BGR/RGB issue)
            img_rgb = cv2.cvtColor(img, cv2.COLOR_BGR2RGB)
            pil_img = Image.fromarray(img_rgb)
            pil_img.save(temp_path, format='PNG')
            
            return temp_path
        except Exception as e:
            self._show_status(f"Screenshot Save Failed: {area_name} - {str(e)}", "error")
            return ""
    
    def _process_current_pdf(self):
        """Process all areas of current PDF (OCR recognition or screenshot save)"""
        if not self.ocr_areas:
            self._show_status("Warning: Please add at least one area first!", "warning")
            return
        
        # Clear previous results
        self._clear_result_editors()
        self.current_ocr_results = {"Filename": self.pdf_files[self.current_pdf_idx]}
        self.current_screenshots = {}
        
        # Show processing hint
        self._show_status("Processing: Handling current PDF, please wait...", "info")
        self.root.update()
        
        try:
            doc = fitz.open(self.current_pdf)
            page = doc[0]
            
            # Iterate all areas
            for area in self.ocr_areas:
                x1, y1, x2, y2, area_name, process_type, is_date_format = area
                # Extract area image
                rect = fitz.Rect(x1, y1, x2, y2)
                pix = page.get_pixmap(
                    matrix=fitz.Matrix(2, 2),  # Scale up 2x for better recognition/screenshot quality
                    clip=rect
                )
                # Convert to OpenCV format
                img = cv2.cvtColor(
                    np.frombuffer(pix.samples, dtype=np.uint8).reshape(pix.height, pix.width, 3),
                    cv2.COLOR_RGB2BGR
                )
                
                if process_type == "ocr":
                    # OCR recognition
                    ocr_result = self._ocr_single_area(img, is_date_format)
                    self.current_ocr_results[area_name] = ocr_result
                    
                    # Generate result edit box
                    self._create_result_editor(area_name, ocr_result)
                else:
                    # Screenshot save
                    screenshot_path = self._capture_screenshot(img, area_name, self.current_pdf_idx)
                    if screenshot_path:
                        self.current_screenshots[area_name] = screenshot_path
                        self.current_ocr_results[area_name] = ""  # Mark screenshot column
                        
                        # Show screenshot path (on interface)
                        self._create_screenshot_label(area_name, screenshot_path)
            
            doc.close()
            # Enable save & next button
            self.save_next_btn.config(state=tk.NORMAL)
            # Show completion message
            ocr_count = sum(1 for a in self.ocr_areas if a[5] == "ocr")
            screenshot_count = len(self.ocr_areas) - ocr_count
            self._show_status(f"Success: Current PDF processed! OCR Areas: {ocr_count}, Screenshot Areas: {screenshot_count} | OCR results editable, screenshots saved to temp directory", "success")
        
        except Exception as e:
            self._show_status(f"Error: Failed to process current PDF: {str(e)}", "error")
    
    def _create_result_editor(self, area_name, initial_text):
        """Create result editor for single area (OCR mode)"""
        # Create row container
        row_frame = ttk.Frame(self.result_container)
        row_frame.pack(fill=tk.X, pady=2)
        
        # Area name label
        ttk.Label(row_frame, text=f"{area_name} (OCR):", width=15, anchor=tk.W).pack(side=tk.LEFT)
        
        # Result edit box
        editor = ttk.Entry(row_frame, font=("Arial", 10))
        editor.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=5)
        editor.insert(0, initial_text)
        
        # Save edit box reference
        self.result_editors[area_name] = editor
    
    def _create_screenshot_label(self, area_name, screenshot_path):
        """Create screenshot hint label (screenshot mode)"""
        # Create row container
        row_frame = ttk.Frame(self.result_container)
        row_frame.pack(fill=tk.X, pady=2)
        
        # Area name label
        ttk.Label(row_frame, text=f"{area_name} (Screenshot):", width=15, anchor=tk.W).pack(side=tk.LEFT)
        
        # Screenshot path label (auto-wrap)
        ttk.Label(
            row_frame, 
            text=screenshot_path, 
            foreground="green",
            font=("Arial", 10),
            wraplength=600  # Set auto-wrap width
        ).pack(side=tk.LEFT, padx=5)
    
    def _save_to_excel(self):
        """Save results to Excel file (fixed: insert images correctly and adapt size)"""
        excel_path = os.path.join(self.pdf_folder, "PDF_Processing_Results.xlsx")
        
        # Create workbook
        wb = Workbook()
        ws = wb.active
        ws.title = "PDF Processing Results"
        
        # Step 1: Write text results
        df = pd.DataFrame(self.pdf_ocr_results)
        for r in dataframe_to_rows(df, index=False, header=True):
            ws.append(r)
        
        # Step 2: Insert screenshots to corresponding cells (core fix)
        # Get column name to index mapping first
        col_mapping = {col: idx+1 for idx, col in enumerate(df.columns)}
        
        # Iterate each row (start from row 2, skip header)
        for row_idx, screenshots in enumerate(self.pdf_screenshots, start=2):
            # Iterate all screenshots of current row
            for area_name, path in screenshots.items():
                if area_name in col_mapping and os.path.exists(path):
                    col_idx = col_mapping[area_name]
                    cell_address = f"{get_column_letter(col_idx)}{row_idx}"
                    
                    try:
                        # Open image with PIL to avoid OpenPyXL path issues
                        pil_img = Image.open(path)
                        # Resize image (max width 150px, proportional scaling)
                        max_width = 150
                        max_height = 200
                        width, height = pil_img.size
                        
                        # Proportional scaling
                        if width > max_width:
                            ratio = max_width / width
                            height = int(height * ratio)
                            width = max_width
                        if height > max_height:
                            ratio = max_height / height
                            width = int(width * ratio)
                            height = max_height
                        
                        # Create OpenPyXL image object
                        img = XLImage(path)
                        img.width = width
                        img.height = height
                        
                        # Insert image to cell (anchor to cell)
                        ws.add_image(img, cell_address)
                        
                        # Fix: Set row height and column width correctly (unit conversion)
                        # Column width: character unit (1 char ≈ 8.38 pixels)
                        ws.column_dimensions[get_column_letter(col_idx)].width = max(width / 8, 15)
                        # Row height: points (1 point ≈ 1.333 pixels)
                        current_row_height = ws.row_dimensions[row_idx].height or 20
                        new_row_height = height * 0.75 + 10  # 0.75 = pixel to point conversion factor
                        if new_row_height > current_row_height:
                            ws.row_dimensions[row_idx].height = new_row_height
                            
                    except Exception as e:
                        self._show_status(f"Failed to insert screenshot: {area_name} - {str(e)}", "warning")
        
        # Save Excel file
        wb.save(excel_path)
        return excel_path
    
    def _save_and_next(self):
        """Save current PDF results and switch to next PDF - Core fix: Separate text and screenshot storage"""
        # Collect manually modified results (OCR areas only)
        for area_name, editor in self.result_editors.items():
            self.current_ocr_results[area_name] = editor.get().strip()
        
        # 1. Save text results to pdf_ocr_results
        self.pdf_ocr_results.append(self.current_ocr_results)
        # 2. Save screenshot paths to pdf_screenshots (one-to-one mapping)
        self.pdf_screenshots.append(self.current_screenshots)
        
        # Save to Excel (real-time write to avoid data loss)
        excel_path = self._save_to_excel()
        
        # Check if there is next PDF
        if self.current_pdf_idx + 1 < len(self.pdf_files):
            # Switch to next PDF
            self.current_pdf_idx += 1
            self.current_pdf = os.path.join(self.pdf_folder, self.pdf_files[self.current_pdf_idx])
            # Render new PDF (inherit template automatically)
            self._render_pdf_preview(self.current_pdf)
            self._update_progress_label()
            
            # Reset button state
            self.save_next_btn.config(state=tk.DISABLED)
            # Show switch success message
            self._show_status(f"Success: Current PDF results saved to Excel! Switched to: {self.pdf_files[self.current_pdf_idx]} | Area template inherited automatically", "success")
        else:
            # All PDFs processed
            # Note: Do not clean temp files after processing to ensure Excel images display correctly
            self._show_status(f"Success: All PDFs processed! Total: {len(self.pdf_files)} files | Results saved to: {excel_path} | Tip: Temporary screenshot files will be cleaned up when program closes", "success")
            self.process_current_btn.config(state=tk.DISABLED)
            self.save_next_btn.config(state=tk.DISABLED)
    
    # ===================== New: Auto Batch Processing Function =====================
    def _start_batch_process(self):
        """Start batch processing (execute in new thread to avoid UI freeze)"""
        if not self.pdf_files:
            self._show_status("Warning: No PDF files loaded!", "warning")
            return
        
        if not self.template_ocr_areas:
            self._show_status("Warning: Please set up OCR/screenshot areas for the first PDF first!", "warning")
            return
        
        if self.batch_processing:
            self._show_status("Warning: Batch processing is already ongoing, please wait!", "warning")
            return
        
        # Confirm batch processing
        confirm = messagebox.askyesno(
            "Confirm Batch Processing",
            f"About to batch process {len(self.pdf_files)} PDF files using the current area template.\nContinue?"
        )
        if not confirm:
            return
        
        # Reset results list
        self.pdf_ocr_results = []
        self.pdf_screenshots = []
        
        # Start new thread for batch processing
        self.batch_processing = True
        self.batch_process_btn.config(state=tk.DISABLED)
        self._show_status("Batch Processing Started: Handling all PDF files, please wait...", "info")
        
        batch_thread = threading.Thread(target=self._batch_process_all_pdfs)
        batch_thread.daemon = True
        batch_thread.start()
    
    def _batch_process_all_pdfs(self):
        """Batch process all PDF files (execute in background thread)"""
        total_files = len(self.pdf_files)
        
        try:
            for idx, pdf_file in enumerate(self.pdf_files):
                # Update progress
                progress_msg = f"Processing: {idx+1}/{total_files} - {pdf_file}"
                self.batch_progress_var.set(progress_msg)
                self._show_status(progress_msg, "info")
                
                # Process single PDF
                pdf_path = os.path.join(self.pdf_folder, pdf_file)
                pdf_result = {"Filename": pdf_file}
                pdf_screenshots = {}
                
                doc = fitz.open(pdf_path)
                page = doc[0]
                
                # Process with template areas
                for area in self.template_ocr_areas:
                    x1, y1, x2, y2, area_name, process_type, is_date_format = area
                    # Extract area image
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
                        # OCR recognition
                        ocr_result = self._ocr_single_area(img, is_date_format)
                        pdf_result[area_name] = ocr_result
                    else:
                        # Screenshot save
                        screenshot_path = self._capture_screenshot(img, area_name, idx)
                        if screenshot_path:
                            pdf_screenshots[area_name] = screenshot_path
                            pdf_result[area_name] = ""
                
                doc.close()
                
                # Save results
                self.pdf_ocr_results.append(pdf_result)
                self.pdf_screenshots.append(pdf_screenshots)
                
                # Save Excel every 10 files to avoid data loss
                if (idx + 1) % 10 == 0:
                    self.root.after(0, lambda: self._save_to_excel())
            
            # All processed, save final Excel
            excel_path = self._save_to_excel()
            
            # Update UI state
            self.root.after(0, lambda: self._batch_process_complete(excel_path, total_files))
        
        except Exception as e:
            error_msg = f"Batch Processing Failed: {str(e)}"
            self.root.after(0, lambda: self._show_status(error_msg, "error"))
            self.root.after(0, lambda: self.batch_progress_var.set(f"Processing Failed: {str(e)}"))
            self.batch_processing = False
            self.root.after(0, lambda: self.batch_process_btn.config(state=tk.NORMAL))
    
    def _batch_process_complete(self, excel_path, total_files):
        """UI update after batch processing completes"""
        self.batch_processing = False
        self.batch_progress_var.set(f"Processing Completed: Total {total_files} files")
        self.batch_process_btn.config(state=tk.NORMAL)
        self._show_status(f"Success: Batch Processing Completed! Total: {total_files} PDF files | Results saved to: {excel_path} | Tip: Temporary screenshot files will be cleaned up when program closes", "success")
        messagebox.showinfo("Batch Processing Completed", f"Successfully processed {total_files} PDF files!\nResult file: {excel_path}")

# ===================== Run Program =====================
if __name__ == "__main__":
    # Check dependent libraries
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
        # Keep this final pop-up as it's critical dependency hint before startup
        messagebox.showerror(
            "Missing Dependencies", 
            f"Missing required libraries: {', '.join(missing_libs)}\nPlease install with the following command:\n"
            f"pip install {' '.join(missing_libs)} pandas opencv-python pillow"
        )
    else:
        root = tk.Tk()
        app = PDFOCRApp(root)
        root.mainloop()