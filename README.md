# PDF Region OCR & Screenshot Batch Processing Tool
A Python-based desktop tool for extracting text (OCR) or capturing screenshots from specific regions of PDF files, featuring manual review, fully automated batch processing, and intelligent Excel export with a user-friendly GUI.

## Table of Contents
- [Introduction](#introduction)
- [Key Features](#key-features)
- [Environment Requirements](#environment-requirements)
- [Installation](#installation)
- [Usage Guide](#usage-guide)
- [Code Structure](#code-structure)
- [Notes](#notes)
- [License](#license)

## Introduction
In daily office work and development, we often need to extract text from **specific regions** of a large number of PDF files (e.g., dates/amounts on invoices, key indicators on reports) or capture screenshots of target regions and summarize them in Excel. Manual processing is inefficient, while general PDF OCR tools lack precise region positioning.

This tool solves the above pain points by integrating PyMuPDF (PDF processing), EasyOCR (text recognition), OpenPyXL (Excel export), and Tkinter (GUI). It supports both manual review and fully automated batch processing, with practical features like region drag-and-resize and one-click Excel export.

**Main Interface Preview**  
![Main Window](screenshots/main_window.png)

## Key Features
### 1. Core Processing Capabilities
| Feature | Detailed Description |
|---------|---------------------|
| Precise Region OCR Recognition | Select any PDF region for Chinese/English text extraction; integrated OpenCV image preprocessing (grayscale, adaptive thresholding, morphological operations) to enhance recognition accuracy. |
| Region Screenshot Capture | Save selected regions as images; automatically handle path/filename conflicts (UUID for unique names) and remove illegal characters to avoid save failures. |
| Custom Date Formatting | Automatically format recognized date text (e.g., `20251209` → `2025年12月09日`); users can customize formatting rules with real-time preview. |

### 2. Interactive Experience
#### Visual Region Management
- Selected regions are displayed on the PDF preview with color coding: OCR=blue, Screenshot=green, Selected=red.
- Support **drag-and-drop** (via edge handles) and **resizing** (via bottom-right handle) for intuitive operation.  
![Main Window](screenshots/main_window1.png)

#### Region Template Inheritance
- Regions set for the first PDF are automatically saved as a template and inherited by subsequent PDFs (no need to reselect regions).
- Templates update in real-time when regions are modified; inherited regions also support drag-and-resize.  
![Main Window](screenshots/main_window2.png)

#### Manual Mode - OCR Result Review & Editing
- After processing a PDF, OCR results are displayed in editable input boxes (supports manual correction of recognition errors).
- Edited results take effect in real-time; click "Save & Next" to write results to Excel and switch to the next PDF automatically.  
![Main Window](screenshots/main_window3.png)

#### Fully Auto Mode - One-Click Batch Processing
- Switch to auto mode, then click "Batch Process All PDFs" to run background processing (multi-threaded to avoid UI freezing).
- Real-time progress display (current/total files + filename); auto-saves Excel every 10 files to prevent data loss.
![Main Window](screenshots/main_window4.png)
![Main Window](screenshots/main_window5.png)
![Main Window](screenshots/main_window6.png)

### 3. Result Export - Excel Integration (Text + Screenshots)
- OCR text (original/edited) and screenshots are integrated into a single Excel file.
- Screenshots are automatically inserted into corresponding cells with adaptive resizing (max width 150px, proportional scaling).
- Auto-adjusts Excel column widths and row heights to fit content; clear labeling for screenshot cells.
- Result file is saved in the PDF folder (named `PDF处理结果.xlsx`); temporary screenshot files are cleaned up only when the program closes (ensures image availability in Excel).  
![Main Window](screenshots/main_window7.png)

### 4. Additional Practical Features
- **Global Shortcut**: F2 key triggers core operations (process current PDF/save & next in manual mode; batch processing in auto mode).
- **Real-Time Status Bar**: Color-coded hints (info=black, warning=orange, error=red, success=green) replace traditional pop-ups.
- **Duplicate Region Handling**: Automatically overwrites duplicate region names without manual deletion.

## Environment Requirements
- Python 3.7+
- Dependencies: PyMuPDF, EasyOCR, OpenPyXL, pandas, OpenCV-Python, Pillow, numpy, Tkinter (usually included with Python)

## Installation
1. Clone or download this repository.
2. Install dependencies via pip (recommended in a virtual environment):
```bash
# Core dependencies
pip install pymupdf easyocr openpyxl
# Auxiliary dependencies (data processing/image/GUI)
pip install pandas opencv-python pillow numpy
```
> Note: For Ubuntu users, install Tkinter if missing: `sudo apt-get install python3-tk`

## Usage Guide
### Step 1: Launch the Tool
Run the main script:
```bash
python pdf_ocr_tool.py
```
If dependencies are installed correctly, the GUI will open with a status bar showing "Ready - Select PDF folder to start".

### Step 2: Select PDF Folder
Click "Select PDF Folder" to choose the directory containing your PDF files. The tool will load all PDF files (`.pdf` suffix only) and preview the first PDF.  
![Main Window](screenshots/main_window8.png)

### Step 3: Configure Processing Regions (Core)
1. Drag the mouse on the PDF preview canvas to select a target region.
2. In the right "Region Settings" panel:
   - Enter a "Region Name" (e.g., "Invoice Date", "Amount").
   - Select "Processing Type" (OCR Recognition / Screenshot Save).
   - For OCR, check "Date Formatting" to enable auto-formatting (real-time preview available).
3. Click "Add Current Region" to save the region (displayed on the canvas and in the region list).
4. Adjust regions: Click a region (turns red) to drag or resize via the bottom-right handle.  
![Main Window](screenshots/main_window9.png)

### Step 4: Select Processing Mode
#### Mode A: Manual Mode (Review One by One)
1. Click "Process Current PDF" to recognize all regions (edit OCR results directly if needed).
2. Click "Save & Next" to write results to Excel and switch to the next PDF.
3. Repeat until all PDFs are processed.

#### Mode B: Auto Mode (Batch Processing)
1. Ensure regions are configured for the first PDF (template saved).
2. Switch to "Fully Auto Mode (Batch Processing)" and click "Batch Process All PDFs".
3. Confirm to start batch processing (progress displayed in the top bar).
4. After completion, open `PDF处理结果.xlsx` in the PDF folder to view results.

### Step 5: View Results
- OCR text is displayed directly in Excel cells.
- Screenshots are embedded in corresponding cells with adaptive sizing.
- Results are organized by rows (each row = one PDF) and columns (each column = one region).

## Code Structure
```
├── Core Configuration: Initialize EasyOCR, temporary directory
├── Utility Functions: Date formatting, temporary file cleanup
├── Main App Class (PDFOCRApp):
│   ├── UI Construction: Tkinter interface layout (top toolbar, preview area, settings panel, result editor, status bar)
│   ├── PDF Preview: PyMuPDF-based PDF rendering and scaling
│   ├── Region Management: Mouse event handling (select/drag/resize)
│   ├── OCR/Screenshot: EasyOCR + OpenCV processing logic
│   ├── Excel Export: OpenPyXL-based result writing and image embedding
│   ├── Batch Processing: Multi-threaded PDF processing (avoids UI freezing)
└── Program Entry: Dependency check and app launch
```
![Main Window](screenshots/main_window10.png)
![Main Window](screenshots/main_window11.png)

## Notes
1. **OCR Accuracy**: For low-quality PDFs, adjust preprocessing parameters (e.g., threshold, kernel size) in the `_ocr_single_area` function to improve recognition accuracy.
2. **Multi-Page Support**: The tool processes only the first page of each PDF by default. Modify `_render_pdf_preview` and processing functions to support multi-page PDFs.
3. **Temporary Files**: Do not manually delete temporary files during batch processing (may break Excel image links). Temporary files are automatically cleaned up when the program closes.
4. **Filename Safety**: The tool automatically removes illegal characters (/, \, :, *, etc.) from screenshot filenames to avoid save failures.

## License
This project is licensed under the MIT License - see the LICENSE file for details.

---
