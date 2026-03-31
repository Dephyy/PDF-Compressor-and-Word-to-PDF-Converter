# PDF Compressor and Word to PDF App

A Windows desktop app that helps you:

- **Compress PDFs** by recompressing embedded images using quality presets (with an optional size estimate).
- **Convert Word documents to PDF** via Microsoft Word (COM automation).

This project is designed for **local/offline use**: files are processed on your machine and are not uploaded by the app.

## Overview

The repository contains two desktop UIs that share the same core PDF-compression logic:

- **PySide6 (recommended UI)**: `desktop_app.py` (modern Qt-based interface)
- **Tkinter UI**: `main.py` (Tkinter + optional drag-and-drop via `tkinterdnd2`)

Both provide a PDF compression workflow. The Word → PDF feature requires **Microsoft Word installed**.

## How it works (high level)

### PDF compression

1. **Open the input PDF** with PyMuPDF (`fitz`).
2. **Walk each page’s embedded images** and recompress them as **JPEG** at the selected quality preset.
   - Images with transparency are **flattened onto white** before JPEG encoding to avoid black backgrounds.
   - Non-RGB images (e.g., CMYK) are converted to RGB before JPEG encoding.
3. **Save the optimized PDF** with cleanup/compression options enabled (garbage collection, deflate, clean).
4. **Write the output PDF** to the selected folder using a configurable filename suffix (default: `_compressed`).

### Size estimate

The estimate feature performs an **in-memory compression pass** for the currently selected quality preset and totals the resulting sizes. It does not write files during estimation.

### Word → PDF conversion

Word conversion uses **Microsoft Word COM automation** (`pywin32`):

1. Launch Word in the background.
2. Open each `.doc`/`.docx`.
3. Export as PDF (`ExportAsFixedFormat` with PDF export format).
4. Save outputs to the selected folder using a configurable filename suffix (default: `_converted`).

If Word is not installed (or COM components are missing), the Word tab will show an error.

## Requirements

- **Windows 10/11**
- **Python 3.10+** (recommended)
- Python packages in `requirements.txt`
- For **Word → PDF**:
  - **Microsoft Word installed**
  - `pywin32` installed (included in `requirements.txt`)

## Run from source

Create and activate a virtual environment, then install dependencies:

```bash
python -m venv .venv
.venv\Scripts\activate
pip install -r requirements.txt
```

Run the app:

- **PySide6 UI (recommended)**:

```bash
python desktop_app.py
```

- **Tkinter UI**:

```bash
python main.py
```

## Build a standalone EXE (PyInstaller)

This repo includes a PyInstaller spec file: `PDF Compressor.spec` (it targets `desktop_app.py`).

Install PyInstaller:

```bash
pip install pyinstaller
```

Build:

```bash
pyinstaller "PDF Compressor.spec"
```

The output EXE is typically created under `dist\PDF Compressor.exe`.

## Build the Windows installer (Inno Setup)

The installer script is `installer.iss` and expects a PyInstaller-built EXE at:

- `dist\PDF Compressor.exe`

To build the installer:

1. Install **Inno Setup**.
2. Compile:

```bash
ISCC.exe installer.iss
```

The installer output filename is configured as `PDF_Compressor_Installer`.

## Privacy notes

- **Local-only processing**: PDFs and Word documents are processed on your device.
- **No network requirement**: compression and conversion work offline (Word conversion still requires Word installed).

