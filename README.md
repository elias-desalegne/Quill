# Quill

A clean, modern desktop app for turning Markdown notes into polished Microsoft Word (`.docx`) reports.

## Features
- **Markdown to Word**: Converts `.md`, `.markdown`, and `.txt` files into structured `.docx` documents.
- **Native Equations & Tables**: Preserves LaTeX math (`$...$`, `$$...$$`) as native Word equations (`oMath`) and formats pipe tables cleanly.
- **Cover Page Support**: Optionally insert a full-bleed A4 cover image (`.png` / `.jpg`).
- **Custom Word Templates**: Apply your own `.docx` / `.dotx` template for heading styles, typography, and margins.
- **Document Inspector & Styling**: Preview estimated page count, word count, readability, and customize report styling rules.
- **Dark & Light Modes**: Modern PyQt6 interface with instant theme switching.

## Running from Source
```powershell
pip install -r requirements.txt
python report_formatter.py
```

## Building the Executable
```powershell
pyinstaller --noconfirm ReportFormatter.spec
```
