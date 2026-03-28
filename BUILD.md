# FileJoinerToPDF — Build & Usage Guide

## Prerequisites

| Requirement | Notes |
|---|---|
| Python 3.11+ | Tested with 3.11/3.12 |
| Microsoft Office | Word, PowerPoint, and Excel must be installed for conversion |
| `pip` packages | See below |

## Install dependencies

```bash
pip install -r requirements.txt
```

---

## Running the script directly

```bash
# Merge all supported files in a folder
python main.py -d "C:\Reports" -o combined.pdf

# Merge only PowerPoint files
python main.py -d "C:\Slides" -o slides.pdf -t powerpoint

# Merge Word and PDF files only
python main.py -d "C:\Docs" -o docs.pdf -t word pdf

# Merge Excel and Word files
python main.py -d "C:\Data" -o report.pdf -t excel word
```

### Parameters

| Flag | Long form | Required | Description |
|------|-----------|----------|-------------|
| `-d` | `--directory` | Yes | Source folder to scan |
| `-o` | `--output` | Yes | Output PDF filename or full path |
| `-t` | `--types` | No | One or more of: `word` `powerpoint` `excel` `pdf` — defaults to all |

---

## Building the EXE

```bash
pyinstaller --onefile --name FileJoinerToPDF main.py
```

The compiled executable will appear at:

```
dist\FileJoinerToPDF.exe
```

Usage after compiling:

```bash
FileJoinerToPDF.exe -d "C:\Reports" -o combined.pdf
FileJoinerToPDF.exe -d "C:\Slides" -o slides.pdf -t powerpoint
```

> **Note:** The target machine still requires Microsoft Office installed.  
> `pywin32` COM automation drives Word/PowerPoint/Excel directly to export PDFs,
> so no additional converters are needed.

---

## Supported file types

| Type flag | Extensions |
|-----------|------------|
| `word` | `.doc` `.docx` |
| `powerpoint` | `.ppt` `.pptx` |
| `excel` | `.xls` `.xlsx` |
| `pdf` | `.pdf` |

Files are joined in **alphabetical order** by filename within the directory.
