"""
FileJoinerToPDF
---------------
Converts Word, PowerPoint, Excel, and existing PDF files from a directory
into one unified PDF output. Files are joined in alphabetical/directory order.

Requirements:
    - Microsoft Office installed (Word, PowerPoint, Excel)
    - Python packages: pypdf, pywin32

Build to EXE:
    pyinstaller --onefile main.py
"""

import argparse
import os
import shutil
import sys
import tempfile
from pathlib import Path

# ---------------------------------------------------------------------------
# File type configuration
# ---------------------------------------------------------------------------

FILE_TYPE_MAP: dict[str, list[str]] = {
    "word":        [".doc", ".docx"],
    "powerpoint":  [".ppt", ".pptx"],
    "excel":       [".xls", ".xlsx"],
    "pdf":         [".pdf"],
}

ALL_EXTENSIONS: list[str] = [
    ext for exts in FILE_TYPE_MAP.values() for ext in exts
]


# ---------------------------------------------------------------------------
# File discovery
# ---------------------------------------------------------------------------

def get_extensions_for_types(types: list[str] | None) -> list[str]:
    """Return the file extensions that correspond to the requested type names."""
    if not types:
        return ALL_EXTENSIONS
    extensions: list[str] = []
    for t in types:
        key = t.lower()
        if key in FILE_TYPE_MAP:
            extensions.extend(FILE_TYPE_MAP[key])
        else:
            print(f"[warn] Unknown type '{t}' — ignored.")
    return extensions


def collect_files(directory: str, extensions: list[str]) -> list[Path]:
    """
    Return all matching files from *directory* sorted alphabetically by name.
    Sub-directories are not traversed.
    """
    dir_path = Path(directory).resolve()
    if not dir_path.is_dir():
        raise ValueError(f"Directory not found: {directory}")

    return sorted(
        (p for p in dir_path.iterdir()
         if p.is_file() and p.suffix.lower() in extensions),
        key=lambda p: p.name.lower(),
    )


# ---------------------------------------------------------------------------
# Office → PDF conversion (requires Microsoft Office via COM)
# ---------------------------------------------------------------------------

def _resolve(path: Path) -> str:
    """Return an absolute Windows path string safe for COM calls."""
    return str(path.resolve())


def convert_word_to_pdf(src: Path, dest: Path) -> None:
    """Convert a .doc/.docx file to PDF via Word COM automation."""
    import win32com.client  # type: ignore[import]

    word = win32com.client.Dispatch("Word.Application")
    word.Visible = False
    try:
        doc = word.Documents.Open(_resolve(src))
        doc.SaveAs(_resolve(dest), FileFormat=17)  # 17 = wdFormatPDF
        doc.Close(False)
    finally:
        word.Quit()


def convert_powerpoint_to_pdf(src: Path, dest: Path) -> None:
    """Convert a .ppt/.pptx file to PDF via PowerPoint COM automation."""
    import win32com.client  # type: ignore[import]

    ppt = win32com.client.Dispatch("PowerPoint.Application")
    try:
        presentation = ppt.Presentations.Open(_resolve(src), WithWindow=False)
        presentation.SaveAs(_resolve(dest), 32)  # 32 = ppSaveAsPDF
        presentation.Close()
    finally:
        ppt.Quit()


def convert_excel_to_pdf(src: Path, dest: Path) -> None:
    """Convert a .xls/.xlsx file to PDF via Excel COM automation."""
    import win32com.client  # type: ignore[import]

    excel = win32com.client.Dispatch("Excel.Application")
    excel.Visible = False
    try:
        wb = excel.Workbooks.Open(_resolve(src))
        wb.ExportAsFixedFormat(0, _resolve(dest))  # 0 = xlTypePDF
        wb.Close(False)
    finally:
        excel.Quit()


def convert_file_to_pdf(src: Path, dest: Path) -> None:
    """
    Dispatch a file to the appropriate converter based on its extension.
    PDF files are simply copied. *dest* must end in .pdf.
    """
    suffix = src.suffix.lower()

    if suffix in (".doc", ".docx"):
        convert_word_to_pdf(src, dest)
    elif suffix in (".ppt", ".pptx"):
        convert_powerpoint_to_pdf(src, dest)
    elif suffix in (".xls", ".xlsx"):
        convert_excel_to_pdf(src, dest)
    elif suffix == ".pdf":
        shutil.copy2(src, dest)
    else:
        raise ValueError(f"Unsupported extension: {suffix}")


# ---------------------------------------------------------------------------
# PDF merging
# ---------------------------------------------------------------------------

def merge_pdfs(pdf_paths: list[Path], output_path: Path) -> None:
    """Merge *pdf_paths* in order into a single PDF at *output_path*."""
    from pypdf import PdfReader, PdfWriter  # type: ignore[import]

    writer = PdfWriter()
    for pdf in pdf_paths:
        reader = PdfReader(str(pdf))
        for page in reader.pages:
            writer.add_page(page)

    output_path.parent.mkdir(parents=True, exist_ok=True)
    with open(output_path, "wb") as fh:
        writer.write(fh)


# ---------------------------------------------------------------------------
# CLI entry point
# ---------------------------------------------------------------------------

def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        prog="FileJoinerToPDF",
        description=(
            "Combine Word, PowerPoint, Excel, and PDF files from a directory "
            "into a single unified PDF."
        ),
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog="""
examples:
  # Merge everything in a folder
  FileJoinerToPDF -d "C:\\Reports" -o combined.pdf

  # Merge only PowerPoint files
  FileJoinerToPDF -d "C:\\Slides" -o slides.pdf -t powerpoint

  # Merge Word and PDF files only
  FileJoinerToPDF -d "C:\\Docs" -o docs.pdf -t word pdf
""",
    )

    parser.add_argument(
        "-d", "--directory",
        required=True,
        metavar="DIR",
        help="Path to the directory containing the source files.",
    )
    parser.add_argument(
        "-o", "--output",
        required=True,
        metavar="OUTPUT",
        help='Output PDF file path/name (e.g. "merged.pdf" or "C:\\out\\result.pdf").',
    )
    parser.add_argument(
        "-t", "--types",
        nargs="+",
        choices=list(FILE_TYPE_MAP.keys()),
        metavar="TYPE",
        default=None,
        help=(
            "File types to include. Accepted values: "
            + ", ".join(FILE_TYPE_MAP.keys())
            + ". Defaults to all types when omitted."
        ),
    )

    return parser


def main() -> None:
    parser = build_parser()
    args = parser.parse_args()

    # ── Resolve extensions ────────────────────────────────────────────────
    extensions = get_extensions_for_types(args.types)
    type_label = ", ".join(args.types) if args.types else "all"
    print(f"File types : {type_label}")
    print(f"Extensions : {', '.join(extensions)}")

    # ── Collect files ─────────────────────────────────────────────────────
    print(f"Scanning   : {args.directory}")
    try:
        files = collect_files(args.directory, extensions)
    except ValueError as exc:
        print(f"[error] {exc}")
        sys.exit(1)

    if not files:
        print("[info] No matching files found. Nothing to do.")
        sys.exit(0)

    print(f"\nFiles found ({len(files)}):")
    for idx, f in enumerate(files, 1):
        print(f"  {idx:>3}. {f.name}")

    # ── Ensure output path ends with .pdf ────────────────────────────────
    output_path = Path(args.output)
    if output_path.suffix.lower() != ".pdf":
        output_path = output_path.with_suffix(".pdf")

    # ── Convert each file to PDF inside a temp folder ────────────────────
    temp_dir = Path(tempfile.mkdtemp(prefix="filejoiner_"))
    converted_pdfs: list[Path] = []

    try:
        print()
        for idx, src in enumerate(files, 1):
            # Prefix with zero-padded index to guarantee merge order
            dest = temp_dir / f"{idx:04d}_{src.stem}.pdf"
            print(f"[{idx}/{len(files)}] Converting  : {src.name}")
            try:
                convert_file_to_pdf(src, dest)
                converted_pdfs.append(dest)
                print(f"[{idx}/{len(files)}] Done        : {dest.name}")
            except Exception as exc:
                print(f"[{idx}/{len(files)}] FAILED      : {exc}")
                sys.exit(1)

        # ── Merge ──────────────────────────────────────────────────────
        print(f"\nMerging {len(converted_pdfs)} PDF(s) → {output_path}")
        merge_pdfs(converted_pdfs, output_path)
        print(f"\n✓ Output saved: {output_path.resolve()}")

    finally:
        shutil.rmtree(temp_dir, ignore_errors=True)


if __name__ == "__main__":
    main()
