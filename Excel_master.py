#!/usr/bin/env python3
# -*- coding: utf-8 -*-

"""
Excel + CSV Toolkit (All Formats)
- Auto-detect Excel & CSV files in the script's folder
- Interactively perform common operations (list, combine, filter, merge, pivot, split, convert)

Supported inputs:
  Excel: .xlsx .xlsm .xltx .xltm .xlsb .xls .xlt .xml (SpreadsheetML 2003)
  CSV:   .csv  (and optionally .tsv)

Outputs are written as .xlsx into ./output (except "Convert all to CSV").
Converted Excel copies (when needed) are placed in ./converted.

Dependencies:
  pip install pandas openpyxl
  pip install "xlrd==1.2.0"   # for .xls (legacy)
  pip install pyxlsb          # for .xlsb
  pip install pywin32         # to use Excel (COM) converter on Windows
Optional:
  Install LibreOffice and ensure `soffice` is in PATH for cross-platform conversion.

Run:
  python excel_csv_toolkit.py
"""

from __future__ import annotations

import os
import sys
import platform
import shutil
import subprocess
from pathlib import Path
from typing import List, Optional, Tuple, Union

import pandas as pd
import importlib.util

# -------------------------
# Path & Discovery Helpers
# -------------------------

SUPPORTED_EXTS = {
    # Excel (OpenXML, Binary, Legacy, SpreadsheetML 2003)
    ".xlsx", ".xlsm", ".xltx", ".xltm", ".xlsb", ".xls", ".xlt", ".xml",
    # Delimited text
    ".csv", ".tsv",
}

TEMP_PREFIXES = ("~$",)  # Excel temporary/lock files
CSV_SHEET_NAME = "__CSV__"  # pseudo-sheet name used for CSV/TSV

def get_base_dir() -> Path:
    try:
        return Path(__file__).resolve().parent
    except NameError:
        return Path.cwd()

def ensure_dir(p: Path) -> Path:
    p.mkdir(parents=True, exist_ok=True)
    return p

def ensure_output_dir(base_dir: Path) -> Path:
    return ensure_dir(base_dir / "output")

def ensure_converted_dir(base_dir: Path) -> Path:
    return ensure_dir(base_dir / "converted")

def find_data_files(base_dir: Path) -> List[Path]:
    files = []
    for p in base_dir.iterdir():
        if not p.is_file():
            continue
        if p.name.startswith(TEMP_PREFIXES):
            continue
        if p.suffix.lower() in SUPPORTED_EXTS:
            files.append(p)
    return sorted(files)

# -------------------------
# Engine & Conversion Utils
# -------------------------

def has_module(mod: str) -> bool:
    return importlib.util.find_spec(mod) is not None

def is_windows() -> bool:
    return platform.system().lower().startswith("win")

def excel_com_available() -> bool:
    return is_windows() and has_module("win32com.client")

def soffice_available() -> bool:
    return shutil.which("soffice") is not None

def is_delimited(path: Path) -> bool:
    return path.suffix.lower() in (".csv", ".tsv")

def _engine_for_direct_read(path: Path) -> Optional[str]:
    """Return a pandas engine for direct Excel read (None for delimited or unsupported)."""
    ext = path.suffix.lower()
    if ext in (".xlsx", ".xlsm", ".xltx", ".xltm"):
        return "openpyxl"
    if ext == ".xlsb":
        return "pyxlsb" if has_module("pyxlsb") else None
    if ext in (".xls", ".xlt"):
        return "xlrd" if has_module("xlrd") else None
    # .xml (SpreadsheetML 2003) requires conversion
    return None

def convert_via_excel_com(src: Path, dest_dir: Path) -> Optional[Path]:
    """Use Excel COM automation (Windows) to convert to .xlsx. Returns dest or None."""
    try:
        from win32com.client import Dispatch  # type: ignore
        excel = Dispatch("Excel.Application")
        excel.DisplayAlerts = False
        wb = excel.Workbooks.Open(str(src))
        dest = dest_dir / (src.stem + ".xlsx")
        # 51 = xlOpenXMLWorkbook (no macros)
        wb.SaveAs(str(dest), FileFormat=51)
        wb.Close(SaveChanges=False)
        excel.Quit()
        if dest.exists() and dest.stat().st_size > 0:
            return dest
    except Exception as e:
        print(f"[!] Excel COM conversion failed for {src.name}: {e}")
    return None

def convert_via_soffice(src: Path, dest_dir: Path) -> Optional[Path]:
    """Use LibreOffice headless to convert to .xlsx. Returns dest or None."""
    try:
        cmd = [
            "soffice", "--headless",
            "--convert-to", "xlsx",
            "--outdir", str(dest_dir),
            str(src)
        ]
        subprocess.run(cmd, check=True, stdout=subprocess.PIPE, stderr=subprocess.PIPE)
        dest = dest_dir / (src.stem + ".xlsx")
        if dest.exists() and dest.stat().st_size > 0:
            return dest
    except Exception as e:
        print(f"[!] LibreOffice conversion failed for {src.name}: {e}")
    return None

def normalize_to_readable(path: Path, converted_dir: Path) -> Tuple[Path, Optional[str]]:
    """
    Ensure we have a readable path and engine for pandas.
    Returns (effective_path, engine). For CSV/TSV, engine is None (read_csv will be used).
    For Excel needing conversion, produces a converted .xlsx and returns openpyxl engine.
    """
    if is_delimited(path):
        return path, None  # handled by read_csv

    engine = _engine_for_direct_read(path)
    if engine:
        return path, engine

    # Try to convert to .xlsx
    print(f"[i] Converting {path.name} to .xlsx for compatibility...")
    dest = None
    if excel_com_available():
        dest = convert_via_excel_com(path, converted_dir)
    if dest is None and soffice_available():
        dest = convert_via_soffice(path, converted_dir)
    if dest is None:
        raise RuntimeError(
            f"Could not read or convert '{path.name}'. "
            f"Install an appropriate engine or a converter:\n"
            f"  - For .xls: pip install 'xlrd==1.2.0'\n"
