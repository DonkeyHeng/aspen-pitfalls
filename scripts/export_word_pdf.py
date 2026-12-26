#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Batch-update Word TOCs and export PDFs via Microsoft Word desktop COM (Windows only).

Also provides a targeted helper to list/clean leftover '/Automation -Embedding' Word
processes without touching interactive Word windows that the user may be editing in.

Run `python scripts/export_word_pdf.py --help` on any platform (pywin32 imported lazily).
"""

from __future__ import annotations

import argparse
import json
import subprocess
import sys
from pathlib import Path


def list_winword_processes() -> list[dict]:
    """Query all WINWORD.EXE processes on Windows via CIM. Returns list of {ProcessId, CommandLine, Name}."""
    ps_cmd = (
        "Get-CimInstance Win32_Process -Filter \"Name='WINWORD.EXE'\" "
        "| Select-Object ProcessId, CommandLine, Name "
        "| ConvertTo-Json -Compress"
    )
    exe = "powershell"
    proc = subprocess.run(
        [exe, "-NoProfile", "-NonInteractive", "-Command", ps_cmd],
        capture_output=True,
        text=True,
        timeout=30,
        check=False,
    )
    out = (proc.stdout or "").strip()
    if not out:
        return []
    data = json.loads(out)
    if isinstance(data, dict):
        data = [data]
    return data or []


def filter_automation_processes(procs: list[dict]) -> list[dict]:
    """Only select automation-created Word instances (CommandLine contains '/Automation')."""
    return [p for p in procs if "/automation" in str(p.get("CommandLine") or "").lower()]


def clean_automation_word(kill: bool = False) -> list[int]:
    """List automation Word processes; if kill=True, terminate only those PIDs and return killed list."""
    candidates = filter_automation_processes(list_winword_processes())
    pids = [int(p["ProcessId"]) for p in candidates if p.get("ProcessId") is not None]
    for p in candidates:
        print(f"AUTOMATION WINWORD PID={p['ProcessId']}: {p.get('CommandLine')}")
    if kill:
        for pid in pids:
            subprocess.run(
                ["powershell", "-NoProfile", "-NonInteractive", "-Command", f"Stop-Process -Id {pid} -Force -ErrorAction SilentlyContinue"],
                capture_output=True,
                check=False,
            )
            print(f"Stopped automation WINWORD PID={pid}")
    return pids


def export_word_pdfs(docx_files: list[Path], out_dir: Path | None = None, update_toc_rounds: int = 2) -> list[Path]:
    try:
        import pythoncom
        import win32com.client as win32
    except ImportError as exc:
        raise SystemExit("pywin32 is required for Word COM export (Windows + MS Word). Run: pip install pywin32") from exc

    out_dir_resolved = out_dir.resolve() if out_dir else None
    if out_dir_resolved:
        out_dir_resolved.mkdir(parents=True, exist_ok=True)

    pythoncom.CoInitialize()
    word = win32.DispatchEx("Word.Application")
    word.Visible = False
    word.DisplayAlerts = 0
    produced: list[Path] = []
    try:
        for docx_path in docx_files:
            docx_abs = docx_path.resolve()
            pdf_path = (out_dir_resolved / f"{docx_abs.stem}.pdf") if out_dir_resolved else (docx_abs.with_suffix(".pdf"))
            doc = word.Documents.Open(str(docx_abs), ReadOnly=False)
            try:
                doc.Repaginate()
                for _ in range(max(0, update_toc_rounds)):
                    for toc in doc.TablesOfContents:
                        toc.Update()
                for sec in doc.Sections:
                    for group in (sec.Headers, sec.Footers):
                        for hf in group:
                            try:
                                hf.Range.Fields.Update()
                            except Exception:
                                pass
                doc.Save()
                doc.ExportAsFixedFormat(OutputFileName=str(pdf_path), ExportFormat=17)
                pages = doc.ComputeStatistics(2)
                print(f"EXPORT OK: {docx_abs.name} -> {pdf_path} ({pages} pages)", flush=True)
                produced.append(pdf_path)
            finally:
                doc.Close(False)
    finally:
        word.Quit()
        pythoncom.CoUninitialize()
    return produced


def collect_docx_files(files: list[str], directory: str | None, pattern: str) -> list[Path]:
    result = [Path(f) for f in files]
    if directory:
        d = Path(directory)
        result.extend(p for p in sorted(d.glob(pattern)) if p.is_file() and not p.name.startswith("~$"))
    # De-duplicate while preserving order.
    seen = set()
    uniq = []
    for p in result:
        key = str(p.resolve())
        if key not in seen:
            seen.add(key)
            uniq.append(p)
    return uniq


def main() -> int:
    parser = argparse.ArgumentParser(description="Word COM batch TOC update and PDF export (Windows + MS Word).")
    parser.add_argument("files", nargs="*", help=".docx file paths to export")
    parser.add_argument("--dir", help="Directory containing .docx files")
    parser.add_argument("--pattern", default="*.docx", help="Glob pattern with --dir (default *.docx)")
    parser.add_argument("--out-dir", help="Directory to write PDFs into (default: same folder as each .docx)")
    parser.add_argument("--toc-rounds", type=int, default=2, help="TOC update passes (default 2)")
    parser.add_argument("--clean-automation", action="store_true", help="List leftover /Automation Word processes")
    parser.add_argument("--kill", action="store_true", help="With --clean-automation, terminate those automation Word processes")
    args = parser.parse_args()

    if args.clean_automation:
        clean_automation_word(kill=args.kill)
        if not args.files and not args.dir:
            return 0

    docs = collect_docx_files(args.files, args.dir, args.pattern)
    if not docs:
        if args.clean_automation:
            return 0
        parser.error("provide .docx files or --dir, or run --clean-automation")
    export_word_pdfs(docs, out_dir=Path(args.out_dir) if args.out_dir else None, update_toc_rounds=args.toc_rounds)
    return 0


if __name__ == "__main__":
    sys.exit(main())
