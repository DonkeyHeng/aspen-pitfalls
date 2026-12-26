#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Offline quality gate for generated Word (.docx) documents.

Checks (pure Python standard library, no Microsoft Word required):
  1. XML well-formedness of every .xml and .rels part inside the zip package.
  2. OMML math text (<m:t>) for unconverted LaTeX residue: backslash, caret, underscore.
  3. Forbidden substrings (concatenated per paragraph, catching words split across runs).
  4. Forbidden whole words using non-alphanumeric boundaries so "AI" does not match "MAIN".

Usage:
  python scripts/check_docx_quality.py report.docx --forbid 代码 --forbid-word AI --forbid-word Python
  python scripts/check_docx_quality.py --self-test
"""

from __future__ import annotations

import argparse
import re
import sys
import zipfile
from pathlib import Path
from xml.etree import ElementTree as ET

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
M_NS = "http://schemas.openxmlformats.org/officeDocument/2006/math"
W_T = f"{{{W_NS}}}t"
W_P = f"{{{W_NS}}}p"
M_T = f"{{{M_NS}}}t"
OMML_FORBIDDEN_CHARS = ("\\", "^", "_")


def word_boundary_pattern(word: str, ignore_case: bool = False) -> re.Pattern:
    flags = re.IGNORECASE if ignore_case else 0
    return re.compile(r"(?<![A-Za-z0-9_])" + re.escape(word) + r"(?![A-Za-z0-9_])", flags)


def inspect_docx(
    path: str | Path,
    forbid_substrings: list[str] | tuple[str, ...] = (),
    forbid_words: list[str] | tuple[str, ...] = (),
    check_omml: bool = True,
    ignore_case_words: bool = False,
) -> dict:
    """Return a report dict with an overall 'ok' boolean and detailed issue lists."""
    report = {
        "path": str(path),
        "xml_errors": [],
        "omml_errors": [],
        "forbidden_substring_hits": [],
        "forbidden_word_hits": [],
    }

    word_patterns = [(w, word_boundary_pattern(w, ignore_case_words)) for w in forbid_words]

    try:
        zf = zipfile.ZipFile(path)
    except (OSError, zipfile.BadZipFile) as exc:
        report["xml_errors"].append({"part": "<zip>", "error": str(exc)})
        report["ok"] = False
        return report

    with zf:
        for name in zf.namelist():
            if not (name.endswith(".xml") or name.endswith(".rels")):
                continue
            raw = zf.read(name)
            try:
                root = ET.fromstring(raw)
            except ET.ParseError as exc:
                report["xml_errors"].append({"part": name, "error": f"XML ParseError: {exc}"})
                continue

            if check_omml and name.startswith("word/") and name.endswith(".xml"):
                for t in root.iter(M_T):
                    txt = t.text or ""
                    bad = [ch for ch in OMML_FORBIDDEN_CHARS if ch in txt]
                    if bad:
                        report["omml_errors"].append(
                            {"part": name, "chars": bad, "snippet": txt[:80]}
                        )

            if name.startswith("word/") and name.endswith(".xml"):
                # Concatenate w:t per paragraph so split runs cannot hide forbidden terms.
                for p in root.iter(W_P):
                    ptext = "".join(t.text or "" for t in p.iter(W_T))
                    if not ptext:
                        continue
                    for term in forbid_substrings:
                        if term in ptext:
                            report["forbidden_substring_hits"].append(
                                {"part": name, "term": term, "paragraph": ptext[:100]}
                            )
                    for word, pat in word_patterns:
                        m = pat.search(ptext)
                        if m:
                            start = max(0, m.start() - 20)
                            end = min(len(ptext), m.end() + 20)
                            report["forbidden_word_hits"].append(
                                {"part": name, "word": word, "context": ptext[start:end]}
                            )

    report["ok"] = not (
        report["xml_errors"]
        or report["omml_errors"]
        or report["forbidden_substring_hits"]
        or report["forbidden_word_hits"]
    )
    return report


def _build_test_docx(document_xml: bytes) -> Path:
    import tempfile

    fd, tmp = tempfile.mkstemp(suffix=".docx")
    Path(tmp).write_bytes(b"")
    with zipfile.ZipFile(tmp, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("[Content_Types].xml", "<Types/>")
        zf.writestr("word/document.xml", document_xml)
    # Keep path around; caller is responsible for unlinking via _cleanup_test_docx.
    import os

    os.close(fd)
    return Path(tmp)


def _cleanup_test_docx(path: Path) -> None:
    path.unlink(missing_ok=True)


def self_test() -> None:
    ns = f'xmlns:w="{W_NS}" xmlns:m="{M_NS}"'
    tmp_files = []

    def run_case(xml_inner: str):
        p = _build_test_docx(f"<w:document {ns}><w:body>{xml_inner}</w:body></w:document>".encode("utf-8"))
        tmp_files.append(p)
        return p

    try:
        # 1. Clean document: "MAIN" and "FAIL" must NOT trip the forbidden word "AI".
        clean = run_case(
            "<w:p><w:r><w:t>MAIN 与 FAIL 参数检查通过，公式 m³ 单位</w:t></w:r></w:p>"
            f'<m:oMathPara><m:oMath><m:r><m:t>x = {{"m"}}³</m:t></m:r></m:oMath></m:oMathPara>'
        )
        r = inspect_docx(clean, forbid_words=["AI"])
        assert r["ok"], f"clean case unexpectedly failed: {r}"

        # 2. OMML containing literal ^ or backslash must fail.
        bad_omml = run_case('<m:oMathPara><m:oMath><m:r><m:t>x^{0.2}</m:t></m:r></m:oMath></m:oMathPara>')
        r = inspect_docx(bad_omml)
        assert not r["ok"] and len(r["omml_errors"]) == 1, f"bad OMML not caught: {r}"

        bad_macro = run_case('<m:oMath><m:r><m:t>\\frac{1}{2}</m:t></m:r></m:oMath>')
        r = inspect_docx(bad_macro)
        assert not r["ok"] and len(r["omml_errors"]) == 1, f"bad macro not caught: {r}"

        # 3. Forbidden Chinese substring split across two runs must still be caught.
        split_runs = run_case("<w:p><w:r><w:t>状态代</w:t></w:r><w:r><w:t>码为 2</w:t></w:r></w:p>")
        r = inspect_docx(split_runs, forbid_substrings=["代码"])
        assert not r["ok"] and len(r["forbidden_substring_hits"]) == 1, f"split substring missed: {r}"

        # 4. Standalone AI word must be caught, while MAIN in the same text is fine.
        ai_text = run_case("<w:p><w:r><w:t>MAIN task uses AI assistant</w:t></w:r></w:p>")
        r = inspect_docx(ai_text, forbid_words=["AI"])
        assert not r["ok"] and len(r["forbidden_word_hits"]) == 1, f"AI word missed: {r}"

        # 5. Malformed XML must fail cleanly.
        bad_xml_path = Path(__file__).resolve().parent / "_nonexistent_test_marker"
        import tempfile

        with tempfile.NamedTemporaryFile(suffix=".docx", delete=False) as tf:
            bad_xml_path = Path(tf.name)
        tmp_files.append(bad_xml_path)
        with zipfile.ZipFile(bad_xml_path, "w") as zf:
            zf.writestr("word/document.xml", "<w:document><w:p>unclosed")
        r = inspect_docx(bad_xml_path)
        assert not r["ok"] and r["xml_errors"], f"malformed XML not caught: {r}"

        print("SELF-TEST PASSED: check_docx_quality.py (5/5 cases)")
    finally:
        for p in tmp_files:
            _cleanup_test_docx(p)


def main() -> int:
    parser = argparse.ArgumentParser(description="Offline OMML / XML / forbidden-word checker for .docx files.")
    parser.add_argument("files", nargs="*", help=".docx files to check")
    parser.add_argument("--forbid", action="append", default=[], help="Forbidden substring (repeatable)")
    parser.add_argument(
        "--forbid-word",
        action="append",
        default=[],
        help="Forbidden whole word with letter/number boundaries, e.g. AI will not match MAIN (repeatable)",
    )
    parser.add_argument("--ignore-case-words", action="store_true", help="Case-insensitive matching for --forbid-word")
    parser.add_argument("--no-omml-check", action="store_true", help="Skip OMML residual character check")
    parser.add_argument("--self-test", action="store_true", help="Run built-in self-tests and exit")
    args = parser.parse_args()

    if args.self_test:
        self_test()
        return 0
    if not args.files:
        parser.error("provide at least one .docx file, or use --self-test")

    all_ok = True
    for f in args.files:
        rep = inspect_docx(
            f,
            forbid_substrings=args.forbid,
            forbid_words=args.forbid_word,
            check_omml=not args.no_omml_check,
            ignore_case_words=args.ignore_case_words,
        )
        print(f"[{'OK' if rep['ok'] else 'FAIL'}] {f}")
        for key in ("xml_errors", "omml_errors", "forbidden_substring_hits", "forbidden_word_hits"):
            if rep[key]:
                print(f"  {key} ({len(rep[key])}):")
                for item in rep[key][:10]:
                    print(f"    - {item}")
                if len(rep[key]) > 10:
                    print(f"    ... and {len(rep[key]) - 10} more")
        all_ok = all_ok and rep["ok"]
    return 0 if all_ok else 1


if __name__ == "__main__":
    sys.exit(main())
