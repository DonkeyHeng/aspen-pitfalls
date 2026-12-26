#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Safely copy a cover block from a template .docx into target report .docx files.

What it handles (the pitfalls that commonly break naive cover copying):
  1. Image relationship remapping via DocumentPart.get_or_add_image(blob) so target media
     parts never collide or get overwritten, and all r:embed/r:link IDs resolve.
  2. Fresh unique wp:docPr/@id values and fresh wp14:anchorId / editId values.
  3. Explicit zero indents (including firstLineChars=0) on every cover paragraph so the
     target's Normal style (e.g. firstLineChars="200") cannot push centered titles right.
  4. Compact trailing section-break paragraph (exact 20 twips = 1 pt line height) in
     "replace-before-sectpr" mode, preventing blank page 2 overflow.
  5. "prepend" mode uses <w:pageBreakBefore/> on the first original body paragraph rather
     than an empty paragraph with a hard <w:br w:type="page"/> page break.

Requires: python-docx, lxml
Run `python copy_docx_cover.py --self-test` to verify on synthetic files.
"""

from __future__ import annotations

import argparse
import copy
import io
import random
import re
import sys
from pathlib import Path
from typing import Sequence

from lxml import etree
import docx
from docx.enum.section import WD_SECTION

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
WP_NS = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
WP14_NS = "http://schemas.microsoft.com/office/word/2010/wordprocessingDrawing"
XML_NS = "http://www.w3.org/XML/1998/namespace"

W = f"{{{W_NS}}}"
R = f"{{{R_NS}}}"
WP = f"{{{WP_NS}}}"
WP14 = f"{{{WP14_NS}}}"


def _p_text(p_el, include_txbx: bool = False) -> str:
    parts = []
    for t in p_el.findall(".//" + W + "t"):
        if not include_txbx and any(etree.QName(a).localname == "txbxContent" for a in t.iterancestors()):
            continue
        parts.append(t.text or "")
    return "".join(parts)


def _set_para_text(p_el, text: str) -> None:
    """Replace direct (non-textbox) text of a paragraph while keeping run formatting."""
    ts = [
        t for t in p_el.findall(".//" + W + "t")
        if not any(etree.QName(a).localname == "txbxContent" for a in t.iterancestors())
    ]
    if not ts:
        r = etree.SubElement(p_el, W + "r")
        t = etree.SubElement(r, W + "t")
        t.text = text
        t.set(f"{{{XML_NS}}}space", "preserve")
        return
    ts[0].text = text
    ts[0].set(f"{{{XML_NS}}}space", "preserve")
    for extra in ts[1:]:
        extra.text = ""


def _set_font_half_points(p_el, half_points: int) -> None:
    for tag in ("sz", "szCs"):
        for sz in p_el.findall(f".//{W}{tag}"):
            sz.set(W + "val", str(half_points))


def auto_title_half_points(text: str) -> int:
    n = len(text.strip())
    if n >= 12:
        return 56  # 28 pt
    if n >= 9:
        return 64  # 32 pt
    return 72      # 36 pt


def collect_source_cover(src_doc, count: int = 0) -> list:
    """Return deep copies of cover paragraph elements from the template body.

    If count <= 0 (auto), stops before the first <w:sdt> (e.g. TOC block) or before/at
    the first paragraph carrying <w:sectPr> (section break paragraph). If a non-empty
    cover paragraph itself carries sectPr, its sectPr is stripped and it is included.
    """
    body = src_doc.element.body
    paras = []
    for el in body:
        if el.tag == W + "sdt":
            break
        if el.tag != W + "p":
            if count > 0:
                continue
            break
        sp = el.find("./" + W + "pPr/" + W + "sectPr")
        txt = _p_text(el).strip()
        if sp is not None and not txt:
            break
        cp = copy.deepcopy(el)
        if sp is not None:
            pPr = cp.find(W + "pPr")
            pPr.remove(cp.find("./" + W + "pPr/" + W + "sectPr"))
            paras.append(cp)
            break
        paras.append(cp)
        if count > 0 and len(paras) >= count:
            break
    return paras


def _zero_indent_and_trim(paras: Sequence) -> None:
    for p in paras:
        pPr = p.find(W + "pPr")
        if pPr is None:
            pPr = etree.Element(W + "pPr")
            p.insert(0, pPr)
        for old in pPr.findall(W + "ind"):
            pPr.remove(old)
        ind = etree.Element(W + "ind")
        for attr in ("left", "right", "leftChars", "rightChars", "firstLine", "firstLineChars"):
            ind.set(W + attr, "0")
        jc = pPr.find(W + "jc")
        if jc is not None:
            jc.addprevious(ind)
        else:
            # Insert after spacing if present; otherwise near end before rPr/sectPr.
            anchor = pPr.find(W + "rPr")
            if anchor is None:
                anchor = pPr.find(W + "sectPr")
            if anchor is not None:
                anchor.addprevious(ind)
            else:
                pPr.append(ind)
        # Strip trailing spaces from the LAST direct text node only (preserve internal spacing).
        ts = [
            t for t in p.findall(".//" + W + "t")
            if not any(etree.QName(a).localname == "txbxContent" for a in t.iterancestors())
        ]
        if ts and ts[-1].text:
            ts[-1].text = ts[-1].text.rstrip()


def _remap_media_and_ids(paras: list, src_part, dst_part) -> None:
    rid_map: dict[str, str] = {}
    rel_attrs = (R + "embed", R + "link", R + "id")
    for el in paras:
        for sub in el.iter():
            for attr in rel_attrs:
                old_rid = sub.attrib.get(attr)
                if not old_rid:
                    continue
                if old_rid not in rid_map:
                    rel = src_part.rels[old_rid]
                    if rel.is_external:
                        new_rid = dst_part.relate_to(rel.target_ref, rel.reltype, is_external=True)
                    else:
                        new_rid, _img = dst_part.get_or_add_image(io.BytesIO(rel.target_part.blob))
                    rid_map[old_rid] = new_rid
                sub.attrib[attr] = rid_map[old_rid]

    # Existing docPr ids in target body (new paras are not inserted yet).
    existing_ids = []
    for dp in dst_part.element.findall(".//" + WP + "docPr"):
        try:
            existing_ids.append(int(dp.get("id")))
        except (TypeError, ValueError):
            pass
    next_id = max(existing_ids + [10]) + 1
    rng = random.Random(20261226)
    for el in paras:
        for dp in el.findall(".//" + WP + "docPr"):
            dp.set("id", str(next_id))
            next_id += 1
        for anc in el.findall(".//" + WP + "anchor"):
            anc.set(WP14 + "anchorId", f"{rng.getrandbits(32):08X}")
            anc.set(WP14 + "editId", f"{rng.getrandbits(32):08X}")


def _make_compact_sect_paragraph(old_sp_p) -> object:
    """Build a fresh minimal paragraph holding only pPr(spacing + rPr + sectPr)."""
    old_pPr = old_sp_p.find(W + "pPr")
    sectPr = old_pPr.find(W + "sectPr")
    new_p = etree.Element(W + "p")
    pPr = etree.SubElement(new_p, W + "pPr")
    sp = etree.SubElement(pPr, W + "spacing")
    sp.set(W + "before", "0")
    sp.set(W + "after", "0")
    sp.set(W + "line", "20")
    sp.set(W + "lineRule", "exact")
    rPr = etree.SubElement(pPr, W + "rPr")
    sz = etree.SubElement(rPr, W + "sz")
    sz.set(W + "val", "2")
    szCs = etree.SubElement(rPr, W + "szCs")
    szCs.set(W + "val", "2")
    pPr.append(copy.deepcopy(sectPr))
    return new_p


def _set_page_break_before(p_el) -> None:
    pPr = p_el.find(W + "pPr")
    if pPr is None:
        pPr = etree.Element(W + "pPr")
        p_el.insert(0, pPr)
    for old in pPr.findall(W + "pageBreakBefore"):
        pPr.remove(old)
    pbb = etree.Element(W + "pageBreakBefore")
    # Schema order: pStyle, keepNext, keepLines, pageBreakBefore
    insert_after_tags = {W + "pStyle", W + "keepNext", W + "keepLines"}
    pos = 0
    for i, child in enumerate(list(pPr)):
        if child.tag in insert_after_tags:
            pos = i + 1
        else:
            break
    pPr.insert(pos, pbb)


def apply_cover(
    target_doc,
    src_doc,
    title: str | None = None,
    title_index: int = 6,
    title_pt: float | None = None,
    member_index: int | None = None,
    note: str | None = None,
    mode: str = "replace-before-sectpr",
    count: int = 0,
) -> int:
    """Apply template cover into an already-open python-docx Document. Returns cover para count."""
    src_part = src_doc.part
    dst_part = target_doc.part
    paras = collect_source_cover(src_doc, count=count)

    if title is not None:
        if not (0 <= title_index < len(paras)):
            raise IndexError(f"title_index {title_index} out of range for {len(paras)} cover paragraphs")
        _set_para_text(paras[title_index], title)
        hp = int(round(title_pt * 2)) if title_pt else auto_title_half_points(title)
        _set_font_half_points(paras[title_index], hp)

    if note is not None:
        if member_index is None:
            # Default: find first paragraph containing typical member marker, else title_index + 2.
            member_index = next(
                (i for i, p in enumerate(paras) if any(k in _p_text(p) for k in ("队员", "成员", "Member"))),
                min(title_index + 2, len(paras) - 1),
            )
        if not (0 <= member_index < len(paras)):
            raise IndexError(f"member_index {member_index} out of range")
        _set_para_text(paras[member_index], note)
        # Remove the following member line paragraph if present and not the section break.
        if member_index + 1 < len(paras):
            nxt = paras[member_index + 1]
            nxt_pPr = nxt.find(W + "pPr")
            has_sect = nxt_pPr is not None and nxt_pPr.find(W + "sectPr") is not None
            if not has_sect:
                paras.pop(member_index + 1)

    _zero_indent_and_trim(paras)
    _remap_media_and_ids(paras, src_part, dst_part)

    body = target_doc.element.body
    if mode == "replace-before-sectpr":
        sp_p = next(
            (
                el for el in body
                if el.tag == W + "p" and el.find("./" + W + "pPr/" + W + "sectPr") is not None
            ),
            None,
        )
        if sp_p is None:
            raise ValueError("Target document has no cover section-break paragraph for mode 'replace-before-sectpr'")
        for el in list(body):
            if el is sp_p:
                break
            body.remove(el)
        compact_sp = _make_compact_sect_paragraph(sp_p)
        sp_p.addprevious(compact_sp)
        for p in paras:
            compact_sp.addprevious(p)
        body.remove(sp_p)
    elif mode == "prepend":
        children = list(body)
        first_keep = next((el for el in children if el.tag in (W + "p", W + "tbl")), None)
        if first_keep is None:
            raise ValueError("Target body has no paragraph or table to anchor cover")
        anchor = first_keep
        for p in paras:
            anchor.addprevious(p)
        if first_keep.tag == W + "p":
            _set_page_break_before(first_keep)
        else:
            # First body element is a table: insert a page-break paragraph between cover and table.
            br_p = etree.Element(W + "p")
            r = etree.SubElement(br_p, W + "r")
            br = etree.SubElement(r, W + "br")
            br.set(W + "type", "page")
            first_keep.addprevious(br_p)
    else:
        raise ValueError(f"Unsupported mode: {mode}")
    return len(paras)


def _make_test_png(r: int, g: int, b: int, size: int = 16) -> bytes:
    """Generate a valid solid-color RGB PNG using only stdlib zlib/struct."""
    import struct
    import zlib

    def chunk(tag: bytes, data: bytes) -> bytes:
        return struct.pack(">I", len(data)) + tag + data + struct.pack(">I", zlib.crc32(tag + data) & 0xFFFFFFFF)

    ihdr = struct.pack(">IIBBBBB", size, size, 8, 2, 0, 0, 0)
    raw = b"".join(b"\x00" + bytes([r, g, b]) * size for _ in range(size))
    return (
        b"\x89PNG\r\n\x1a\n"
        + chunk(b"IHDR", ihdr)
        + chunk(b"IDAT", zlib.compress(raw))
        + chunk(b"IEND", b"")
    )


def self_test() -> None:
    import hashlib
    import tempfile

    from docx.shared import Inches, Pt
    from docx.enum.text import WD_ALIGN_PARAGRAPH

    blue_png = _make_test_png(10, 60, 180)
    red_png = _make_test_png(220, 30, 30)
    blue_sha = hashlib.sha256(blue_png).hexdigest()
    red_sha = hashlib.sha256(red_png).hexdigest()

    with tempfile.TemporaryDirectory() as td:
        tdp = Path(td)
        src_path = tdp / "template.docx"
        tpl = docx.Document()
        p0 = tpl.add_paragraph()
        p0.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p0.add_run().add_picture(io.BytesIO(blue_png), width=Inches(1.2))
        lines = ["示例学校", "示例设计竞赛", "", "示例股份有限公司", "示范项目生产工程"]
        for txt in lines:
            p = tpl.add_paragraph(txt)
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        pt = tpl.add_paragraph("示例说明书")
        pt.alignment = WD_ALIGN_PARAGRAPH.CENTER
        pt.runs[0].font.size = Pt(36)
        for txt in ("某团队", "队员：甲，乙，丙，", "丁，戊。"):
            p = tpl.add_paragraph(txt)
            p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        # Section break paragraph + body content to test auto stop.
        tpl.add_section(WD_SECTION.NEW_PAGE)
        tpl.add_paragraph("BODY SHOULD NOT BE COPIED")
        tpl.save(str(src_path))

        # Target with Normal first-line indent trap AND an existing different-colored image.
        tgt = docx.Document()
        normal_pPr = tgt.styles["Normal"].element.get_or_add_pPr()
        ind = etree.SubElement(normal_pPr, W + "ind")
        ind.set(W + "firstLineChars", "200")
        ind.set(W + "firstLine", "480")
        for _ in range(3):
            tgt.add_paragraph("OLD COVER PLACEHOLDER")
        tgt.add_section(WD_SECTION.NEW_PAGE)
        tgt.add_paragraph("目  录")
        body_p = tgt.add_paragraph("1 正文开始")
        body_p.add_run().add_picture(io.BytesIO(red_png), width=Inches(2))
        n_sections_before = len(tgt.sections)
        tgt_path = tdp / "target.docx"
        tgt.save(str(tgt_path))

        src_re = docx.Document(str(src_path))
        tgt_re = docx.Document(str(tgt_path))
        out_path = tdp / "output_sect.docx"
        n = apply_cover(
            tgt_re, src_re, title="塔设备设计说明书", title_index=6,
            member_index=8, note="注：本文件在原作品基础上后完善", mode="replace-before-sectpr",
        )
        tgt_re.save(str(out_path))

        assert n == 9, f"expected 9 cover paras after removing extra member line, got {n}"
        chk = docx.Document(str(out_path))
        assert len(chk.sections) == n_sections_before, "section count changed unexpectedly!"

        # Verify indents on cover paragraphs before first sectPr.
        cover_ps = []
        for el in chk.element.body:
            if el.tag == W + "p" and el.find("./" + W + "pPr/" + W + "sectPr") is not None:
                break
            if el.tag == W + "p":
                cover_ps.append(el)
        assert cover_ps and all(_p_text(p).find("OLD COVER") == -1 for p in cover_ps)
        assert any("注：本文件在原作品基础上后完善" in _p_text(p) for p in cover_ps)
        assert all("队员" not in _p_text(p) for p in cover_ps), "member line not removed"
        assert not any("BODY SHOULD NOT BE COPIED" in _p_text(p) for p in cover_ps)
        for p in cover_ps:
            ind_el = p.find("./" + W + "pPr/" + W + "ind")
            assert ind_el is not None
            assert ind_el.get(W + "firstLine") == "0" and ind_el.get(W + "firstLineChars") == "0"
            assert ind_el.get(W + "left") == "0"

        # Compact sectPr paragraph must be 1 pt exact.
        first_sp_p = next(
            el for el in chk.element.body
            if el.tag == W + "p" and el.find("./" + W + "pPr/" + W + "sectPr") is not None
        )
        sp = first_sp_p.find("./" + W + "pPr/" + W + "spacing")
        assert sp.get(W + "line") == "20" and sp.get(W + "lineRule") == "exact"

        # Check r:embed resolution, unique image blobs (no overwrite), unique docPr ids.
        import zipfile

        with zipfile.ZipFile(out_path) as zf:
            media_blobs = {
                hashlib.sha256(zf.read(nm)).hexdigest()
                for nm in zf.namelist() if nm.startswith("word/media/")
            }
        assert blue_sha in media_blobs and red_sha in media_blobs, f"media collision or missing image: {media_blobs}"

        embeds = [b.get(R + "embed") for b in chk.element.body.findall(".//{http://schemas.openxmlformats.org/drawingml/2006/main}blip") if b.get(R + "embed")]
        assert embeds, "no image embeds found"
        for rid in embeds:
            assert rid in chk.part.rels, f"dangling r:embed {rid}"

        docpr_ids = [dp.get("id") for dp in chk.element.body.findall(".//" + WP + "docPr")]
        assert len(docpr_ids) == len(set(docpr_ids)), f"duplicate docPr ids: {docpr_ids}"

        # Test prepend mode on a doc with no section break.
        tgt2 = docx.Document()
        first_orig = tgt2.add_paragraph("原始正文第一段")
        out2_path = tdp / "output_prepend.docx"
        apply_cover(tgt2, src_re, title="反应器设计说明书", title_index=6, mode="prepend")
        tgt2.save(str(out2_path))
        chk2 = docx.Document(str(out2_path))
        orig_p = next(p for p in chk2.element.body.findall(W + "p") if _p_text(p) == "原始正文第一段")
        assert orig_p.find("./" + W + "pPr/" + W + "pageBreakBefore") is not None, "prepend missing pageBreakBefore"
        assert first_orig is not None

    print("SELF-TEST PASSED: copy_docx_cover.py (media remap, zero indents, compact sectPr, note mode, prepend)")


def main() -> int:
    parser = argparse.ArgumentParser(description="Copy a cover template safely into a .docx report.")
    parser.add_argument("--source", help="Template .docx path (first pages/cover block)")
    parser.add_argument("--target", help="Target .docx path")
    parser.add_argument("--output", help="Output .docx path (defaults to overwriting --target in place)")
    parser.add_argument("--count", type=int, default=0, help="Exact number of cover paragraphs to copy (0 = auto stop at sectPr/TOC sdt)")
    parser.add_argument(
        "--mode",
        choices=["replace-before-sectpr", "prepend"],
        default="replace-before-sectpr",
        help="replace-before-sectpr: replace cover section up to first sectPr paragraph; prepend: insert before existing body",
    )
    parser.add_argument("--title", help="New cover title text")
    parser.add_argument("--title-index", type=int, default=6, help="Index of title paragraph among cover paragraphs (default 6)")
    parser.add_argument("--title-pt", type=float, default=None, help="Explicit title font size in pt (default: auto by length)")
    parser.add_argument("--member-index", type=int, default=None, help="Index of first member line paragraph to replace with --note")
    parser.add_argument("--note", help="Note text placed where the member list was (next member line removed)")
    parser.add_argument("--self-test", action="store_true", help="Run self-tests on temporary files and exit")
    args = parser.parse_args()

    if args.self_test:
        self_test()
        return 0
    if not args.source or not args.target:
        parser.error("--source and --target are required unless running --self-test")

    src = docx.Document(args.source)
    dst = docx.Document(args.target)
    n = apply_cover(
        dst,
        src,
        title=args.title,
        title_index=args.title_index,
        title_pt=args.title_pt,
        member_index=args.member_index,
        note=args.note,
        mode=args.mode,
        count=args.count,
    )
    out = args.output or args.target
    dst.save(out)
    print(f"OK: saved {out} with {n} cover paragraphs (mode={args.mode})")
    return 0


if __name__ == "__main__":
    sys.exit(main())
