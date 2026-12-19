# -*- coding: utf-8 -*-
"""Zero-dependency OOXML (.docx) exporter with word-level colored revision tracking.

Generates valid Word documents from workbench_data.json + workbench_state.json:
  - mode='marked': highlights every inserted/modified word in the chosen revision color
  - mode='clean' : outputs clean black-and-white submission manuscript
Includes headings, APA tables, embedded figures (with true aspect ratios), and references.
"""

import difflib
import io
import os
import re
import struct
import zipfile
from xml.sax.saxutils import escape

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
WP_NS = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"
PIC_NS = "http://schemas.openxmlformats.org/drawingml/2006/picture"


def _xml_escape(text: str) -> str:
    return escape(text or "", {'"': "&quot;", "'": "&apos;"})


def _sanitize_hex(color: str) -> str:
    c = (color or "1D4ED8").strip().lstrip("#").upper()
    return c if re.fullmatch(r"[0-9A-F]{6}", c) else "1D4ED8"


def _image_dimensions(raw: bytes) -> tuple[int, int]:
    """Read pixel width & height from PNG or JPEG bytes without external libraries."""
    if raw[:8] == b"\x89PNG\r\n\x1a\n" and len(raw) >= 24:
        w, h = struct.unpack(">II", raw[16:24])
        return max(w, 1), max(h, 1)
    # JPEG SOF marker scan
    if raw[:2] == b"\xff\xd8":
        i = 2
        n = len(raw)
        while i + 9 < n:
            if raw[i] != 0xFF:
                i += 1
                continue
            while i < n and raw[i] == 0xFF:
                i += 1
            if i >= n:
                break
            marker = raw[i]
            i += 1
            if marker in (0xD8, 0xD9, 0x01) or (0xD0 <= marker <= 0xD7):
                continue
            if i + 2 > n:
                break
            seg_len = struct.unpack(">H", raw[i:i + 2])[0]
            if marker in (0xC0, 0xC1, 0xC2, 0xC3, 0xC5, 0xC6, 0xC7, 0xC9, 0xCA, 0xCB, 0xCD, 0xCE, 0xCF):
                if i + 7 <= n:
                    h, w = struct.unpack(">HH", raw[i + 3:i + 7])
                    return max(w, 1), max(h, 1)
            i += seg_len
    return 800, 600


TOKEN_RE = re.compile(r"[A-Za-z0-9’'-]+|——|\s+|[^\sA-Za-z0-9’'-]")


def _run_xml(text: str, *, bold: bool = False, italic: bool = False, color: str | None = None, size_hp: int | None = None, strike: bool = False, underline: bool = False, is_del_text: bool = False) -> str:
    if not text:
        return ""
    rpr = []
    if bold:
        rpr.append("<w:b/>")
    if italic:
        rpr.append("<w:i/>")
    if strike:
        rpr.append("<w:strike/>")
    if underline:
        rpr.append('<w:u w:val="single"/>')
    if color:
        rpr.append(f'<w:color w:val="{color}"/>')
    if size_hp:
        rpr.append(f'<w:sz w:val="{size_hp}"/><w:szCs w:val="{size_hp}"/>')
    rpr_xml = f"<w:rPr>{''.join(rpr)}</w:rPr>" if rpr else ""
    tag = "w:delText" if is_del_text else "w:t"
    return f'<w:r>{rpr_xml}<{tag} xml:space="preserve">{_xml_escape(text)}</{tag}></w:r>'


def _diff_runs(orig: str, current: str, *, mode: str, color: str, bold: bool = False, size_hp: int | None = None, author: str = "Revision", date_iso: str = "2026-12-19T00:00:00Z", rev_counter: list[int] | None = None) -> str:
    """Emit OOXML runs:
      - mode='clean' : final text in black
      - mode='marked': final text with changed/inserted words in revision color (no strikethrough)
      - mode='track' : native Word Track Changes (<w:del> strikethrough + <w:ins> colored)
    """
    if mode == "clean" or orig == current:
        return _run_xml(current, bold=bold, size_hp=size_hp)

    orig_toks = TOKEN_RE.findall(orig)
    curr_toks = TOKEN_RE.findall(current)
    sm = difflib.SequenceMatcher(None, orig_toks, curr_toks, autojunk=False)
    if rev_counter is None:
        rev_counter = [1]

    parts = []
    for tag, i1, i2, j1, j2 in sm.get_opcodes():
        if tag == "equal":
            chunk = "".join(curr_toks[j1:j2])
            if chunk:
                parts.append(_run_xml(chunk, bold=bold, size_hp=size_hp))
        elif mode == "marked":
            if tag in ("insert", "replace"):
                chunk = "".join(curr_toks[j1:j2])
                if chunk:
                    parts.append(_run_xml(chunk, bold=bold, color=color, size_hp=size_hp))
        elif mode == "track":
            if tag in ("delete", "replace"):
                del_chunk = "".join(orig_toks[i1:i2])
                if del_chunk:
                    rid = rev_counter[0]
                    rev_counter[0] += 1
                    run = _run_xml(del_chunk, bold=bold, color=color, size_hp=size_hp, strike=True, is_del_text=True)
                    parts.append(f'<w:del w:id="{rid}" w:author="{_xml_escape(author)}" w:date="{date_iso}">{run}</w:del>')
            if tag in ("insert", "replace"):
                ins_chunk = "".join(curr_toks[j1:j2])
                if ins_chunk:
                    rid = rev_counter[0]
                    rev_counter[0] += 1
                    run = _run_xml(ins_chunk, bold=bold, color=color, size_hp=size_hp, underline=True)
                    parts.append(f'<w:ins w:id="{rid}" w:author="{_xml_escape(author)}" w:date="{date_iso}">{run}</w:ins>')
    return "".join(parts)


def _para_xml(runs_xml: str, *, style: str | None = None, align: str | None = None, space_before: int = 0, space_after: int = 120, hanging: int = 0) -> str:
    ppr = []
    if style:
        ppr.append(f'<w:pStyle w:val="{style}"/>')
    if align:
        ppr.append(f'<w:jc w:val="{align}"/>')
    if hanging:
        ppr.append(f'<w:ind w:left="{hanging}" w:hanging="{hanging}"/>')
    ppr.append(f'<w:spacing w:before="{space_before}" w:after="{space_after}" w:line="340" w:lineRule="auto"/>')
    return f"<w:p><w:pPr>{''.join(ppr)}</w:pPr>{runs_xml}</w:p>"


def _table_xml(headers: list[str], rows: list[list[str]], caption: str) -> str:
    parts = [
        _para_xml(_run_xml(caption, bold=True, italic=False), space_before=180, space_after=80)
    ]
    ncols = max(len(headers), 1)
    total_twips = 9360  # ~6.5 in content width
    first_w = int(total_twips * 0.30) if ncols > 2 else int(total_twips * 0.5)
    other_w = int((total_twips - first_w) / max(ncols - 1, 1))
    widths = [first_w] + [other_w] * (ncols - 1)

    tbl_pr = (
        "<w:tblPr>"
        '<w:tblW w:w="9360" w:type="dxa"/>'
        "<w:tblBorders>"
        '<w:top w:val="single" w:sz="8" w:space="0" w:color="111111"/>'
        '<w:bottom w:val="single" w:sz="8" w:space="0" w:color="111111"/>'
        '<w:left w:val="none"/><w:right w:val="none"/>'
        '<w:insideH w:val="single" w:sz="4" w:space="0" w:color="D1D5DB"/>'
        '<w:insideV w:val="none"/>'
        "</w:tblBorders>"
        '<w:tblCellMar><w:top w:w="60" w:type="dxa"/><w:bottom w:w="60" w:type="dxa"/>'
        '<w:left w:w="80" w:type="dxa"/><w:right w:w="80" w:type="dxa"/></w:tblCellMar>'
        "</w:tblPr>"
    )
    grid = "<w:tblGrid>" + "".join(f'<w:gridCol w:w="{w}"/>' for w in widths) + "</w:tblGrid>"

    def make_row(cells: list[str], is_header: bool) -> str:
        tcs = []
        for idx in range(ncols):
            val = cells[idx] if idx < len(cells) else ""
            tc_border = '<w:tcBorders><w:bottom w:val="single" w:sz="6" w:space="0" w:color="111111"/></w:tcBorders>' if is_header else ""
            tc_pr = f'<w:tcPr><w:tcW w:w="{widths[idx]}" w:type="dxa"/>{tc_border}</w:tcPr>'
            p = _para_xml(_run_xml(str(val), bold=is_header, size_hp=20), space_before=0, space_after=0)
            tcs.append(f"<w:tc>{tc_pr}{p}</w:tc>")
        tr_pr = "<w:trPr><w:tblHeader/></w:trPr>" if is_header else ""
        return f"<w:tr>{tr_pr}{''.join(tcs)}</w:tr>"

    tr_xml = [make_row(headers, True)] + [make_row(r, False) for r in rows]
    parts.append(f"<w:tbl>{tbl_pr}{grid}{''.join(tr_xml)}</w:tbl>")
    parts.append(_para_xml("", space_before=0, space_after=80))
    return "".join(parts)


def _drawing_run(rel_id: str, doc_pr_id: int, name: str, cx: int, cy: int) -> str:
    return (
        "<w:r><w:drawing>"
        '<wp:inline distT="0" distB="0" distL="0" distR="0">'
        f'<wp:extent cx="{cx}" cy="{cy}"/>'
        f'<wp:docPr id="{doc_pr_id}" name="{_xml_escape(name)}"/>'
        "<wp:cNvGraphicFramePr><a:graphicFrameLocks noChangeAspect=\"1\"/></wp:cNvGraphicFramePr>"
        '<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">'
        "<pic:pic>"
        f'<pic:nvPicPr><pic:cNvPr id="0" name="{_xml_escape(name)}"/><pic:cNvPicPr/></pic:nvPicPr>'
        f'<pic:blipFill><a:blip r:embed="{rel_id}"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>'
        f'<pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="{cx}" cy="{cy}"/></a:xfrm>'
        '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr>'
        "</pic:pic></a:graphicData></a:graphic>"
        "</wp:inline></w:drawing></w:r>"
    )


def build_docx_bytes(data: dict, state: dict, media_dir: str, *, mode: str = "marked", color: str = "1D4ED8") -> bytes:
    """Build a complete .docx in memory and return its bytes."""
    rev_color = _sanitize_hex(color)
    edits = state.get("edits") or {}
    body_parts = []
    media_entries: list[tuple[str, str, bytes]] = []  # (rel_id, archive_path, bytes)
    next_rid = 10
    next_docpr = 1
    rev_counter = [1]

    def get_block_text(block: dict) -> tuple[str, str, str, str]:
        orig = block.get("plainEn", "")
        edit_rec = edits.get(block["id"])
        if edit_rec and isinstance(edit_rec.get("text"), str):
            bcolor = _sanitize_hex(edit_rec.get("color") or rev_color)
            author = str(edit_rec.get("sourceReviewId") or "Revision")
            return orig, edit_rec["text"], bcolor, author
        return orig, orig, rev_color, "Revision"

    for sec in data.get("sections", []):
        for b in sec.get("blocks", []):
            btype = b["type"]
            if btype == "title":
                orig, curr, bcolor, author = get_block_text(b)
                body_parts.append(
                    _para_xml(
                        _diff_runs(orig, curr, mode=mode, color=bcolor, bold=True, size_hp=30, author=author, rev_counter=rev_counter),
                        align="center",
                        space_before=0,
                        space_after=240,
                    )
                )
            elif btype == "h2":
                orig, curr, bcolor, author = get_block_text(b)
                body_parts.append(
                    _para_xml(
                        _diff_runs(orig, curr, mode=mode, color=bcolor, bold=True, size_hp=28, author=author, rev_counter=rev_counter),
                        style="Heading1",
                        space_before=240,
                        space_after=100,
                    )
                )
            elif btype == "h3":
                orig, curr, bcolor, author = get_block_text(b)
                body_parts.append(
                    _para_xml(
                        _diff_runs(orig, curr, mode=mode, color=bcolor, bold=True, size_hp=25, author=author, rev_counter=rev_counter),
                        style="Heading2",
                        space_before=180,
                        space_after=80,
                    )
                )
            elif btype == "paragraph":
                if b.get("heading"):
                    body_parts.append(
                        _para_xml(
                            _run_xml(b["heading"], bold=True, size_hp=26),
                            style="Heading1",
                            space_before=180,
                            space_after=80,
                        )
                    )
                orig, curr, bcolor, author = get_block_text(b)
                curr_lines = curr.split("\n")
                orig_lines = orig.split("\n")
                if len(curr_lines) == 1 and len(orig_lines) == 1:
                    body_parts.append(
                        _para_xml(_diff_runs(orig, curr, mode=mode, color=bcolor, author=author, rev_counter=rev_counter), space_after=140)
                    )
                else:
                    if mode == "clean" or orig == curr:
                        for ln in curr_lines:
                            if ln.strip():
                                body_parts.append(_para_xml(_run_xml(ln), space_after=120))
                    else:
                        for idx, ln in enumerate(curr_lines):
                            o_ln = orig_lines[idx] if idx < len(orig_lines) else ""
                            if ln.strip():
                                body_parts.append(_para_xml(_diff_runs(o_ln, ln, mode=mode, color=bcolor, author=author, rev_counter=rev_counter), space_after=120))
            elif btype == "hypotheses":
                orig, curr, bcolor, author = get_block_text(b)
                orig_lines = [l for l in orig.split("\n") if l.strip()]
                curr_lines = [l for l in curr.split("\n") if l.strip()]
                for idx, ln in enumerate(curr_lines):
                    o_ln = orig_lines[idx] if idx < len(orig_lines) else ""
                    body_parts.append(
                        _para_xml(_diff_runs(o_ln, ln, mode=mode, color=bcolor, author=author, rev_counter=rev_counter), space_after=100)
                    )
            elif btype == "table":
                body_parts.append(_table_xml(b.get("headers", []), b.get("rows", []), b.get("caption_en", "")))
            elif btype == "figure":
                imgs = b.get("images", [])
                max_width_emu = 5400000 if len(imgs) == 1 else 2650000  # ~5.9 in or ~2.9 in side-by-side
                runs = []
                for rel_img in imgs:
                    fn = os.path.basename(rel_img)
                    fpath = os.path.join(media_dir, fn)
                    if not os.path.exists(fpath):
                        continue
                    with open(fpath, "rb") as f:
                        raw = f.read()
                    w, h = _image_dimensions(raw)
                    scale = min(max_width_emu / (w * 9525), 3200000 / (h * 9525))
                    cx = int(w * 9525 * scale)
                    cy = int(h * 9525 * scale)
                    rid = f"rId{next_rid}"
                    next_rid += 1
                    media_entries.append((rid, f"word/media/{fn}", raw))
                    runs.append(_drawing_run(rid, next_docpr, fn, cx, cy))
                    next_docpr += 1
                    if len(imgs) > 1:
                        runs.append(_run_xml("  "))
                if runs:
                    body_parts.append(_para_xml("".join(runs), align="center", space_before=160, space_after=60))
                if b.get("caption_en"):
                    body_parts.append(
                        _para_xml(_run_xml(b["caption_en"], italic=True, size_hp=21), align="center", space_after=160)
                    )

    # References section
    refs = data.get("references", [])
    if refs:
        body_parts.append(
            _para_xml(_run_xml("References", bold=True, size_hp=28), style="Heading1", space_before=280, space_after=120)
        )
        for ref in refs:
            body_parts.append(
                _para_xml(_run_xml(ref, size_hp=22), space_before=0, space_after=80, hanging=720)
            )

    sect_pr = (
        "<w:sectPr>"
        '<w:pgSz w:w="12240" w:h="15840"/>'
        '<w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/>'
        "</w:sectPr>"
    )

    document_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<w:document xmlns:w="{W_NS}" xmlns:r="{R_NS}" xmlns:wp="{WP_NS}" xmlns:a="{A_NS}" xmlns:pic="{PIC_NS}">'
        f"<w:body>{''.join(body_parts)}{sect_pr}</w:body></w:document>"
    )

    styles_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<w:styles xmlns:w="{W_NS}">'
        "<w:docDefaults><w:rPrDefault><w:rPr>"
        '<w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman" w:cs="Times New Roman" w:eastAsia="SimSun"/>'
        '<w:sz w:val="24"/><w:szCs w:val="24"/>'
        "</w:rPr></w:rPrDefault></w:docDefaults>"
        '<w:style w:type="paragraph" w:default="1" w:styleId="Normal">'
        '<w:name w:val="Normal"/></w:style>'
        '<w:style w:type="paragraph" w:styleId="Heading1">'
        '<w:name w:val="heading 1"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/>'
        '<w:pPr><w:keepNext/><w:outlineLvl w:val="0"/></w:pPr>'
        '<w:rPr><w:b/><w:sz w:val="28"/></w:rPr></w:style>'
        '<w:style w:type="paragraph" w:styleId="Heading2">'
        '<w:name w:val="heading 2"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/>'
        '<w:pPr><w:keepNext/><w:outlineLvl w:val="1"/></w:pPr>'
        '<w:rPr><w:b/><w:sz w:val="25"/></w:rPr></w:style>'
        "</w:styles>"
    )

    content_types_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
        '<Default Extension="xml" ContentType="application/xml"/>'
        '<Default Extension="png" ContentType="image/png"/>'
        '<Default Extension="jpeg" ContentType="image/jpeg"/>'
        '<Default Extension="jpg" ContentType="image/jpeg"/>'
        '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>'
        '<Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>'
        "</Types>"
    )

    root_rels_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>'
        "</Relationships>"
    )

    doc_rels = [
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>'
    ]
    for rid, arc_path, _raw in media_entries:
        rel_target = arc_path.replace("word/", "", 1)
        doc_rels.append(
            f'<Relationship Id="{rid}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="{rel_target}"/>'
        )
    doc_rels_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        + "".join(doc_rels)
        + "</Relationships>"
    )

    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", compression=zipfile.ZIP_DEFLATED) as z:
        z.writestr("[Content_Types].xml", content_types_xml)
        z.writestr("_rels/.rels", root_rels_xml)
        z.writestr("word/document.xml", document_xml)
        z.writestr("word/styles.xml", styles_xml)
        z.writestr("word/_rels/document.xml.rels", doc_rels_xml)
        for _rid, arc_path, raw in media_entries:
            z.writestr(arc_path, raw)
    return buf.getvalue()


def _extract_changed_sentences(before: str, after: str) -> tuple[str, str]:
    """Return a concise excerpt focusing on the changed sentences when a paragraph is long."""
    if len(after) <= 420:
        return before, after
    # Split into sentences/lines and keep only sentences that changed
    b_sents = [s.strip() for s in re.split(r"(?<=[.!?])\s+|\n+", before) if s.strip()]
    a_sents = [s.strip() for s in re.split(r"(?<=[.!?])\s+|\n+", after) if s.strip()]
    sm = difflib.SequenceMatcher(None, b_sents, a_sents, autojunk=False)
    b_kept, a_kept = [], []
    for tag, i1, i2, j1, j2 in sm.get_opcodes():
        if tag != "equal":
            b_kept.extend(b_sents[i1:i2])
            a_kept.extend(a_sents[j1:j2])
    if a_kept:
        return " ".join(b_kept), " ".join(a_kept)
    return before, after


def _section_en_label(bid: str, sec_zh: str) -> str:
    """Map block ID / Chinese section label to clean English manuscript section name."""
    if bid == "b-title":
        return "Title"
    if bid == "b-abstract":
        return "Abstract"
    if bid.startswith("b-1-1"):
        return "Section 1.1"
    if bid.startswith("b-1-2"):
        return "Section 1.2"
    if bid.startswith("b-1-3"):
        return "Section 1.3"
    if bid.startswith("b-1-4"):
        return "Section 1.4"
    if bid.startswith("b-1-"):
        return "Introduction"
    if bid.startswith("b-2-"):
        return "Section 2 (Pre-study)"
    if bid.startswith("b-3-1"):
        return "Section 3.1.1"
    if bid.startswith("b-3-2"):
        return "Section 3.1.2"
    if bid.startswith("b-3-3"):
        return "Section 3.1.3"
    if bid.startswith("b-3-4"):
        return "Section 3.1.4"
    if bid.startswith("b-3-5"):
        return "Section 3.2"
    if bid.startswith("b-3-6"):
        return "Section 3.3"
    if bid == "b-4-h":
        return "Section 4 Heading"
    if bid.startswith("b-4-1"):
        return "Section 4.1"
    if bid.startswith("b-4-2"):
        return "Section 4.2"
    if bid.startswith("b-4-3"):
        return "Section 4.2.3"
    if bid.startswith("b-5-"):
        return "Section 5 (General Discussion)"
    if bid.startswith("b-6-"):
        return "Section 6"
    if bid.startswith("b-7-"):
        return "Section 7"
    if bid.startswith("b-8-"):
        return "Section 8 (Limitations and Future Directions)"
    return sec_zh or bid


def _resp_cell_xml(paragraphs_xml: str, width_dxa: int, *, vmerge: str | None = None, align_v: str = "top") -> str:
    vmerge_xml = ""
    if vmerge == "restart":
        vmerge_xml = '<w:vMerge w:val="restart"/>'
    elif vmerge == "continue":
        vmerge_xml = "<w:vMerge/>"
    tc_pr = (
        f"<w:tcPr>"
        f'<w:tcW w:w="{width_dxa}" w:type="dxa"/>'
        f"{vmerge_xml}"
        f'<w:vAlign w:val="{align_v}"/>'
        f"<w:tcMar>"
        f'<w:top w:w="80" w:type="dxa"/><w:bottom w:w="80" w:type="dxa"/>'
        f'<w:left w:w="110" w:type="dxa"/><w:right w:w="110" w:type="dxa"/>'
        f"</w:tcMar>"
        f"</w:tcPr>"
    )
    content = paragraphs_xml if paragraphs_xml else _para_xml("", space_before=0, space_after=0)
    return f"<w:tc>{tc_pr}{content}</w:tc>"


def build_response_docx_bytes(data: dict, state: dict, *, submitted_title: str = "") -> bytes:
    """Generate journal-ready Response to Reviewers (.docx) matching the standard academic table template."""
    manuscript_id = data.get("manuscriptId", "MANUSCRIPT-ID")
    journal_name = (data.get("journalName") or "the journal").strip()
    title = (
        submitted_title.strip()
        or (data.get("manuscriptTitle") or "").strip()
        or "Untitled Manuscript"
    )
    reviews = data.get("reviews", {})
    revisions = state.get("revisions", []) or []
    saved_responses = state.get("responses", {}) or {}
    edits = state.get("edits", {}) or {}

    # Map blockId -> original plainEn
    orig_blocks = {}
    for sec in data.get("sections", []):
        for b in sec.get("blocks", []):
            if b.get("editable"):
                orig_blocks[b["id"]] = b.get("plainEn", "")

    # Collect active (non-reverted) changes per reviewId
    rev_changes_by_cid: dict[str, list[dict]] = {}
    for rev in revisions:
        if rev.get("status") == "reverted":
            continue
        cid = rev.get("reviewId")
        if not cid:
            continue
        active_chgs = [ch for ch in rev.get("changes", []) if ch.get("decision") != "rejected"]
        if active_chgs:
            rev_changes_by_cid[cid] = active_chgs

    # Order reviews: Reviewer 1 (1..26, Language), then Reviewer 2 (1..8)
    def sort_key(item):
        cid, r = item
        rev_ord = 1 if r.get("reviewer") == "R1" else 2
        num_str = str(r.get("num", "")).lstrip("#")
        if num_str.isdigit():
            return (rev_ord, 0, int(num_str))
        return (rev_ord, 1, num_str)

    ordered = sorted(reviews.items(), key=sort_key)

    body_parts = []
    # Cover letter header matching the screenshot template
    body_parts.append(_para_xml(_run_xml("Date ____________________", size_hp=24), space_before=0, space_after=200))
    body_parts.append(
        _para_xml(
            _run_xml(f"Response to Reviewers for Manuscript ID {manuscript_id}", size_hp=24),
            align="center",
            space_before=40,
            space_after=120,
        )
    )
    body_parts.append(
        _para_xml(
            _run_xml(f"entitled \u201c{title}\u201d", size_hp=24),
            align="center",
            space_before=0,
            space_after=240,
        )
    )
    body_parts.append(_para_xml(_run_xml("Dear XXX", size_hp=24), space_before=0, space_after=160))
    body_parts.append(
        _para_xml(
            _run_xml("Thank you for the opportunity to revise our manuscript for ", size_hp=24)
            + _run_xml(journal_name, italic=True, size_hp=24)
            + _run_xml(
                ". We thank both reviewers for their thoughtful comments. The table below lists their comments alongside our responses and the corresponding changes to the manuscript.",
                size_hp=24,
            ),
            space_before=0,
            space_after=160,
        )
    )
    body_parts.append(
        _para_xml(_run_xml("Thank you for considering our revised manuscript.", size_hp=24), space_before=0, space_after=160)
    )
    body_parts.append(_para_xml(_run_xml("Sincerely,", size_hp=24), space_before=0, space_after=160))
    body_parts.append(_para_xml(_run_xml("The Authors", size_hp=24), space_before=0, space_after=240))

    # 4-column table matching screenshot proportions (usable width = 9360 dxa)
    col_w = [1180, 860, 3420, 3900]
    grid_xml = "<w:tblGrid>" + "".join(f'<w:gridCol w:w="{w}"/>' for w in col_w) + "</w:tblGrid>"
    tbl_pr = (
        "<w:tblPr>"
        f'<w:tblW w:w="{sum(col_w)}" w:type="dxa"/>'
        '<w:tblLayout w:type="fixed"/>'
        "<w:tblBorders>"
        '<w:top w:val="single" w:sz="4" w:space="0" w:color="000000"/>'
        '<w:bottom w:val="single" w:sz="4" w:space="0" w:color="000000"/>'
        '<w:left w:val="single" w:sz="4" w:space="0" w:color="000000"/>'
        '<w:right w:val="single" w:sz="4" w:space="0" w:color="000000"/>'
        '<w:insideH w:val="single" w:sz="4" w:space="0" w:color="000000"/>'
        '<w:insideV w:val="single" w:sz="4" w:space="0" w:color="000000"/>'
        "</w:tblBorders>"
        "</w:tblPr>"
    )

    # Header row (bold + underlined, repeats across pages)
    headers = [
        ("Reviewers", "left"),
        ("Item ID", "center"),
        ("Description", "left"),
        ("Response to Reviewer/Changes made", "left"),
    ]
    hdr_cells = []
    for (htxt, halign), w in zip(headers, col_w):
        hp = _para_xml(_run_xml(htxt, bold=True, underline=True, size_hp=22), align=halign, space_before=20, space_after=20)
        hdr_cells.append(_resp_cell_xml(hp, w))
    rows_xml = [f"<w:tr><w:trPr><w:tblHeader/></w:trPr>{''.join(hdr_cells)}</w:tr>"]

    seen_reviewer = set()
    for cid, r in ordered:
        reviewer_code = r.get("reviewer", "R1")
        reviewer_label = "Reviewer 1" if reviewer_code == "R1" else "Reviewer 2"
        is_first_of_rev = reviewer_code not in seen_reviewer
        seen_reviewer.add(reviewer_code)

        # Col 1: Reviewer (vertically merged per reviewer)
        if is_first_of_rev:
            c1 = _resp_cell_xml(
                _para_xml(_run_xml(reviewer_label, bold=True, size_hp=22), space_before=20, space_after=20),
                col_w[0],
                vmerge="restart",
            )
        else:
            c1 = _resp_cell_xml("", col_w[0], vmerge="continue")

        # Col 2: Item ID (centered)
        raw_num = str(r.get("num", "")).lstrip("#")
        c2 = _resp_cell_xml(
            _para_xml(_run_xml(raw_num, size_hp=22), align="center", space_before=20, space_after=20),
            col_w[1],
        )

        # Col 3: Description
        en_desc = (r.get("en") or "").strip()
        sev = r.get("severity", "")
        if reviewer_code == "R1" and sev in ("Major", "Minor") and raw_num != "Language":
            desc_full = f"({sev}) {en_desc}"
        else:
            desc_full = en_desc
        c3 = _resp_cell_xml(
            _para_xml(_run_xml(desc_full, size_hp=21), space_before=20, space_after=40),
            col_w[2],
        )

        # Col 4: Response to Reviewer/Changes made
        resp_paras = []
        custom_resp = (saved_responses.get(cid) or "").strip()
        chgs = rev_changes_by_cid.get(cid, [])

        if custom_resp:
            for idx_p, para_line in enumerate(custom_resp.split("\n")):
                if para_line.strip():
                    resp_paras.append(
                        _para_xml(_run_xml(para_line.strip(), size_hp=21), space_before=20 if idx_p == 0 else 40, space_after=60)
                    )
        elif chgs:
            resp_paras.append(
                _para_xml(
                    _run_xml("Thank you for this helpful comment. We have revised the manuscript accordingly.", size_hp=21),
                    space_before=20,
                    space_after=60,
                )
            )

        if chgs:
            # Show revised locations & concise highlighted excerpts (cap excerpts cleanly when many minor formatting edits)
            locs = []
            for ch in chgs:
                loc = _section_en_label(ch.get("blockId", ""), ch.get("section", ""))
                if loc not in locs:
                    locs.append(loc)
            resp_paras.append(
                _para_xml(
                    _run_xml("Revised location(s): ", bold=True, size_hp=20)
                    + _run_xml(", ".join(locs) + ".", size_hp=20),
                    space_before=20,
                    space_after=40,
                )
            )
            if len(chgs) <= 3:
                for ch in chgs:
                    bid = ch.get("blockId", "")
                    loc = _section_en_label(bid, ch.get("section", ""))
                    before_txt = ch.get("before", orig_blocks.get(bid, ""))
                    after_txt = edits.get(bid, {}).get("text") or ch.get("after", "")
                    b_exc, a_exc = _extract_changed_sentences(before_txt, after_txt)
                    diff_xml = _diff_runs(b_exc, a_exc, mode="marked", color="1D4ED8", size_hp=20)
                    prefix = _run_xml(f"[{loc}] ", bold=True, italic=True, size_hp=20) if len(chgs) > 1 else ""
                    resp_paras.append(
                        _para_xml(prefix + _run_xml("\u201c", size_hp=20) + diff_xml + _run_xml("\u201d", size_hp=20), space_before=20, space_after=60)
                    )

        c4 = _resp_cell_xml("".join(resp_paras), col_w[3])
        rows_xml.append(f"<w:tr>{c1}{c2}{c3}{c4}</w:tr>")

    body_parts.append(f"<w:tbl>{tbl_pr}{grid_xml}{''.join(rows_xml)}</w:tbl>")

    sect_pr = (
        "<w:sectPr>"
        '<w:pgSz w:w="12240" w:h="15840"/>'
        '<w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/>'
        "</w:sectPr>"
    )
    document_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<w:document xmlns:w="{W_NS}" xmlns:r="{R_NS}">'
        f"<w:body>{''.join(body_parts)}{sect_pr}</w:body></w:document>"
    )
    styles_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<w:styles xmlns:w="{W_NS}">'
        "<w:docDefaults><w:rPrDefault><w:rPr>"
        '<w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman" w:cs="Times New Roman" w:eastAsia="SimSun"/>'
        '<w:sz w:val="24"/><w:szCs w:val="24"/>'
        "</w:rPr></w:rPrDefault></w:docDefaults>"
        '<w:style w:type="paragraph" w:default="1" w:styleId="Normal">'
        '<w:name w:val="Normal"/></w:style>'
        "</w:styles>"
    )
    content_types_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
        '<Default Extension="xml" ContentType="application/xml"/>'
        '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>'
        '<Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>'
        "</Types>"
    )
    root_rels_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>'
        "</Relationships>"
    )
    doc_rels_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>'
        "</Relationships>"
    )

    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", compression=zipfile.ZIP_DEFLATED) as z:
        z.writestr("[Content_Types].xml", content_types_xml)
        z.writestr("_rels/.rels", root_rels_xml)
        z.writestr("word/document.xml", document_xml)
        z.writestr("word/styles.xml", styles_xml)
        z.writestr("word/_rels/document.xml.rels", doc_rels_xml)
    return buf.getvalue()
