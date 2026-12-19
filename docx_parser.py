#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Zero-dependency parser for academic manuscripts (.docx/.txt/.md) and peer review reports.

Produces the exact workbench_data.json schema consumed by build_workbench.py and docx_exporter.py.
"""

from __future__ import annotations

import html
import io
import os
import re
import zipfile
import xml.etree.ElementTree as ET
from collections import Counter

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"
NS = {"w": W_NS, "r": R_NS, "a": A_NS}


def _clean_ws(text: str) -> str:
    return re.sub(r"[ \t]+", " ", (text or "").replace("\r\n", "\n").replace("\r", "\n")).strip()


def _extract_docx_elements(raw_bytes: bytes, media_out_dir: str | None = None) -> list[dict]:
    """Extract ordered paragraphs, tables, and embedded images from a .docx binary."""
    elements: list[dict] = []
    with zipfile.ZipFile(io.BytesIO(raw_bytes)) as z:
        # Read relationships to resolve embedded images
        rels: dict[str, str] = {}
        if "word/_rels/document.xml.rels" in z.namelist():
            rel_root = ET.fromstring(z.read("word/_rels/document.xml.rels"))
            for rel in rel_root:
                rid = rel.attrib.get("Id", "")
                target = rel.attrib.get("Target", "")
                if rid and target:
                    rels[rid] = target

        doc_root = ET.fromstring(z.read("word/document.xml"))
        body = doc_root.find("w:body", NS)
        if body is None:
            return elements

        img_counter = 0
        for child in body:
            tag = child.tag.split("}")[-1]
            if tag == "p":
                pstyle = ""
                ppr = child.find("w:pPr", NS)
                if ppr is not None:
                    ps = ppr.find("w:pStyle", NS)
                    if ps is not None:
                        pstyle = ps.attrib.get(f"{{{W_NS}}}val", "")

                # Check for embedded images inside this paragraph
                found_imgs = []
                for blip in child.findall(".//a:blip", NS):
                    embed_rid = blip.attrib.get(f"{{{R_NS}}}embed", "")
                    target = rels.get(embed_rid, "")
                    if target:
                        arc = target if target.startswith("word/") else f"word/{target.lstrip('/')}"
                        if arc in z.namelist():
                            img_counter += 1
                            ext = os.path.splitext(arc)[1].lower() or ".png"
                            fname = f"image{img_counter}{ext}"
                            if media_out_dir:
                                os.makedirs(media_out_dir, exist_ok=True)
                                with open(os.path.join(media_out_dir, fname), "wb") as out_f:
                                    out_f.write(z.read(arc))
                            found_imgs.append(f"media/{fname}")

                # Extract text runs preserving line breaks
                parts = []
                for node in child.iter():
                    nt = node.tag.split("}")[-1]
                    if nt == "t" and node.text:
                        parts.append(node.text)
                    elif nt == "tab":
                        parts.append(" ")
                    elif nt == "br":
                        parts.append("\n")
                text = _clean_ws("".join(parts))

                if found_imgs:
                    elements.append({"kind": "images", "images": found_imgs, "caption": text})
                elif text:
                    elements.append({"kind": "para", "style": pstyle, "text": text})

            elif tag == "tbl":
                rows = []
                for tr in child.findall("w:tr", NS):
                    row = []
                    for tc in tr.findall("w:tc", NS):
                        c_parts = []
                        for p in tc.findall("w:p", NS):
                            pt = "".join(t.text or "" for t in p.findall(".//w:t", NS)).strip()
                            if pt:
                                c_parts.append(pt)
                        row.append(" ".join(c_parts))
                    if any(cell.strip() for cell in row):
                        rows.append(row)
                if rows:
                    elements.append({"kind": "table", "headers": rows[0], "rows": rows[1:]})

    return elements


def _extract_plain_elements(text: str) -> list[dict]:
    elements = []
    text = text.replace("\r\n", "\n").replace("\r", "\n")
    chunks = re.split(r"\n{2,}", text)
    for ch in chunks:
        s = ch.strip()
        if not s:
            continue
        style = ""
        if s.startswith("### "):
            style, s = "Heading3", s[4:].strip()
        elif s.startswith("## "):
            style, s = "Heading2", s[3:].strip()
        elif s.startswith("# "):
            style, s = "Heading1", s[2:].strip()
        elements.append({"kind": "para", "style": style, "text": s})
    return elements


HEADING_NUM_RE = re.compile(r"^(\d+(?:\.\d+)*\.?)\s+([A-Z][^\n]{1,110})$")
KNOWN_H1_RE = re.compile(
    r"^(?:Abstract|Introduction|Background|Literature Review|Method|Methods|Methodology|"
    r"Experiment\s*\d+[^.\n]*|Study\s*\d+[^.\n]*|Results|Discussion|General Discussion|"
    r"Theoretical Implications|Educational Implications|Practical Implications|"
    r"Limitations(?:\s+and\s+Future\s+Directions)?|Conclusion|Conclusions|Acknowledgments?|"
    r"Funding|Data Availability|References|Bibliography)$",
    re.I,
)


def _classify_heading(style: str, text: str) -> int:
    """Return heading level: 1 (h2/section), 2 (h3/subsection), or 0 (normal paragraph)."""
    st = (style or "").lower()
    if len(text) > 140 or text.endswith(".") and not re.match(r"^\d+\.\d*", text):
        # Very long or normal sentence ending with period is usually paragraph
        if not st.startswith("heading"):
            return 0
    if "heading1" in st or st == "heading 1":
        return 1
    if "heading2" in st or st == "heading 2":
        return 1
    if "heading3" in st or st == "heading 3":
        return 2
    if KNOWN_H1_RE.match(text.strip()):
        return 1
    m = HEADING_NUM_RE.match(text.strip())
    if m and len(text) <= 115:
        dots = m.group(1).rstrip(".").count(".")
        return 1 if dots == 0 else 2
    return 0


def parse_manuscript(filename: str, raw_bytes: bytes, media_out_dir: str | None = None) -> dict:
    """Parse a manuscript (.docx/.txt/.md) into structured sections, blocks, tables, figures, and references."""
    ext = os.path.splitext(filename or "")[1].lower()
    if ext == ".docx":
        elements = _extract_docx_elements(raw_bytes, media_out_dir=media_out_dir)
    else:
        txt = raw_bytes.decode("utf-8", errors="replace")
        elements = _extract_plain_elements(txt)

    if not elements:
        raise ValueError("未能从手稿文件中解析出有效正文内容，请检查文件是否为空或加密。")

    sections: list[dict] = []
    references: list[str] = []

    def new_section(sec_id: str, nav: str) -> dict:
        s = {"id": sec_id, "nav": nav, "blocks": []}
        sections.append(s)
        return s

    cur_sec = new_section("sec-0", "标题与摘要")
    title_text = ""
    in_refs = False
    sec_idx = 0
    blk_idx = 0
    tbl_idx = 0
    fig_idx = 0
    pending_table_caption = ""

    for idx, el in enumerate(elements):
        kind = el["kind"]
        if kind == "para":
            txt = el["text"]
            style = el.get("style", "")

            # Skip pure decorative divider lines (e.g., "---------****", "=====")
            if re.fullmatch(r"[\-_*=—–~•·\s]{4,}", txt):
                continue

            if re.match(r"^(?:References|Bibliography)\s*$", txt, re.I):
                in_refs = True
                continue
            if in_refs:
                if len(txt) > 15:
                    references.append(txt)
                continue

            # Detect first meaningful line as Title
            if not title_text and idx <= 2 and len(txt) <= 260 and not txt.lower().startswith("abstract"):
                title_text = txt
                blk_idx += 1
                cur_sec["blocks"].append({
                    "id": "b-title",
                    "type": "title",
                    "en": html.escape(txt),
                    "zh": "",
                    "comments": [],
                    "plainEn": txt,
                    "editable": True,
                })
                continue

            # Skip standalone "Abstract" label (next paragraph becomes b-abstract)
            if re.match(r"^Abstract\s*:?\s*$", txt, re.I):
                continue

            # Capture Table caption right before a table
            if re.match(r"^Table\s+\d+", txt, re.I) and idx + 1 < len(elements) and elements[idx + 1]["kind"] == "table":
                pending_table_caption = txt
                continue

            # Abstract block right after title
            if cur_sec["id"] == "sec-0" and not any(b["id"] == "b-abstract" for b in cur_sec["blocks"]) and len(txt) > 160:
                clean_abs = re.sub(r"^Abstract\s*[:.\-—]\s*", "", txt, flags=re.I)
                cur_sec["blocks"].append({
                    "id": "b-abstract",
                    "type": "paragraph",
                    "heading": "Abstract",
                    "en": html.escape(clean_abs),
                    "zh": "",
                    "comments": [],
                    "plainEn": clean_abs,
                    "editable": True,
                })
                continue

            hlvl = _classify_heading(style, txt)
            if hlvl == 1:
                sec_idx += 1
                nav_short = txt if len(txt) <= 24 else txt[:22] + "…"
                cur_sec = new_section(f"sec-{sec_idx}", nav_short)
                blk_idx += 1
                cur_sec["blocks"].append({
                    "id": f"b-{sec_idx}-h",
                    "type": "h2",
                    "en": html.escape(txt),
                    "zh": "",
                    "comments": [],
                    "plainEn": txt,
                    "editable": True,
                })
            elif hlvl == 2:
                blk_idx += 1
                cur_sec["blocks"].append({
                    "id": f"b-{sec_idx}-h3-{blk_idx}",
                    "type": "h3",
                    "en": html.escape(txt),
                    "zh": "",
                    "comments": [],
                    "plainEn": txt,
                    "editable": True,
                })
            else:
                blk_idx += 1
                cur_sec["blocks"].append({
                    "id": f"b-{sec_idx}-{blk_idx}",
                    "type": "paragraph",
                    "en": html.escape(txt),
                    "zh": "",
                    "comments": [],
                    "plainEn": txt,
                    "editable": True,
                })

        elif kind == "table" and not in_refs:
            tbl_idx += 1
            cur_sec["blocks"].append({
                "id": f"b-tbl-{tbl_idx}",
                "type": "table",
                "caption_en": pending_table_caption or f"Table {tbl_idx}",
                "caption_zh": "",
                "headers": el["headers"],
                "rows": el["rows"],
                "comments": [],
                "editable": False,
            })
            pending_table_caption = ""

        elif kind == "images" and not in_refs:
            fig_idx += 1
            cur_sec["blocks"].append({
                "id": f"b-fig-{fig_idx}",
                "type": "figure",
                "images": el["images"],
                "caption_en": el.get("caption") or f"Figure {fig_idx}",
                "caption_zh": "",
                "comments": [],
                "editable": False,
            })

    # Drop empty initial section if nothing landed in it
    sections = [s for s in sections if s["blocks"]]

    editable_blocks = [b for s in sections for b in s["blocks"] if b.get("editable")]
    return {
        "title": title_text or os.path.splitext(filename)[0],
        "sections": sections,
        "references": references,
        "stats": {
            "sections": len(sections),
            "paragraphs": len(editable_blocks),
            "tables": tbl_idx,
            "figures": fig_idx,
            "references": len(references),
        },
    }


REVIEWER_HDR_RE = re.compile(
    r"^(?:Reviewer\s*#?\s*(\d+)|Comments?\s+from\s+Reviewer\s*#?\s*(\d+)|"
    r"(Editor(?:-in-Chief)?|Associate\s+Editor|Action\s+Editor)\s*(?:Comments?)?)\s*[:：\-—]*\s*$",
    re.I,
)
ITEM_START_RE = re.compile(
    r"^(?:(?:Major|Minor)\s+(?:comment|point|issue)\s*#?\s*(\d+)|"
    r"Comment\s*#?\s*(\d+)|"
    r"(?:\(|\[)?(\d{1,2})(?:\)|\])?[\.\、\)\:]|"
    r"(Language\s+quality)\s*[\.\:])\s*(.*)$",
    re.I,
)
MS_ID_RE = re.compile(r"\b([A-Z]{2,10}(?:-[A-Z0-9]{1,6})?-\d{2,4}-\d{3,6}(?:R\d)?)\b")


def extract_text_from_upload(filename: str, raw_bytes: bytes) -> str:
    ext = os.path.splitext(filename or "")[1].lower()
    if ext == ".docx":
        els = _extract_docx_elements(raw_bytes, media_out_dir=None)
        lines = []
        has_review_table = False
        for el in els:
            if el["kind"] == "table":
                hdrs = [h.lower().strip() for h in el.get("headers", [])]
                if any("review" in h for h in hdrs) and any("desc" in h or "comment" in h or "item" in h for h in hdrs):
                    has_review_table = True
                    # Find column indices
                    c_rev = next((i for i, h in enumerate(hdrs) if "review" in h), 0)
                    c_id = next((i for i, h in enumerate(hdrs) if "item" in h or "id" == h or "no" in h), 1)
                    c_desc = next((i for i, h in enumerate(hdrs) if "desc" in h or "comment" in h), 2)
                    last_rev = ""
                    for row in el.get("rows", []):
                        r_val = row[c_rev].strip() if c_rev < len(row) else ""
                        id_val = row[c_id].strip() if c_id < len(row) else ""
                        d_val = row[c_desc].strip() if c_desc < len(row) else ""
                        if r_val and r_val != last_rev:
                            last_rev = r_val
                            lines.append(r_val)
                        if d_val:
                            if id_val.isdigit():
                                lines.append(f"{id_val}. {d_val}")
                            elif id_val:
                                lines.append(f"{id_val}: {d_val}")
                            else:
                                lines.append(d_val)
        if has_review_table:
            # Prepend MS ID from cover letter paragraphs if present
            for el in els:
                if el["kind"] == "para":
                    m = MS_ID_RE.search(el["text"])
                    if m:
                        lines.insert(0, f"Manuscript ID: {m.group(1)}")
                        break
            return "\n".join(lines)
        return "\n".join(el["text"] for el in els if el["kind"] == "para")
    return raw_bytes.decode("utf-8", errors="replace")


def parse_reviews_text(raw_text: str) -> dict:
    """Parse raw peer-review email or document text into structured review cards."""
    text = (raw_text or "").replace("\r\n", "\n").replace("\r", "\n").strip()
    if not text:
        raise ValueError("请上传审稿意见文件或粘贴审稿意见内容。")

    m_id = MS_ID_RE.search(text)
    detected_id = m_id.group(1) if m_id else ""

    lines = [ln.strip() for ln in text.split("\n")]
    current_rev = "R1"
    current_sev_section = ""
    items: list[dict] = []
    cur_item: dict | None = None

    def flush():
        nonlocal cur_item
        if cur_item and cur_item["en"].strip():
            cur_item["en"] = _clean_ws(cur_item["en"])
            items.append(cur_item)
        cur_item = None

    for ln in lines:
        if not ln:
            continue
        if re.match(r"^(?:Manuscript\s+ID|Date\b|Dear\b|Sincerely\b|Best\s+regards|The\s+Authors|Response\s+to\s+Reviewers|entitled\b)", ln, re.I):
            continue

        # Detect reviewer header
        m_rev = REVIEWER_HDR_RE.match(ln)
        if m_rev:
            flush()
            if m_rev.group(1) or m_rev.group(2):
                num = m_rev.group(1) or m_rev.group(2)
                current_rev = f"R{num}"
            else:
                current_rev = "R1"
            current_sev_section = ""
            continue

        # Detect inline "Reviewer #2: ..."
        m_rev_inline = re.match(r"^Reviewer\s*#?\s*(\d+)\s*[:：]\s*(.+)$", ln, re.I)
        if m_rev_inline and len(ln) < 90:
            flush()
            current_rev = f"R{m_rev_inline.group(1)}"
            current_sev_section = ""
            continue

        # Detect Major/Minor subsection headings
        if re.match(r"^(?:Major\s+(?:Comments?|Points?|Issues?|Concerns?))\s*[:：]?\s*$", ln, re.I):
            flush()
            current_sev_section = "Major"
            continue
        if re.match(r"^(?:Minor\s+(?:Comments?|Points?|Issues?|Concerns?)|Specific\s+Comments?)\s*[:：]?\s*$", ln, re.I):
            flush()
            current_sev_section = "Minor"
            continue

        m_item = ITEM_START_RE.match(ln)
        if m_item:
            flush()
            num_tok = m_item.group(1) or m_item.group(2) or m_item.group(3)
            lang_tok = m_item.group(4)
            rest = (m_item.group(5) or "").strip()
            if lang_tok:
                item_num = "Language"
                rest = f"{lang_tok}. {rest}".strip()
            else:
                item_num = f"#{num_tok}"

            # Detect inline (Major)/(Minor) tag
            sev = current_sev_section or ("R2" if current_rev != "R1" else "Minor")
            if re.match(r"^\(Major\)", rest, re.I) or "major" in ln[:22].lower():
                sev = "Major"
                rest = re.sub(r"^\(Major\)\s*", "", rest, flags=re.I)
            elif re.match(r"^\(Minor\)", rest, re.I):
                sev = "Minor"
                rest = re.sub(r"^\(Minor\)\s*", "", rest, flags=re.I)

            cur_item = {
                "reviewer": "R1" if current_rev == "R1" else "R2",
                "rawReviewer": current_rev,
                "num": item_num,
                "severity": sev,
                "en": rest,
                "zh": "",
                "suggestion": "",
            }
        else:
            if cur_item is not None:
                cur_item["en"] += " " + ln
            elif len(ln) > 35:
                # Paragraph-separated unnumbered review comment
                cur_item = {
                    "reviewer": "R1" if current_rev == "R1" else "R2",
                    "rawReviewer": current_rev,
                    "num": f"#{len([x for x in items if x['rawReviewer'] == current_rev]) + 1}",
                    "severity": current_sev_section or ("R2" if current_rev != "R1" else "Minor"),
                    "en": ln,
                    "zh": "",
                    "suggestion": "请点击「讨论」记录修改思路，或接入 AI 自动生成修改建议与改写段落。",
                }
                flush()

    flush()

    # Deduplicate IDs cleanly
    reviews: dict[str, dict] = {}
    used_ids: set[str] = set()
    for it in items:
        r_prefix = it["reviewer"]
        n_clean = "Lang" if it["num"] == "Language" else it["num"].lstrip("#")
        cid = f"{r_prefix}-{n_clean}"
        suffix = 2
        while cid in used_ids:
            cid = f"{r_prefix}-{n_clean}-{suffix}"
            suffix += 1
        used_ids.add(cid)
        reviews[cid] = {
            "id": cid,
            "reviewer": it["reviewer"],
            "num": it["num"],
            "severity": it["severity"],
            "zh": it["zh"],
            "en": it["en"],
            "suggestion": it["suggestion"],
            "blocks": [],
        }

    r1_n = sum(1 for r in reviews.values() if r["reviewer"] == "R1")
    r2_n = sum(1 for r in reviews.values() if r["reviewer"] == "R2")
    return {
        "manuscriptId": detected_id,
        "reviews": reviews,
        "stats": {"total": len(reviews), "R1": r1_n, "R2": r2_n},
    }


STOPWORDS = {
    "the", "and", "for", "that", "with", "this", "from", "were", "was", "are", "have",
    "been", "not", "but", "their", "they", "which", "would", "could", "should", "into",
    "more", "than", "also", "only", "very", "some", "such", "when", "where", "what",
    "please", "paper", "manuscript", "study", "authors", "author", "comment", "review",
}


def _tokens(text: str) -> Counter:
    words = [w.lower() for w in re.findall(r"[A-Za-z]{4,}", text or "")]
    return Counter(w for w in words if w not in STOPWORDS)


def align_reviews_to_blocks(sections: list[dict], reviews: dict[str, dict]) -> None:
    """Heuristically map each review comment to the most relevant manuscript block(s)."""
    all_blocks = []
    for sec in sections:
        for b in sec["blocks"]:
            if b.get("editable"):
                all_blocks.append((sec, b, _tokens(b.get("plainEn", ""))))

    if not all_blocks:
        return

    for cid, rev in reviews.items():
        en = rev.get("en", "")
        en_l = en.lower()
        scores: list[tuple[float, dict]] = []

        # Direct keyword cues
        quotes = re.findall(r'["\u201c]([^"\u201d]{6,80})["\u201d]', en)
        sec_refs = re.findall(r"\b(?:Section|Sec\.?)\s*(\d+(?:\.\d+)*)", en, re.I)
        r_toks = _tokens(en)

        for sec, b, b_toks in all_blocks:
            score = 0.0
            p_l = (b.get("plainEn") or "").lower()
            sec_nav_l = sec.get("nav", "").lower()

            if "abstract" in en_l and b["id"] == "b-abstract":
                score += 40.0
            if "title" in en_l and b["id"] == "b-title":
                score += 35.0
            if "limitation" in en_l and "limitation" in (sec_nav_l + " " + p_l[:60]):
                score += 25.0
            if ("reference" in en_l or "cited" in en_l) and b["id"] == all_blocks[-1][1]["id"]:
                score += 10.0

            for q in quotes:
                if q.lower() in p_l:
                    score += 50.0

            for sr in sec_refs:
                if sr in sec_nav_l or p_l.startswith(sr):
                    score += 18.0

            # Token overlap
            common = set(r_toks.keys()) & set(b_toks.keys())
            score += sum(min(r_toks[w], b_toks[w]) for w in common) * 1.5
            if score > 0:
                scores.append((score, b))

        scores.sort(key=lambda x: x[0], reverse=True)
        chosen = scores[0][1] if scores else all_blocks[0][1]
        if cid not in chosen["comments"]:
            chosen["comments"].append(cid)
        rev["blocks"] = [chosen["id"]]


def build_project_data(
    ms_filename: str,
    ms_bytes: bytes,
    reviews_text: str,
    media_out_dir: str,
    manuscript_id: str = "",
    journal_name: str = "",
) -> dict:
    """Combine parsed manuscript + parsed reviews into a complete workbench_data.json payload."""
    ms = parse_manuscript(ms_filename, ms_bytes, media_out_dir=media_out_dir)
    rv = parse_reviews_text(reviews_text)
    align_reviews_to_blocks(ms["sections"], rv["reviews"])

    final_id = (manuscript_id or rv["manuscriptId"] or os.path.splitext(ms_filename)[0]).strip()
    return {
        "manuscriptId": final_id,
        "manuscriptTitle": ms["title"],
        "journalName": (journal_name or "Academic Journal").strip(),
        "sourceDocx": ms_filename,
        "sections": ms["sections"],
        "reviews": rv["reviews"],
        "references": ms["references"],
        "uncitedKeys": [],
    }
