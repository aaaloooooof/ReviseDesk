#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Build manuscript_review_reader.html from workbench_data.json + media/.

Clean UX + DX + AX architecture:
- Zero slogans, zero hint text, zero redundant labels.
- Inline manuscript editing with word-level color-tracked diff + instant revert.
- Per-review-card AI chat drawer (proxied via server.py to any OpenAI-compatible relay / Ollama)
  with one-click Copy and one-click Apply to manuscript (color-marked).
- One-click Word (.docx) export: color-marked revision & clean submission draft.
- Deterministic window.ReviewWorkbench API + JSON manifest.
"""

import base64
import html
import json
import os
import re

WORKSPACE = os.path.dirname(os.path.abspath(__file__))
DATA_PATH = os.path.join(WORKSPACE, "workbench_data.json")
MEDIA_DIR = os.path.join(WORKSPACE, "media")
OUT_HTML = os.path.join(WORKSPACE, "manuscript_review_reader.html")


def load_images_base64(media_dir=MEDIA_DIR):
    imgs = {}
    if not media_dir or not os.path.isdir(media_dir):
        return imgs
    for fn in sorted(os.listdir(media_dir)):
        fp = os.path.join(media_dir, fn)
        if not os.path.isfile(fp):
            continue
        ext = "jpeg" if fn.endswith((".jpeg", ".jpg")) else "png"
        with open(fp, "rb") as f:
            imgs["media/" + fn] = f"data:image/{ext};base64," + base64.b64encode(f.read()).decode("ascii")
    return imgs


def normalize_inline_tags(text, reviews):
    def repl(m):
        cls = m.group(1)
        cid = m.group(2)
        c = reviews.get(cid)
        label = f"{c['reviewer']} {c['num']}" if c else m.group(3)
        if label.endswith("Language"):
            label = "R1 Lang"
        rev = "r1" if "tag-r1" in cls else "r2"
        return f"<button type='button' class='pin pin-{rev}' data-cid='{cid}' aria-label='{label}'>{label}</button>"

    return re.sub(
        r"<span class='(tag tag-r[12])' data-cid='([^']+)'>([^<]+)</span>",
        repl,
        text,
    )


def render_note(cid, reviews):
    c = reviews[cid]
    rev = c["reviewer"].lower()
    is_major = c["severity"] == "Major"
    sev_attr = "major" if (is_major or c["reviewer"] == "R2") else "minor"
    title_tok = f"{c['reviewer']} {c['num']}"
    if c["num"] == "Language":
        title_tok = "R1 Language"
    major_pill = "<span class='major-dot'>Major</span>" if is_major else ""
    linked = c.get("blocks") or []
    default_block = linked[0] if linked else ""

    zh_text = (c.get("zh") or "").strip()
    en_text = (c.get("en") or "").strip()
    sug_text = (c.get("suggestion") or "").strip()
    if zh_text:
        body_html = (
            f"<p class='note-zh' lang='zh-CN'>{zh_text}</p>"
            f"<blockquote class='note-en' lang='en'>{html.escape(en_text)}</blockquote>"
        )
    else:
        body_html = f"<p class='note-zh' lang='en' style='font-family:var(--font-serif);font-size:13.2px;line-height:1.6;'>{html.escape(en_text)}</p>"
    fix_html = f"<p class='note-fix' lang='zh-CN' data-role='revision-plan'>{sug_text}</p>" if sug_text else ""

    return (
        f"<article class='note note-{rev}' id='note-{cid}' "
        f"data-review-id='{cid}' data-reviewer='{c['reviewer']}' "
        f"data-severity='{sev_attr}' data-done='false' data-default-block='{default_block}'>"
        f"<header class='note-head'>"
        f"<div class='note-id'><strong>{title_tok}</strong>{major_pill}</div>"
        f"<div class='note-tools'>"
        f"<button type='button' class='note-q-btn' data-queue-toggle='{cid}' aria-pressed='false'>+ 待改</button>"
        f"<button type='button' class='note-chat-btn' data-open-chat='{cid}' aria-expanded='false'>讨论</button>"
        f"<input type='checkbox' class='note-check' data-cid='{cid}' aria-label='Mark {title_tok} resolved'>"
        f"</div>"
        f"</header>"
        f"{body_html}"
        f"{fix_html}"
        f"<div class='chat-drawer' data-chat-drawer='{cid}' hidden></div>"
        f"</article>"
    )


def render_block(block, imgs, reviews, show_draft_todo=False):
    btype = block["type"]
    bid = block["id"]
    cids = block.get("comments", [])
    revs = " ".join(sorted({reviews[c]["reviewer"] for c in cids}))
    has_c = "annotated" if cids else "plain"
    c_attr = " ".join(cids)
    editable = bool(block.get("editable"))
    edit_bar = (
        f"<div class='blk-bar' data-blk-bar='{bid}'>"
        f"<span class='blk-rev-tag' data-rev-tag='{bid}' hidden></span>"
        f"<button type='button' class='blk-btn blk-acc' data-accept-block='{bid}' hidden title='同意此修改'>✓</button>"
        f"<button type='button' class='blk-btn blk-rej' data-reject-block='{bid}' hidden title='拒绝并还原'>×</button>"
        f"<button type='button' class='blk-btn' data-edit-block='{bid}'>编辑</button>"
        f"</div>"
        if editable else ""
    )

    if btype == "title":
        todos = block.get("todos") or []
        todo_html = (
            "<details class='draft-todo'>"
            f"<summary>TO BE COMPLETED ({len(todos)})</summary><ul>"
            + "".join(f"<li>{html.escape(t)}</li>" for t in todos)
            + "</ul></details>"
            if (show_draft_todo and todos) else ""
        )
        zh_html = f"<p class='title-zh zh' lang='zh-CN'>{block['zh']}</p>" if block.get("zh") else ""
        main = (
            f"{edit_bar}"
            f"<h1 class='title-en editable-target' data-block-text='{bid}' lang='en'>{block['en']}</h1>"
            f"{zh_html}"
            f"{todo_html}"
        )
    elif btype == "h2":
        zh_h = f"<p class='h2-zh zh' lang='zh-CN'>{block['zh']}</p>" if block.get("zh") else ""
        main = (
            f"{edit_bar}"
            f"<h2 class='h2-en editable-target' data-block-text='{bid}' lang='en'>{block['en']}</h2>"
            f"{zh_h}"
        )
    elif btype == "h3":
        zh_h = f"<p class='h3-zh zh' lang='zh-CN'>{block['zh']}</p>" if block.get("zh") else ""
        main = (
            f"{edit_bar}"
            f"<h3 class='h3-en editable-target' data-block-text='{bid}' lang='en'>{block['en']}</h3>"
            f"{zh_h}"
        )
    elif btype == "hypotheses":
        en = normalize_inline_tags(block["en"], reviews)
        zh_h = f"<div class='zh' lang='zh-CN'>{block['zh']}</div>" if block.get("zh") else ""
        main = (
            f"{edit_bar}"
            f"<div class='hyp'>"
            f"<div class='en editable-target' data-block-text='{bid}' lang='en'>{en}</div>"
            f"{zh_h}"
            f"</div>"
        )
    elif btype == "figure":
        img_tags = "".join(
            f"<img src='{imgs[src]}' alt='{html.escape(block['caption_en'])}' loading='lazy'>"
            for src in block["images"]
            if src in imgs
        )
        grid_cls = "fig-grid n-2" if len(block["images"]) == 2 else "fig-grid n-1"
        zh_h = f"<p class='fig-zh zh' lang='zh-CN'>{block['caption_zh']}</p>" if block.get("caption_zh") else ""
        main = (
            f"<figure class='fig'>"
            f"<div class='{grid_cls}'>{img_tags}</div>"
            f"<figcaption lang='en'>{block['caption_en']}</figcaption>"
            f"{zh_h}"
            f"</figure>"
        )
    elif btype == "table":
        ths = "".join(f"<th scope='col'>{h}</th>" for h in block["headers"])
        trs = "".join(
            "<tr>" + "".join(f"<td>{cell}</td>" for cell in row) + "</tr>"
            for row in block["rows"]
        )
        zh_h = f"<div class='tbl-zh zh' lang='zh-CN'>{block['caption_zh']}</div>" if block.get("caption_zh") else ""
        main = (
            f"<div class='tbl-block'>"
            f"<div class='tbl-cap' lang='en'>{block['caption_en']}</div>"
            f"{zh_h}"
            f"<div class='tbl-scroll'><table class='tbl'><thead><tr>{ths}</tr></thead><tbody>{trs}</tbody></table></div>"
            f"</div>"
        )
    else:
        sub = f"<h3 class='sub-label'>{block['heading']}</h3>" if block.get("heading") else ""
        en = normalize_inline_tags(block["en"], reviews)
        zh_h = f"<div class='zh' lang='zh-CN'>{block['zh']}</div>" if block.get("zh") else ""
        main = (
            f"{edit_bar}{sub}"
            f"<div class='en editable-target' data-block-text='{bid}' lang='en'>{en}</div>"
            f"{zh_h}"
        )

    notes_html = "".join(render_note(cid, reviews) for cid in cids)
    has_major = any(reviews[c]["severity"] == "Major" or reviews[c]["reviewer"] == "R2" for c in cids)
    return (
        f"<div class='row {has_c}' id='{bid}' data-block='{bid}' "
        f"data-editable='{'true' if editable else 'false'}' data-edited='false' "
        f"data-comments='{c_attr}' data-reviewers='{revs}' "
        f"data-has-major='{'true' if has_major else 'false'}'>"
        f"<div class='paper-col'>{main}</div>"
        f"<aside class='margin-col' aria-label='Reviewer notes'>{notes_html}</aside>"
        f"</div>"
    )


def build_html():
    with open(DATA_PATH, "r", encoding="utf-8") as f:
        data = json.load(f)
    page = build_html_from_data(data, media_dir=MEDIA_DIR, api_prefix="", back_href="", show_draft_todo=True)
    with open(OUT_HTML, "w", encoding="utf-8") as f:
        f.write(page)
    print(f"Built workbench HTML: {OUT_HTML} ({os.path.getsize(OUT_HTML):,} bytes)")
    return page


def build_html_from_data(data, media_dir=MEDIA_DIR, api_prefix="", back_href="", show_draft_todo=False):
    imgs = load_images_base64(media_dir)
    manuscript_id = data.get("manuscriptId", "MANUSCRIPT")
    reviews = data.get("reviews", {})
    all_sections = data.get("sections", [])
    refs = data.get("references", [])
    uncited_keys = data.get("uncitedKeys", [])

    r1_count = sum(1 for v in reviews.values() if v["reviewer"] == "R1")
    r2_count = sum(1 for v in reviews.values() if v["reviewer"] == "R2")
    major_count = sum(1 for v in reviews.values() if v["severity"] == "Major" or v["reviewer"] == "R2")
    total_count = len(reviews)

    toc_links = []
    sections_html = []
    manifest_blocks = {}
    rendered_cids = set()

    for sec in all_sections:
        sec_r1, sec_r2 = 0, 0
        blocks_html = []
        for b in sec["blocks"]:
            for cid in b.get("comments", []):
                rendered_cids.add(cid)
                if reviews[cid]["reviewer"] == "R1":
                    sec_r1 += 1
                else:
                    sec_r2 += 1
            blocks_html.append(render_block(b, imgs, reviews, show_draft_todo=show_draft_todo))
            if b.get("editable"):
                manifest_blocks[b["id"]] = {
                    "id": b["id"],
                    "section": sec["nav"],
                    "type": b["type"],
                    "plainEn": b["plainEn"],
                    "comments": b.get("comments", []),
                }

        cnts = ""
        if sec_r1:
            cnts += f"<span class='cnt cnt-r1'>{sec_r1}</span>"
        if sec_r2:
            cnts += f"<span class='cnt cnt-r2'>{sec_r2}</span>"
        toc_links.append(
            f"<a href='#{sec['id']}' class='toc-link' data-toc-sec='{sec['id']}'><span>{sec['nav']}</span>"
            f"<span class='toc-cnts'>{cnts}</span></a>"
        )
        sections_html.append(
            f"<section class='sec' id='{sec['id']}' data-section='{sec['id']}'>"
            + "".join(blocks_html)
            + "</section>"
        )

    # References section
    ref_items = []
    for ref in refs:
        flagged = any(ref.startswith(k) for k in uncited_keys)
        cls = "ref-item ref-flag" if flagged else "ref-item"
        ref_items.append(f"<li class='{cls}' lang='en'>{html.escape(ref)}</li>")

    ref_note_cid = "R1-25" if ("R1-25" in reviews and "R1-25" not in rendered_cids) else ""
    if refs or ref_note_cid:
        ref_cnts = "<span class='cnt cnt-r1'>1</span>" if ref_note_cid else ""
        ref_note_html = render_note(ref_note_cid, reviews) if ref_note_cid else ""
        ref_row_cls = "row annotated" if ref_note_cid else "row plain"
        toc_links.append(
            f"<a href='#sec-refs' class='toc-link' data-toc-sec='sec-refs'><span>参考文献</span>"
            f"<span class='toc-cnts'>{ref_cnts}</span></a>"
        )
        sections_html.append(
            "<section class='sec' id='sec-refs' data-section='sec-refs'>"
            f"<div class='{ref_row_cls}' id='b-refs' data-block='b-refs' data-editable='false' "
            f"data-comments='{ref_note_cid}' data-reviewers='{'R1' if ref_note_cid else ''}' data-has-major='false'>"
            "<div class='paper-col'>"
            "<h2 class='h2-en' lang='en'>References</h2>"
            "<p class='h2-zh zh' lang='zh-CN'>参考文献</p>"
            f"<details class='refs-box'><summary>References ({len(refs)})</summary>"
            f"<ol class='ref-list'>{''.join(ref_items)}</ol>"
            "</details></div>"
            f"<aside class='margin-col' aria-label='Reviewer notes'>{ref_note_html}</aside>"
            "</div></section>"
        )

    back_link_html = (
        f"<a href='{html.escape(back_href)}' class='back-hub-link' title='返回项目中心'>← 所有项目</a>"
        if back_href else ""
    )
    needs_enrich = bool(reviews) and all(not (r.get("zh") or "").strip() for r in reviews.values())
    enrich_pill_html = (
        "<button type='button' class='enrich-pill' id='btn-enrich' title='点击复制口令，在左侧发送给 AI 补全双语对照与修改建议'>发「精读」补全双语</button>"
        if needs_enrich else ""
    )
    api_prefix_js = json.dumps(api_prefix)
    local_key_js = json.dumps(f"revisedesk_v2_{manuscript_id}_{api_prefix or 'root'}")

    idx_chips = []
    for cid, rev in reviews.items():
        rcls = "chip-r1" if rev["reviewer"] == "R1" else "chip-r2"
        mcls = " is-major" if rev["severity"] == "Major" else ""
        lbl = f"{rev['reviewer']} {rev['num']}"
        if rev["num"] == "Language":
            lbl = "R1 Lang"
        idx_chips.append(
            f"<button type='button' class='idx-chip {rcls}{mcls}' data-jump='{cid}'>{lbl}</button>"
        )

    manifest = {
        "manuscript_id": data["manuscriptId"],
        "counts": {"total": total_count, "R1": r1_count, "R2": r2_count, "major": major_count},
        "blocks": manifest_blocks,
        "reviews": {
            cid: {
                "id": cid,
                "reviewer": r["reviewer"],
                "num": r["num"],
                "severity": r["severity"],
                "blocks": r.get("blocks", []),
            }
            for cid, r in reviews.items()
        },
    }
    manifest_json = json.dumps(manifest, ensure_ascii=False).replace("</", "<\\/")

    page = f"""<!DOCTYPE html>
<html lang="zh-CN">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<title>{html.escape(manuscript_id)}</title>
<style>
  :root {{
    --bg: #f5f4f0;
    --sheet: #ffffff;
    --ink: #17191c;
    --ink-2: #4b5563;
    --ink-3: #6b7280;
    --line: #e5e7eb;
    --line-soft: #f1f2f4;

    --r1: #b91c1c;
    --r1-soft: #fff1f2;
    --r1-hl: #ffedd5;
    --r1-ul: #ea580c;

    --r2: #1d4ed8;
    --r2-soft: #eff6ff;
    --r2-hl: #dbeafe;
    --r2-ul: #2563eb;

    --fix-bg: #f0fdf4;
    --fix-bar: #16a34a;
    --fix-ink: #14532d;

    --rev-ink: #1d4ed8;
    --rev-bg: rgba(29, 78, 216, 0.11);

    --font-serif: Georgia, Cambria, "Times New Roman", serif;
    --font-sans: -apple-system, BlinkMacSystemFont, "PingFang SC", "Hiragino Sans GB", "Microsoft YaHei", "Segoe UI", sans-serif;
    --font-mono: ui-monospace, SFMono-Regular, Menlo, monospace;
  }}

  * {{ box-sizing: border-box; }}
  html {{ scroll-behavior: smooth; }}
  body {{
    margin: 0;
    background: var(--bg);
    color: var(--ink);
    font-family: var(--font-sans);
    line-height: 1.65;
    -webkit-font-smoothing: antialiased;
  }}

  /* Slim Top Bar */
  .bar {{
    position: sticky;
    top: 0;
    z-index: 60;
    background: rgba(255, 255, 255, .95);
    backdrop-filter: blur(8px);
    border-bottom: 1px solid var(--line);
  }}
  .bar-inner {{
    max-width: 1520px;
    margin: 0 auto;
    padding: 8px 20px;
    display: flex;
    flex-wrap: wrap;
    align-items: center;
    justify-content: space-between;
    gap: 10px;
  }}
  .bar-meta {{
    display: flex;
    align-items: center;
    gap: 8px;
    font-size: 13px;
    font-weight: 700;
    letter-spacing: .2px;
  }}
  .counter, .edit-pill, .save-state, .queue-pill {{
    font-variant-numeric: tabular-nums;
    font-size: 12px;
    font-weight: 600;
    padding: 2px 8px;
    border-radius: 999px;
  }}
  .counter {{ color: var(--fix-ink); background: var(--fix-bg); }}
  .back-hub-link {{
    display: inline-flex;
    align-items: center;
    padding: 3px 8px;
    border-radius: 6px;
    border: 1px solid var(--line);
    background: #fff;
    color: var(--ink-2);
    font-size: 12px;
    font-weight: 600;
    text-decoration: none;
  }}
  .back-hub-link:hover {{ color: var(--ink); border-color: #cbd5e1; background: #f8fafc; }}
  .edit-pill {{
    appearance: none;
    border: 1px solid var(--rev-ink);
    color: var(--rev-ink);
    background: var(--rev-bg);
    cursor: pointer;
    font-family: var(--font-sans);
  }}
  .edit-pill:hover {{ opacity: .88; }}
  .edit-pill.has-pending {{
    border-color: #7c3aed;
    color: #6d28d9;
    background: rgba(124, 58, 237, 0.10);
  }}
  .queue-pill {{
    appearance: none;
    border: 1px solid #f59e0b;
    background: #fffbeb;
    color: #b45309;
    cursor: pointer;
    font-family: var(--font-sans);
  }}
  .queue-pill:hover {{ background: #fef3c7; }}
  .enrich-pill {{
    appearance: none;
    border: 1px solid #8b5cf6;
    background: #f5f3ff;
    color: #6d28d9;
    font: 600 12px/1 var(--font-sans);
    padding: 4px 10px;
    border-radius: 999px;
    cursor: pointer;
  }}
  .enrich-pill:hover {{ background: #ede9fe; }}
  .save-state {{ color: var(--ink-3); font-weight: 500; padding: 2px 4px; }}

  .bar-actions {{
    display: flex;
    flex-wrap: wrap;
    align-items: center;
    gap: 7px;
  }}
  .seg {{
    display: inline-flex;
    background: var(--line-soft);
    padding: 2px;
    border-radius: 7px;
    gap: 2px;
  }}
  .seg button, .tog, .act-btn {{
    appearance: none;
    border: 1px solid transparent;
    background: transparent;
    color: var(--ink-2);
    font: 600 12.5px/1 var(--font-sans);
    padding: 6px 10px;
    border-radius: 6px;
    cursor: pointer;
    white-space: nowrap;
    display: inline-flex;
    align-items: center;
    gap: 5px;
  }}
  .seg button:hover, .tog:hover, .act-btn:hover {{ color: var(--ink); }}
  .seg button[aria-current="true"] {{
    background: #fff;
    color: var(--ink);
    box-shadow: 0 1px 2px rgba(0, 0, 0, .08);
  }}
  .seg button[data-filter="R1"][aria-current="true"] {{ color: var(--r1); }}
  .seg button[data-filter="R2"][aria-current="true"] {{ color: var(--r2); }}
  .tog, .act-btn {{
    border-color: var(--line);
    background: #fff;
  }}
  .tog[aria-pressed="true"] {{
    background: var(--ink);
    color: #fff;
    border-color: var(--ink);
  }}
  .act-primary {{
    background: var(--ink);
    color: #fff;
    border-color: var(--ink);
  }}
  .act-primary:hover {{ color: #fff; opacity: .9; }}

  .dot {{
    width: 7px;
    height: 7px;
    border-radius: 50%;
    background: #d1d5db;
    flex-shrink: 0;
  }}
  .dot.ok {{ background: #16a34a; }}

  /* Anchored Popovers */
  .pop-wrap {{ position: relative; }}
  .popover {{
    position: absolute;
    top: calc(100% + 6px);
    right: 0;
    z-index: 80;
    background: #fff;
    border: 1px solid var(--line);
    border-radius: 10px;
    box-shadow: 0 12px 32px rgba(0, 0, 0, .12);
    padding: 12px;
    min-width: 310px;
  }}
  .popover.pop-left {{ right: auto; left: 0; }}
  .q-list {{
    list-style: none;
    margin: 0 0 10px;
    padding: 0;
    max-height: 240px;
    overflow-y: auto;
    display: flex;
    flex-direction: column;
    gap: 6px;
  }}
  .q-item {{
    display: flex;
    align-items: flex-start;
    justify-content: space-between;
    gap: 8px;
    padding: 7px 9px;
    border-radius: 6px;
    background: var(--line-soft);
    font-size: 12px;
    line-height: 1.45;
  }}
  .q-item-main {{ flex: 1; min-width: 0; cursor: pointer; }}
  .q-item-id {{ font-weight: 700; color: var(--ink); }}
  .q-item-note {{ color: var(--ink-2); margin-top: 2px; word-break: break-word; }}
  .q-item-rm {{
    appearance: none;
    border: none;
    background: transparent;
    color: var(--ink-3);
    font-size: 14px;
    line-height: 1;
    cursor: pointer;
    padding: 2px 4px;
  }}
  .q-item-rm:hover {{ color: var(--r1); }}
  .q-actions {{ display: flex; justify-content: flex-end; gap: 6px; }}

  /* Revision & Archive Popover */
  .popover.pop-rev {{ width: 410px; max-width: calc(100vw - 32px); padding: 10px 12px; }}
  .rev-tabs {{
    display: flex;
    gap: 4px;
    border-bottom: 1px solid var(--line);
    padding-bottom: 8px;
    margin-bottom: 8px;
  }}
  .rev-tab {{
    appearance: none;
    border: 1px solid transparent;
    background: transparent;
    color: var(--ink-2);
    font: 600 12px/1 var(--font-sans);
    padding: 5px 10px;
    border-radius: 6px;
    cursor: pointer;
  }}
  .rev-tab[aria-selected="true"] {{
    background: var(--ink);
    color: #fff;
  }}
  .rev-body {{
    max-height: 440px;
    overflow-y: auto;
    display: flex;
    flex-direction: column;
    gap: 10px;
  }}
  .rev-empty {{ font-size: 12px; color: var(--ink-3); padding: 14px 4px; text-align: center; }}
  .rev-card {{
    border: 1px solid var(--line);
    border-radius: 8px;
    padding: 9px 10px;
    background: #fafafa;
  }}
  .rev-card-head {{
    display: flex;
    align-items: center;
    justify-content: space-between;
    gap: 8px;
  }}
  .rev-card.is-open .rev-card-head {{ margin-bottom: 7px; }}
  .rev-card-toggle {{
    flex: 1;
    min-width: 0;
    appearance: none;
    border: none;
    background: transparent;
    padding: 2px 0;
    display: flex;
    align-items: center;
    gap: 6px;
    font: 700 12.5px/1.3 var(--font-sans);
    color: var(--ink);
    text-align: left;
    cursor: pointer;
  }}
  .rev-card-toggle:hover {{ opacity: .82; }}
  .rev-caret {{
    font-size: 10px;
    color: var(--ink-3);
    width: 11px;
    flex-shrink: 0;
    transition: transform .12s ease;
  }}
  .rev-card.is-open .rev-caret {{ transform: rotate(90deg); }}
  .rev-card-cnt {{
    font-size: 11px;
    font-weight: 600;
    color: var(--ink-3);
    flex-shrink: 0;
  }}
  .rev-card:not(.is-open) .rev-chg-list {{ display: none; }}
  .rev-next-btn {{
    appearance: none;
    border: 1px solid #7c3aed;
    background: #fff;
    color: #6d28d9;
    font: 600 12px/1 var(--font-sans);
    padding: 3px 8px;
    border-radius: 999px;
    cursor: pointer;
  }}
  .rev-next-btn:hover {{ background: rgba(124, 58, 237, 0.10); }}
  .rev-card-title {{
    display: flex;
    align-items: center;
    gap: 6px;
    font-size: 12.5px;
    font-weight: 700;
    color: var(--ink);
    min-width: 0;
  }}
  .rev-dot {{
    width: 9px;
    height: 9px;
    border-radius: 50%;
    flex-shrink: 0;
  }}
  .rev-card-acts {{ display: flex; gap: 5px; flex-shrink: 0; }}
  .rev-mini-btn {{
    appearance: none;
    border: 1px solid var(--line);
    background: #fff;
    color: var(--ink-2);
    font: 600 11px/1 var(--font-sans);
    padding: 4px 8px;
    border-radius: 5px;
    cursor: pointer;
  }}
  .rev-mini-btn.icon-btn {{
    width: 24px;
    height: 24px;
    padding: 0;
    display: inline-flex;
    align-items: center;
    justify-content: center;
    border-color: transparent;
    background: transparent;
    color: var(--ink-3);
    border-radius: 6px;
  }}
  .rev-mini-btn.icon-btn:hover {{
    background: #f1f5f9;
    color: var(--ink);
  }}
  .rev-mini-btn.icon-btn.danger:hover {{
    background: #fef2f2;
    color: #b91c1c;
    border-color: #fecaca;
  }}
  .rev-mini-btn:hover {{ color: var(--ink); border-color: #cbd5e1; }}
  .rev-mini-btn.ok {{ background: var(--fix-bar); border-color: var(--fix-bar); color: #fff; }}
  .rev-mini-btn.danger {{ color: var(--r1); border-color: #fecaca; background: var(--r1-soft); }}
  .rev-chg-list {{
    list-style: none;
    margin: 0;
    padding: 0;
    display: flex;
    flex-direction: column;
    gap: 4px;
  }}
  .rev-chg {{
    display: flex;
    align-items: center;
    justify-content: space-between;
    gap: 6px;
    padding: 5px 7px;
    background: #fff;
    border: 1px solid var(--line-soft);
    border-radius: 6px;
    font-size: 11.8px;
  }}
  .rev-chg[data-dec="accepted"] {{ opacity: .68; }}
  .rev-chg[data-dec="rejected"] {{ opacity: .45; text-decoration: line-through; }}
  .rev-chg-jump {{
    flex: 1;
    min-width: 0;
    appearance: none;
    border: none;
    background: transparent;
    text-align: left;
    cursor: pointer;
    padding: 0;
    font: 12px/1.35 var(--font-sans);
    color: var(--ink);
    display: flex;
    flex-direction: column;
    gap: 1px;
  }}
  .rev-chg-jump:hover .rev-chg-snip {{ text-decoration: underline; }}
  .rev-chg-loc {{ font-size: 10.8px; font-weight: 700; color: var(--ink-3); }}
  .rev-chg-snip {{
    font-family: var(--font-mono);
    font-size: 11.3px;
    white-space: nowrap;
    overflow: hidden;
    text-overflow: ellipsis;
  }}
  .rev-chg-btns {{ display: inline-flex; gap: 3px; flex-shrink: 0; }}
  .dec-btn {{
    appearance: none;
    width: 22px;
    height: 22px;
    border-radius: 5px;
    border: 1px solid var(--line);
    background: #fff;
    font: 700 12px/1 var(--font-sans);
    cursor: pointer;
    color: var(--ink-2);
    display: inline-flex;
    align-items: center;
    justify-content: center;
  }}
  .dec-btn.yes:hover, .dec-btn.yes[aria-pressed="true"] {{
    background: var(--fix-bar);
    border-color: var(--fix-bar);
    color: #fff;
  }}
  .dec-btn.no:hover, .dec-btn.no[aria-pressed="true"] {{
    background: var(--r1);
    border-color: var(--r1);
    color: #fff;
  }}
  .card-rev-strip {{
    margin-top: 8px;
    padding: 8px 10px;
    border: 1px solid var(--line);
    border-radius: 6px;
    background: #fafafa;
    display: flex;
    flex-direction: column;
    gap: 6px;
  }}
  .card-rev-chips {{ display: flex; flex-wrap: wrap; gap: 4px; }}
  .card-rev-chip {{
    appearance: none;
    border: 1px solid var(--line);
    background: #fff;
    font: 600 11px/1.2 var(--font-sans);
    padding: 3px 7px;
    border-radius: 4px;
    cursor: pointer;
    color: var(--ink);
  }}
  .card-rev-chip:hover {{ border-color: var(--ink); }}

  .popover.menu-sm {{ min-width: 220px; padding: 6px; }}
  .menu-item {{
    width: 100%;
    text-align: left;
    appearance: none;
    border: none;
    background: transparent;
    padding: 8px 10px;
    border-radius: 6px;
    font: 600 12.5px/1.3 var(--font-sans);
    color: var(--ink);
    cursor: pointer;
    display: flex;
    align-items: center;
    justify-content: space-between;
    gap: 8px;
  }}
  .menu-item:hover {{ background: var(--line-soft); }}
  .menu-sep {{ height: 1px; background: var(--line); margin: 4px 6px; }}
  .menu-swatch {{
    width: 10px;
    height: 10px;
    border-radius: 50%;
    background: var(--rev-ink);
  }}

  .cfg-presets {{
    display: flex;
    flex-wrap: wrap;
    gap: 5px;
    margin-bottom: 10px;
  }}
  .cfg-presets button {{
    appearance: none;
    border: 1px solid var(--line);
    background: var(--line-soft);
    color: var(--ink-2);
    font: 600 11.5px/1 var(--font-sans);
    padding: 5px 8px;
    border-radius: 5px;
    cursor: pointer;
  }}
  .cfg-presets button:hover {{ color: var(--ink); border-color: #cbd5e1; }}
  .cfg-field {{ margin-bottom: 8px; }}
  .cfg-field label {{
    display: block;
    font-size: 11.5px;
    font-weight: 600;
    color: var(--ink-2);
    margin-bottom: 3px;
  }}
  .cfg-field input, .cfg-field select {{
    width: 100%;
    padding: 6px 8px;
    border: 1px solid var(--line);
    border-radius: 6px;
    font: 12.5px/1.3 var(--font-mono);
    color: var(--ink);
    background: #fff;
  }}
  .cfg-row {{ display: flex; gap: 6px; align-items: center; }}
  .cfg-row input {{ flex: 1; min-width: 0; }}
  .cfg-colors {{
    display: flex;
    align-items: center;
    gap: 8px;
    margin: 10px 0 6px;
  }}
  .cfg-colors span {{ font-size: 11.5px; font-weight: 600; color: var(--ink-2); }}
  .swatch {{
    width: 20px;
    height: 20px;
    border-radius: 50%;
    border: 2px solid transparent;
    cursor: pointer;
    padding: 0;
  }}
  .swatch[aria-pressed="true"] {{
    outline: 2px solid var(--ink);
    outline-offset: 2px;
  }}
  .cfg-status {{
    font-size: 11.5px;
    color: var(--ink-2);
    margin-top: 6px;
    min-height: 16px;
  }}
  .cfg-status.err {{ color: var(--r1); }}
  .cfg-status.ok {{ color: var(--fix-ink); }}

  /* Collapsible Index Drawer */
  .idx-panel {{
    display: none;
    border-top: 1px solid var(--line);
    background: #fafafa;
  }}
  #app[data-show-index="true"] .idx-panel {{ display: block; }}
  .idx-inner {{
    max-width: 1520px;
    margin: 0 auto;
    padding: 10px 20px;
    display: flex;
    flex-wrap: wrap;
    gap: 5px;
  }}
  .idx-chip {{
    font: 600 11.5px/1 var(--font-sans);
    padding: 5px 8px;
    border-radius: 5px;
    border: 1px solid var(--line);
    background: #fff;
    cursor: pointer;
  }}
  .chip-r1 {{ color: #c2410c; border-color: #fed7aa; background: #fff7ed; }}
  .chip-r1.is-major {{ color: var(--r1); border-color: #fca5a5; background: var(--r1-soft); }}
  .chip-r2 {{ color: var(--r2); border-color: #bfdbfe; background: var(--r2-soft); }}
  .idx-chip[data-done="true"] {{ opacity: .4; text-decoration: line-through; }}

  /* Layout Shell */
  .shell {{
    max-width: 1620px;
    margin: 18px auto 64px;
    padding: 0 12px;
    display: grid;
    grid-template-columns: 172px minmax(0, 1fr);
    gap: 16px;
    align-items: start;
  }}

  /* Minimal TOC Sidebar */
  .toc {{
    position: sticky;
    top: 62px;
    max-height: 760px;
    overflow-y: auto;
    display: flex;
    flex-direction: column;
    gap: 2px;
  }}
  .toc-link {{
    display: flex;
    align-items: center;
    justify-content: space-between;
    gap: 6px;
    padding: 6px 9px;
    border-radius: 6px;
    font-size: 12.5px;
    color: var(--ink-2);
    text-decoration: none;
  }}
  .toc-link:hover {{ background: rgba(0, 0, 0, .04); color: var(--ink); }}
  .toc-cnts {{ display: inline-flex; gap: 3px; flex-shrink: 0; }}
  .cnt {{
    font-size: 10.5px;
    font-weight: 700;
    padding: 1px 5px;
    border-radius: 999px;
    font-variant-numeric: tabular-nums;
  }}
  .cnt-r1 {{ background: var(--r1-soft); color: var(--r1); }}
  .cnt-r2 {{ background: var(--r2-soft); color: var(--r2); }}

  /* Continuous Editorial Paper + Aligned Right Margin */
  .doc {{ display: flex; flex-direction: column; }}
  .sec {{ scroll-margin-top: 68px; }}
  .row {{
    display: grid;
    grid-template-columns: minmax(0, 1fr) 360px;
    gap: 16px;
    align-items: stretch;
  }}
  .paper-col {{
    position: relative;
    background: var(--sheet);
    padding: 14px 20px;
    border-left: 1px solid var(--line);
    border-right: 1px solid var(--line);
  }}
  .sec:first-child .row:first-child .paper-col {{
    padding-top: 32px;
    border-top: 1px solid var(--line);
    border-radius: 10px 10px 0 0;
  }}
  .sec:last-child .row:last-child .paper-col {{
    padding-bottom: 36px;
    border-bottom: 1px solid var(--line);
    border-radius: 0 0 10px 10px;
  }}
  .row.annotated .paper-col {{ box-shadow: inset 3px 0 0 #d1d5db; }}
  .row[data-edited="true"] .paper-col {{ box-shadow: inset 3.5px 0 0 var(--item-ink, var(--rev-ink)); }}
  .row[data-pending="true"] .paper-col {{ padding-top: 36px; }}
  .row.row-focus .paper-col {{ box-shadow: inset 3.5px 0 0 var(--r2); background: #fafcff; }}

  /* Hover Edit Bar */
  .blk-bar {{
    position: absolute;
    top: 8px;
    right: 12px;
    display: flex;
    align-items: center;
    gap: 4px;
    opacity: 0;
    transition: opacity .12s ease;
    z-index: 4;
  }}
  .paper-col:hover .blk-bar,
  .row[data-pending="true"] .blk-bar,
  .paper-col:focus-within .blk-bar {{ opacity: 1; }}
  .blk-rev-tag {{
    display: inline-flex;
    align-items: center;
    gap: 4px;
    font: 700 10.5px/1 var(--font-sans);
    padding: 4px 7px;
    border-radius: 999px;
    color: var(--item-ink, var(--rev-ink));
    background: var(--item-bg, var(--rev-bg));
  }}
  .blk-btn {{
    appearance: none;
    border: 1px solid var(--line);
    background: rgba(255, 255, 255, .95);
    color: var(--ink-2);
    font: 600 11px/1 var(--font-sans);
    padding: 4px 7px;
    border-radius: 5px;
    cursor: pointer;
  }}
  .blk-btn:hover {{ color: var(--ink); border-color: #cbd5e1; }}
  .blk-acc {{ color: var(--fix-ink); border-color: #86efac; background: var(--fix-bg); font-weight: 700; }}
  .blk-acc:hover {{ background: var(--fix-bar); color: #fff; border-color: var(--fix-bar); }}
  .blk-rej {{ color: var(--r1); border-color: #fecaca; background: var(--r1-soft); font-weight: 700; }}
  .blk-rej:hover {{ background: var(--r1); color: #fff; border-color: var(--r1); }}
  .blk-revert {{ color: var(--item-ink, var(--rev-ink)); border-color: var(--item-ink, var(--rev-ink)); background: var(--item-bg, var(--rev-bg)); }}

  /* Inline Editor */
  .inline-editor {{
    display: flex;
    flex-direction: column;
    gap: 8px;
    margin-bottom: 6px;
  }}
  .inline-editor textarea {{
    width: 100%;
    min-height: 92px;
    padding: 10px 12px;
    border: 1.5px solid var(--rev-ink);
    border-radius: 7px;
    font-family: var(--font-serif);
    font-size: 15.5px;
    line-height: 1.7;
    color: var(--ink);
    background: #fff;
    resize: vertical;
  }}
  .inline-editor-actions {{
    display: flex;
    align-items: center;
    gap: 6px;
  }}
  .inline-editor-actions button {{
    appearance: none;
    border: 1px solid var(--line);
    background: #fff;
    color: var(--ink-2);
    font: 600 12px/1 var(--font-sans);
    padding: 6px 11px;
    border-radius: 6px;
    cursor: pointer;
  }}
  .inline-editor-actions button.btn-save {{
    background: var(--rev-ink);
    border-color: var(--rev-ink);
    color: #fff;
  }}

  /* Diff Highlighting (Word Track Changes style: struck deletions + colored insertions) */
  .diff-ins {{
    color: var(--item-ink, var(--rev-ink));
    background: var(--item-bg, var(--rev-bg));
    border-bottom: 1.5px solid var(--item-ink, var(--rev-ink));
    border-radius: 2px;
    padding: 0 2px;
    transition: box-shadow .2s ease;
  }}
  .diff-del {{
    color: var(--item-ink, var(--rev-ink));
    text-decoration: line-through;
    text-decoration-thickness: 1.5px;
    opacity: .68;
    margin: 0 2px;
    padding: 0 1px;
    border-radius: 2px;
    transition: box-shadow .2s ease;
  }}
  .diff-ins.diff-pulse, .diff-del.diff-pulse {{
    box-shadow: 0 0 0 3px var(--item-ink, var(--rev-ink));
    opacity: 1;
  }}
  .prop-ellipsis {{ color: var(--ink-3); margin-right: 4px; }}
  .edited-pins {{
    display: inline-flex;
    flex-wrap: wrap;
    gap: 3px;
    margin-left: 6px;
    vertical-align: 1px;
  }}

  /* Editorial Typography */
  .title-en {{
    font-family: var(--font-serif);
    font-size: 25px;
    line-height: 1.3;
    margin: 0 0 8px;
    letter-spacing: -.01em;
    padding-right: 48px;
  }}
  .title-zh {{ margin: 0; font-size: 15.5px; font-weight: 500; color: var(--ink-2); }}
  .draft-todo {{ margin-top: 14px; font-size: 12px; color: var(--ink-3); }}
  .draft-todo summary {{ cursor: pointer; font-weight: 600; }}
  .draft-todo ul {{ margin: 6px 0 0; padding-left: 18px; }}
  .draft-todo li {{ margin-bottom: 2px; }}

  .h2-en {{
    font-family: var(--font-serif);
    font-size: 19px;
    margin: 18px 0 2px;
    padding-top: 16px;
    padding-right: 48px;
    border-top: 1px solid var(--line-soft);
  }}
  .h2-zh {{ margin: 0; font-size: 13.5px; color: var(--ink-3); font-weight: 600; }}
  .h3-en {{ font-family: var(--font-serif); font-size: 16px; margin: 10px 0 2px; padding-right: 48px; }}
  .h3-zh {{ margin: 0; font-size: 13px; color: var(--ink-3); font-weight: 600; }}
  .sub-label {{
    font-size: 11.5px;
    font-weight: 700;
    text-transform: uppercase;
    letter-spacing: .08em;
    color: var(--ink-3);
    margin: 6px 0 6px;
  }}

  .en {{
    font-family: var(--font-serif);
    font-size: 16px;
    line-height: 1.75;
    color: var(--ink);
    text-align: justify;
    text-justify: inter-word;
    hyphens: auto;
  }}
  .zh {{
    margin-top: 8px;
    padding-left: 12px;
    border-left: 2px solid var(--line);
    font-size: 14.2px;
    line-height: 1.8;
    color: var(--ink-2);
    text-align: justify;
  }}
  .hyp {{
    padding: 14px 16px;
    background: #fcfbf7;
    border-left: 3px solid #d97706;
    border-radius: 0 6px 6px 0;
  }}

  /* Inline Highlights & Pins */
  mark.hl-r1 {{
    background: var(--r1-hl);
    color: inherit;
    padding: 0 2px;
    border-bottom: 1.5px solid var(--r1-ul);
    border-radius: 2px;
    cursor: pointer;
  }}
  mark.hl-r2 {{
    background: var(--r2-hl);
    color: inherit;
    padding: 0 2px;
    border-bottom: 1.5px solid var(--r2-ul);
    border-radius: 2px;
    cursor: pointer;
  }}
  mark.hl-active {{ outline: 2px solid var(--ink); outline-offset: 1px; }}
  .pin {{
    appearance: none;
    display: inline-block;
    font: 700 10.5px/1.3 var(--font-sans);
    padding: 1px 5px;
    margin-left: 3px;
    border-radius: 4px;
    border: 1px solid transparent;
    vertical-align: 1px;
    cursor: pointer;
  }}
  .pin-r1 {{ background: var(--r1-soft); color: var(--r1); border-color: #fecaca; }}
  .pin-r2 {{ background: var(--r2-soft); color: var(--r2); border-color: #bfdbfe; }}

  /* Figures & Tables */
  .fig {{ margin: 4px 0; }}
  .fig-grid {{
    display: grid;
    gap: 10px;
    justify-items: center;
    align-items: center;
    padding: 10px;
    background: #fafafa;
    border: 1px solid var(--line);
    border-radius: 6px;
  }}
  .fig-grid.n-2 {{ grid-template-columns: 1fr 1fr; }}
  .fig img {{ max-width: 100%; max-height: 280px; height: auto; display: block; }}
  .fig figcaption {{ margin-top: 7px; font-family: var(--font-serif); font-size: 13.5px; font-weight: 600; }}
  .fig-zh {{ margin: 2px 0 0; font-size: 12.8px; color: var(--ink-3); border-left: none; padding-left: 0; }}

  .tbl-block {{ margin: 4px 0; }}
  .tbl-cap {{ font-family: var(--font-serif); font-size: 14px; font-weight: 700; }}
  .tbl-zh {{ font-size: 12.5px; color: var(--ink-3); margin: 2px 0 8px; border-left: none; padding-left: 0; }}
  .tbl-scroll {{ overflow-x: auto; }}
  .tbl {{ width: 100%; border-collapse: collapse; font-size: 12.8px; font-variant-numeric: tabular-nums; }}
  .tbl th, .tbl td {{ padding: 6px 9px; border-bottom: 1px solid var(--line); text-align: left; white-space: nowrap; }}
  .tbl thead th {{ border-top: 2px solid var(--ink); border-bottom: 1.5px solid var(--ink); font-weight: 700; }}

  .refs-box summary {{ cursor: pointer; font-size: 13.5px; font-weight: 600; color: var(--ink-2); padding: 6px 0; }}
  .ref-list {{ padding-left: 20px; margin: 8px 0 0; display: flex; flex-direction: column; gap: 5px; }}
  .ref-item {{ font-family: var(--font-serif); font-size: 12.8px; line-height: 1.5; color: var(--ink-2); padding: 2px 6px; border-radius: 4px; }}
  .ref-flag {{ background: #fffbeb; border-left: 2px solid #d97706; color: var(--ink); }}

  /* Right Margin: Reviewer Notes + Per-Card Chat Drawer */
  .margin-col {{
    display: flex;
    flex-direction: column;
    gap: 10px;
    padding: 10px 0;
    align-self: start;
  }}
  .note {{
    background: var(--sheet);
    border: 1px solid var(--line);
    border-left: 3.5px solid var(--r1-ul);
    border-radius: 8px;
    padding: 12px 14px;
    scroll-margin-top: 76px;
    transition: box-shadow .15s ease, opacity .15s ease;
  }}
  .note-r1[data-severity="major"] {{ border-left-color: var(--r1); }}
  .note-r2 {{ border-left-color: var(--r2); }}
  .note[data-done="true"] {{ opacity: .45; }}
  .note.pulse {{ box-shadow: 0 0 0 2.5px var(--r1-ul); }}
  .note-r2.pulse {{ box-shadow: 0 0 0 2.5px var(--r2); }}

  .note-head {{
    display: flex;
    align-items: center;
    justify-content: space-between;
    gap: 8px;
    margin-bottom: 7px;
  }}
  .note-id {{ display: flex; align-items: center; gap: 6px; font-size: 12.5px; letter-spacing: .2px; }}
  .note-r1 .note-id strong {{ color: var(--r1); }}
  .note-r2 .note-id strong {{ color: var(--r2); }}
  .major-dot {{
    font-size: 10.5px;
    font-weight: 700;
    color: var(--r1);
    background: var(--r1-soft);
    padding: 1px 6px;
    border-radius: 4px;
  }}
  .note-tools {{ display: flex; align-items: center; gap: 5px; }}
  .note-q-btn, .note-chat-btn {{
    appearance: none;
    border: 1px solid var(--line);
    background: #fff;
    color: var(--ink-2);
    font: 600 11.5px/1 var(--font-sans);
    padding: 4px 8px;
    border-radius: 5px;
    cursor: pointer;
  }}
  .note-q-btn:hover, .note-chat-btn:hover {{ color: var(--ink); border-color: #cbd5e1; }}
  .note-q-btn[aria-pressed="true"] {{
    background: #fffbeb;
    color: #b45309;
    border-color: #f59e0b;
  }}
  .note-chat-btn[aria-expanded="true"] {{
    background: var(--ink);
    color: #fff;
    border-color: var(--ink);
  }}
  .note-chat-btn.has-msgs {{ border-color: var(--rev-ink); color: var(--rev-ink); }}
  .note-chat-btn.has-msgs[aria-expanded="true"] {{ color: #fff; }}
  .note-check {{ width: 15px; height: 15px; cursor: pointer; accent-color: var(--fix-bar); flex-shrink: 0; }}
  .note-zh {{ margin: 0 0 8px; font-size: 13.4px; line-height: 1.62; color: var(--ink); }}
  .note-en {{
    margin: 0 0 9px;
    padding: 0 0 0 10px;
    border-left: 2px solid var(--line);
    font-family: var(--font-serif);
    font-size: 12.2px;
    line-height: 1.52;
    color: var(--ink-3);
  }}
  .note-fix {{
    margin: 0;
    padding: 7px 10px;
    background: var(--fix-bg);
    border-left: 2.5px solid var(--fix-bar);
    border-radius: 0 5px 5px 0;
    font-size: 12.6px;
    line-height: 1.58;
    color: var(--fix-ink);
  }}

  /* Per-Card Chat Drawer */
  .chat-drawer {{
    margin-top: 10px;
    padding-top: 10px;
    border-top: 1px solid var(--line);
    display: flex;
    flex-direction: column;
    gap: 8px;
  }}
  .chat-drawer[hidden] {{ display: none; }}
  .chat-top {{
    display: flex;
    align-items: center;
    justify-content: space-between;
    gap: 6px;
  }}
  .chat-target {{
    flex: 1;
    min-width: 0;
    font: 11.5px/1.2 var(--font-sans);
    padding: 4px 6px;
    border: 1px solid var(--line);
    border-radius: 5px;
    background: #fafafa;
    color: var(--ink-2);
  }}
  .chat-clear {{
    appearance: none;
    border: none;
    background: transparent;
    color: var(--ink-3);
    font: 600 11px/1 var(--font-sans);
    cursor: pointer;
    padding: 3px 5px;
  }}
  .chat-clear:hover {{ color: var(--r1); }}

  .chat-msgs {{
    display: flex;
    flex-direction: column;
    gap: 7px;
    max-height: 320px;
    overflow-y: auto;
  }}
  .chat-msg {{
    padding: 8px 10px;
    border-radius: 7px;
    font-size: 12.5px;
    line-height: 1.55;
    white-space: pre-wrap;
    word-break: break-word;
  }}
  .chat-msg.user {{
    background: var(--line-soft);
    color: var(--ink);
    align-self: flex-end;
    max-width: 92%;
  }}
  .chat-msg.assistant {{
    background: #f8fafc;
    border: 1px solid var(--line);
    color: var(--ink);
  }}
  .chat-msg.error {{
    background: var(--r1-soft);
    border: 1px solid #fecaca;
    color: var(--r1);
  }}

  /* Structured Proposal Card inside Chat */
  .prop-box {{
    margin-top: 7px;
    padding: 9px 10px;
    background: #fff;
    border: 1px solid var(--line);
    border-left: 3px solid var(--rev-ink);
    border-radius: 6px;
  }}
  .prop-sum {{
    font-size: 11.8px;
    font-weight: 700;
    color: var(--ink);
    margin-bottom: 5px;
  }}
  .prop-diff {{
    font-family: var(--font-serif);
    font-size: 12.6px;
    line-height: 1.6;
    color: var(--ink);
    white-space: pre-wrap;
    max-height: 180px;
    overflow-y: auto;
    padding: 6px 8px;
    background: #fafafa;
    border-radius: 4px;
    margin-bottom: 7px;
  }}
  .prop-actions {{ display: flex; gap: 6px; }}
  .prop-actions button {{
    appearance: none;
    border: 1px solid var(--line);
    background: #fff;
    color: var(--ink-2);
    font: 600 11.5px/1 var(--font-sans);
    padding: 5px 9px;
    border-radius: 5px;
    cursor: pointer;
  }}
  .prop-actions button:hover {{ color: var(--ink); border-color: #cbd5e1; }}
  .prop-actions button.btn-apply {{
    background: var(--rev-ink);
    border-color: var(--rev-ink);
    color: #fff;
  }}
  .prop-actions button.btn-apply.applied {{
    background: var(--fix-bar);
    border-color: var(--fix-bar);
  }}

  .chat-form {{
    display: flex;
    flex-direction: column;
    gap: 6px;
  }}
  .chat-form textarea {{
    width: 100%;
    min-height: 54px;
    padding: 7px 9px;
    border: 1px solid var(--line);
    border-radius: 6px;
    font: 12.5px/1.45 var(--font-sans);
    color: var(--ink);
    resize: vertical;
  }}
  .chat-form textarea:focus {{ outline: none; border-color: var(--rev-ink); }}
  .chat-form-bar {{ display: flex; justify-content: flex-end; gap: 6px; }}
  .chat-form-bar button {{
    appearance: none;
    border: 1px solid var(--line);
    background: #fff;
    color: var(--ink-2);
    font: 600 12px/1 var(--font-sans);
    padding: 6px 11px;
    border-radius: 6px;
    cursor: pointer;
  }}
  .chat-form-bar button.btn-send {{
    background: var(--ink);
    border-color: var(--ink);
    color: #fff;
  }}
  .chat-form-bar button:disabled {{ opacity: .45; cursor: not-allowed; }}

  /* Attribute-driven State on #app */
  #app[data-show-zh="false"] .zh {{ display: none; }}
  #app[data-show-rev-en="false"] .note-en {{ display: none; }}
  #app[data-only-annotated="true"] .row.plain {{ display: none; }}
  #app[data-only-annotated="true"][data-filter="R1"] .row:not([data-reviewers~="R1"]) {{ display: none; }}
  #app[data-only-annotated="true"][data-filter="R2"] .row:not([data-reviewers~="R2"]) {{ display: none; }}
  #app[data-only-annotated="true"][data-filter="major"] .row:not([data-has-major="true"]) {{ display: none; }}
  #app[data-only-annotated="true"] .row.annotated .paper-col {{
    border-top: 1px solid var(--line);
    border-bottom: 1px solid var(--line);
    border-radius: 8px;
    margin-bottom: 10px;
  }}
  #app[data-filter="R1"] .note:not([data-reviewer="R1"]) {{ display: none; }}
  #app[data-filter="R2"] .note:not([data-reviewer="R2"]) {{ display: none; }}
  #app[data-filter="major"] .note:not([data-severity="major"]) {{ display: none; }}

  @media (max-width: 1140px) {{
    .shell {{ grid-template-columns: 1fr; padding: 0 10px; }}
    .toc {{ display: none; }}
    .row {{ grid-template-columns: minmax(0, 1fr) 300px; gap: 12px; }}
    .paper-col {{ padding: 12px 14px; }}
  }}
  @media (max-width: 700px) {{
    .row {{ grid-template-columns: 1fr; gap: 0; }}
    .margin-col {{ padding: 6px 0 14px; }}
    .fig-grid.n-2 {{ grid-template-columns: 1fr; }}
  }}

  /* Anchored First-Time Guided Tour */
  .tour-help-btn {{
    width: 26px;
    height: 26px;
    padding: 0;
    border-radius: 999px;
    border: 1px solid var(--line);
    background: #fff;
    color: var(--ink-2);
    font: 700 12.5px/1 var(--font-sans);
    display: inline-flex;
    align-items: center;
    justify-content: center;
    cursor: pointer;
  }}
  .tour-help-btn:hover {{ color: var(--ink); border-color: #cbd5e1; background: #f8fafc; }}
  .tour-ring {{
    position: fixed;
    z-index: 900;
    pointer-events: none;
    border-radius: 8px;
    box-shadow: 0 0 0 9999px rgba(15, 23, 42, .42), 0 0 0 2.5px #2563eb, 0 0 0 6px rgba(37, 99, 235, .24);
    transition: top .22s ease, left .22s ease, width .22s ease, height .22s ease;
  }}
  .tour-card {{
    position: fixed;
    z-index: 910;
    width: 300px;
    background: #fff;
    border: 1px solid rgba(24, 24, 27, .12);
    border-radius: 12px;
    padding: 15px 16px 14px;
    box-shadow: 0 18px 44px -12px rgba(15, 23, 42, .28);
    color: var(--ink);
    transition: top .22s ease, left .22s ease;
  }}
  .tour-arrow {{
    position: absolute;
    width: 10px;
    height: 10px;
    background: #fff;
    border-left: 1px solid rgba(24, 24, 27, .12);
    border-top: 1px solid rgba(24, 24, 27, .12);
    transform: rotate(45deg);
  }}
  .tour-card[data-side="bottom"] .tour-arrow {{ top: -6px; }}
  .tour-card[data-side="top"] .tour-arrow {{ bottom: -6px; transform: rotate(225deg); }}
  .tour-card[data-side="left"] .tour-arrow {{ right: -6px; transform: rotate(135deg); }}
  .tour-card[data-side="right"] .tour-arrow {{ left: -6px; transform: rotate(-45deg); }}
  .tour-top {{
    display: flex;
    align-items: center;
    justify-content: space-between;
    margin-bottom: 6px;
  }}
  .tour-step-lbl {{
    font-size: 11px;
    font-weight: 700;
    color: #2563eb;
    background: #eff6ff;
    padding: 2px 7px;
    border-radius: 999px;
  }}
  .tour-skip {{
    appearance: none;
    border: none;
    background: transparent;
    color: var(--ink-3);
    font: 600 11.5px/1 var(--font-sans);
    cursor: pointer;
    padding: 2px 4px;
  }}
  .tour-skip:hover {{ color: var(--ink); }}
  .tour-title {{
    margin: 0 0 5px;
    font-size: 14px;
    font-weight: 700;
    color: var(--ink);
  }}
  .tour-body {{
    margin: 0 0 12px;
    font-size: 12.5px;
    line-height: 1.58;
    color: var(--ink-2);
  }}
  .tour-foot {{
    display: flex;
    align-items: center;
    justify-content: space-between;
    gap: 8px;
  }}
  .tour-dots {{ display: flex; gap: 4px; }}
  .tour-dot {{ width: 5px; height: 5px; border-radius: 50%; background: #d4d4d8; }}
  .tour-dot.active {{ width: 14px; border-radius: 999px; background: var(--ink); }}
  .tour-btns {{ display: flex; gap: 6px; }}
  .tour-btn {{
    appearance: none;
    border: 1px solid var(--line);
    background: #fff;
    color: var(--ink-2);
    font: 600 12px/1 var(--font-sans);
    padding: 6px 11px;
    border-radius: 6px;
    cursor: pointer;
  }}
  .tour-btn:hover {{ color: var(--ink); border-color: #cbd5e1; }}
  .tour-btn-next {{
    background: var(--ink);
    border-color: var(--ink);
    color: #fff;
  }}
  .tour-btn-next:hover {{ background: #27272a; border-color: #27272a; color: #fff; }}
</style>
</head>
<body>
<div id="app" data-filter="all" data-show-zh="true" data-show-rev-en="true" data-only-annotated="false" data-show-index="false">
<header class="bar">
  <div class="bar-inner">
    <div class="bar-meta">
      {back_link_html}
      <span>{html.escape(manuscript_id)}</span>
      <span class="counter" id="counter" aria-live="polite">0 / {total_count}</span>
      {enrich_pill_html}
      <div class="pop-wrap">
        <button type="button" class="edit-pill" id="edit-count" aria-expanded="false" hidden>修订 0</button>
        <div class="popover pop-left pop-rev" id="pop-revs" role="dialog" aria-label="修订与归档" hidden>
          <div class="rev-tabs" role="tablist">
            <button type="button" class="rev-tab" data-rev-tab="pending" role="tab" aria-selected="true">待审 0</button>
            <button type="button" class="rev-tab" data-rev-tab="archived" role="tab" aria-selected="false">归档 0</button>
          </div>
          <div class="rev-body" id="rev-body"></div>
        </div>
      </div>
      <button type="button" class="rev-next-btn" id="btn-next-pending" hidden>下一条 ↓</button>
      <div class="pop-wrap">
        <button type="button" class="queue-pill" id="btn-queue" aria-expanded="false" hidden>待改 0</button>
        <div class="popover pop-left" id="pop-queue" role="dialog" aria-label="待改清单" hidden>
          <ul class="q-list" id="q-list"></ul>
          <div class="q-actions">
            <button type="button" class="act-btn" id="btn-queue-clear">清空</button>
            <button type="button" class="act-btn act-primary" id="btn-queue-copy">复制指令</button>
          </div>
        </div>
      </div>
      <span class="save-state" id="save-state" aria-live="polite"></span>
    </div>
    <div class="bar-actions">
      <div class="seg" role="group" aria-label="Filter reviews">
        <button type="button" data-filter="all" aria-current="true">全部 {total_count}</button>
        <button type="button" data-filter="R1" aria-current="false">R1 {r1_count}</button>
        <button type="button" data-filter="R2" aria-current="false">R2 {r2_count}</button>
        <button type="button" data-filter="major" aria-current="false">Major {major_count}</button>
      </div>
      <button type="button" class="tog" data-toggle="show-zh" aria-pressed="true">译文</button>
      <button type="button" class="tog" data-toggle="show-rev-en" aria-pressed="true">审稿原文</button>
      <button type="button" class="tog" data-toggle="only-annotated" aria-pressed="false">仅批注</button>
      <button type="button" class="tog" data-toggle="show-index" aria-pressed="false">索引</button>

      <div class="pop-wrap">
        <button type="button" class="act-btn" id="btn-model-cfg" aria-expanded="false">
          <span class="dot" id="model-dot"></span>模型
        </button>
        <div class="popover" id="pop-model" role="dialog" aria-label="模型与标色设置" hidden>
          <div class="cfg-presets">
            <button type="button" data-preset="ollama">Ollama 本地</button>
            <button type="button" data-preset="lmstudio">LM Studio</button>
            <button type="button" data-preset="deepseek">DeepSeek</button>
            <button type="button" data-preset="openai">OpenAI / 中转站</button>
          </div>
          <div class="cfg-field">
            <label for="cfg-url">Base URL</label>
            <input id="cfg-url" type="url" placeholder="http://127.0.0.1:11434/v1">
          </div>
          <div class="cfg-field">
            <label for="cfg-key">API Key</label>
            <input id="cfg-key" type="password" placeholder="Ollama 可留空">
          </div>
          <div class="cfg-field">
            <label for="cfg-model">Model</label>
            <div class="cfg-row">
              <input id="cfg-model" type="text" list="cfg-model-list" placeholder="如 gpt-4o / qwen2.5:14b">
              <button type="button" class="act-btn" id="btn-fetch-models">拉取</button>
            </div>
            <datalist id="cfg-model-list"></datalist>
          </div>
          <div class="cfg-colors" role="group" aria-label="改动标色">
            <span>标色</span>
            <button type="button" class="swatch" data-color="#1d4ed8" style="background:#1d4ed8" aria-label="蓝色" aria-pressed="true"></button>
            <button type="button" class="swatch" data-color="#b91c1c" style="background:#b91c1c" aria-label="红色" aria-pressed="false"></button>
            <button type="button" class="swatch" data-color="#15803d" style="background:#15803d" aria-label="绿色" aria-pressed="false"></button>
            <button type="button" class="swatch" data-color="#7c3aed" style="background:#7c3aed" aria-label="紫色" aria-pressed="false"></button>
          </div>
          <div class="cfg-status" id="cfg-status" aria-live="polite"></div>
        </div>
      </div>

      <div class="pop-wrap">
        <button type="button" class="act-btn act-primary" id="btn-export" aria-expanded="false">导出 Word</button>
        <div class="popover menu-sm" id="pop-export" role="menu" hidden>
          <button type="button" class="menu-item" data-export="track" role="menuitem">
            <span>Word 修订版（含删除线）</span>
            <span class="menu-swatch"></span>
          </button>
          <button type="button" class="menu-item" data-export="marked" role="menuitem">
            <span>标色修订版（无删除线）</span>
          </button>
          <button type="button" class="menu-item" data-export="clean" role="menuitem">
            <span>干净终稿版 (.docx)</span>
          </button>
          <div class="menu-sep" role="separator"></div>
          <button type="button" class="menu-item" data-export="response" role="menuitem">
            <span>审稿意见回复表 (.docx)</span>
          </button>
        </div>
      </div>
      <button type="button" class="tour-help-btn" id="btn-tour-replay" title="快速操作引导" aria-label="快速操作引导">?</button>
    </div>
  </div>
  <div class="idx-panel" aria-label="Review index">
    <div class="idx-inner">{"".join(idx_chips)}</div>
  </div>
</header>

<div class="shell">
  <nav class="toc" aria-label="Sections">
    {"".join(toc_links)}
  </nav>
  <main class="doc">
    {"".join(sections_html)}
  </main>
</div>
</div>

<script type="application/json" id="workbench-manifest">{manifest_json}</script>
<script>
(function () {{
  const API_BASE = {api_prefix_js};
  const LOCAL_KEY = {local_key_js};
  const app = document.getElementById('app');
  const counterEl = document.getElementById('counter');
  const editCountEl = document.getElementById('edit-count');
  const saveStateEl = document.getElementById('save-state');
  const manifest = JSON.parse(document.getElementById('workbench-manifest').textContent);

  const origHtmlMap = new Map();
  document.querySelectorAll('[data-block-text]').forEach(el => {{
    origHtmlMap.set(el.dataset.blockText, el.innerHTML);
  }});

  let hasServer = false;
  let saveTimer = null;
  let lastServerVersion = 0;
  let savingInFlight = false;
  const state = {{
    edits: {{}},
    done: {{}},
    chats: {{}},
    queue: [],
    revisions: [],
    settings: {{
      baseUrl: 'http://127.0.0.1:11434/v1',
      apiKey: '',
      model: '',
      revisionColor: '#1d4ed8'
    }}
  }};

  const PALETTE = ['#7c3aed', '#1d4ed8', '#0f766e', '#b45309', '#be185d', '#4338ca', '#c2410c', '#0369a1'];
  let activeRevTab = 'pending';
  const expandedRevIds = new Set();
  let lastPendingBlockId = null;

  function getPendingChangesOrdered() {{
    const map = new Map();
    (state.revisions || []).forEach(r => {{
      if (r.status !== 'pending') return;
      (r.changes || []).forEach(c => {{
        if (c.decision === 'pending') map.set(c.blockId, {{ rev: r, change: c }});
      }});
    }});
    const ordered = [];
    document.querySelectorAll('.row[data-block]').forEach(row => {{
      const bid = row.dataset.block;
      if (map.has(bid)) ordered.push(map.get(bid));
    }});
    return ordered;
  }}

  function jumpNextPending() {{
    const list = getPendingChangesOrdered();
    if (!list.length) return;
    let idx = lastPendingBlockId ? list.findIndex(x => x.change.blockId === lastPendingBlockId) : -1;
    const next = list[(idx + 1) % list.length];
    lastPendingBlockId = next.change.blockId;
    jumpToChange(next.change.blockId);
  }}

  function hexToBg(hex) {{
    const m = /^#?([0-9a-f]{{2}})([0-9a-f]{{2}})([0-9a-f]{{2}})$/i.exec(hex || '');
    if (!m) return 'rgba(29, 78, 216, 0.11)';
    return `rgba(${{parseInt(m[1], 16)}}, ${{parseInt(m[2], 16)}}, ${{parseInt(m[3], 16)}}, 0.11)`;
  }}

  function pickNextColor() {{
    const used = new Set((state.revisions || []).map(r => r.color));
    return PALETTE.find(c => !used.has(c)) || PALETTE[(state.revisions || []).length % PALETTE.length];
  }}

  function makeSnippet(before, after) {{
    const a = tokenize(before);
    const b = tokenize(after);
    let p = 0;
    while (p < a.length && p < b.length && a[p] === b[p]) p++;
    let sa = a.length - 1, sb = b.length - 1;
    while (sa >= p && sb >= p && a[sa] === b[sb]) {{ sa--; sb--; }}
    const oldMid = a.slice(p, sa + 1).join('').trim();
    const newMid = b.slice(p, sb + 1).join('').trim();
    const clip = s => s.length > 26 ? s.slice(0, 24) + '…' : s;
    if (!oldMid && newMid) return `+ ${{clip(newMid)}}`;
    if (oldMid && !newMid) return `− ${{clip(oldMid)}}`;
    return `${{clip(oldMid)}} → ${{clip(newMid)}}`;
  }}

  function findPendingChangeForBlock(bid) {{
    const revs = state.revisions || [];
    for (let i = revs.length - 1; i >= 0; i--) {{
      const r = revs[i];
      if (r.status !== 'pending') continue;
      const ch = (r.changes || []).find(c => c.blockId === bid && c.decision === 'pending');
      if (ch) return {{ rev: r, change: ch }};
    }}
    return null;
  }}

  function findLatestRevisionForBlock(bid) {{
    const revs = state.revisions || [];
    for (let i = revs.length - 1; i >= 0; i--) {{
      const r = revs[i];
      if (r.status === 'reverted') continue;
      const ch = (r.changes || []).find(c => c.blockId === bid && c.decision !== 'rejected');
      if (ch) return {{ rev: r, change: ch }};
    }}
    return null;
  }}

  const enrichBtn = document.getElementById('btn-enrich');
  if (enrichBtn) {{
    enrichBtn.addEventListener('click', async () => {{
      try {{ await navigator.clipboard.writeText('精读'); }} catch (_) {{}}
      const old = enrichBtn.textContent;
      enrichBtn.textContent = '已复制「精读」→ 左侧发送';
      setTimeout(() => {{ enrichBtn.textContent = old; }}, 2200);
    }});
  }}

  const COLOR_MAP = {{
    '#1d4ed8': 'rgba(29, 78, 216, 0.11)',
    '#b91c1c': 'rgba(185, 28, 28, 0.10)',
    '#15803d': 'rgba(21, 128, 61, 0.11)',
    '#7c3aed': 'rgba(124, 58, 237, 0.11)'
  }};

  const PRESETS = {{
    ollama: {{ baseUrl: 'http://127.0.0.1:11434/v1', apiKey: '' }},
    lmstudio: {{ baseUrl: 'http://127.0.0.1:1234/v1', apiKey: '' }},
    deepseek: {{ baseUrl: 'https://api.deepseek.com/v1' }},
    openai: {{ baseUrl: 'https://api.openai.com/v1' }}
  }};

  function escHtml(s) {{
    return String(s).replace(/[&<>"']/g, c => ({{
      '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;'
    }}[c]));
  }}

  // Fine-grained word + punctuation tokenizer (handles ——Evidence -> ['——', 'Evidence'])
  function tokenize(text) {{
    return String(text || '').match(/[A-Za-z0-9’'-]+|——|\\s+|[^\\sA-Za-z0-9’'-]/g) || [];
  }}

  function diffHtml(origText, newText, opts) {{
    const compact = Boolean(opts && opts.compact);
    if (origText === newText) return escHtml(newText).replace(/\\n/g, '<br>');
    const aAll = tokenize(origText);
    const bAll = tokenize(newText);

    // Trim common prefix & suffix first so long paragraphs diff in <1ms
    let p = 0;
    while (p < aAll.length && p < bAll.length && aAll[p] === bAll[p]) p++;
    let ea = aAll.length, eb = bAll.length;
    while (ea > p && eb > p && aAll[ea - 1] === bAll[eb - 1]) {{ ea--; eb--; }}

    const prefix = aAll.slice(0, p).join('');
    const suffix = aAll.slice(ea).join('');
    const a = aAll.slice(p, ea);
    const b = bAll.slice(p, eb);
    const n = a.length, m = b.length;

    const ops = [];
    if (prefix) ops.push(['eq', prefix]);

    if (n * m > 350000) {{
      if (n) ops.push(['del', a.join('')]);
      if (m) ops.push(['ins', b.join('')]);
    }} else if (n === 0 && m > 0) {{
      ops.push(['ins', b.join('')]);
    }} else if (m === 0 && n > 0) {{
      ops.push(['del', a.join('')]);
    }} else {{
      const dp = new Uint16Array((n + 1) * (m + 1));
      const stride = m + 1;
      for (let i = n - 1; i >= 0; i--) {{
        for (let j = m - 1; j >= 0; j--) {{
          if (a[i] === b[j]) dp[i * stride + j] = dp[(i + 1) * stride + (j + 1)] + 1;
          else dp[i * stride + j] = Math.max(dp[(i + 1) * stride + j], dp[i * stride + (j + 1)]);
        }}
      }}
      let i = 0, j = 0;
      while (i < n && j < m) {{
        if (a[i] === b[j]) {{ ops.push(['eq', a[i]]); i++; j++; }}
        else if (dp[(i + 1) * stride + j] >= dp[i * stride + (j + 1)]) {{ ops.push(['del', a[i]]); i++; }}
        else {{ ops.push(['ins', b[j]]); j++; }}
      }}
      while (i < n) ops.push(['del', a[i++]]);
      while (j < m) ops.push(['ins', b[j++]]);
    }}
    if (suffix) ops.push(['eq', suffix]);

    const merged = [];
    for (const [t, val] of ops) {{
      if (merged.length && merged[merged.length - 1][0] === t) merged[merged.length - 1][1] += val;
      else merged.push([t, val]);
    }}
    if (compact && merged.length > 1) {{
      if (merged[0][0] === 'eq' && merged[0][1].length > 90) {{
        merged[0][1] = '… ' + merged[0][1].slice(-55).replace(/^\\S*\\s/, '');
      }}
      const last = merged[merged.length - 1];
      if (last[0] === 'eq' && last[1].length > 90) {{
        last[1] = last[1].slice(0, 55).replace(/\\s\\S*$/, '') + ' …';
      }}
    }}
    return merged.map(([t, val]) => {{
      const safe = escHtml(val).replace(/\\n/g, '<br>');
      if (t === 'eq') return safe;
      if (t === 'ins') return `<span class="diff-ins">${{safe}}</span>`;
      return val.trim() ? `<del class="diff-del">${{safe}}</del>` : '';
    }}).join('');
  }}

  function setSaveBanner(msg) {{
    saveStateEl.textContent = msg;
    if (msg === '已保存' || msg === '已同步') {{
      setTimeout(() => {{ if (saveStateEl.textContent === msg) saveStateEl.textContent = ''; }}, 1400);
    }}
  }}

  function persistState() {{
    try {{ localStorage.setItem(LOCAL_KEY, JSON.stringify(state)); }} catch (_) {{}}
    if (!hasServer) return;
    setSaveBanner('保存中…');
    savingInFlight = true;
    clearTimeout(saveTimer);
    saveTimer = setTimeout(async () => {{
      try {{
        const res = await fetch(`${{API_BASE}}/api/state`, {{
          method: 'POST',
          headers: {{ 'Content-Type': 'application/json' }},
          body: JSON.stringify(state)
        }});
        if (res.ok) {{
          const data = await res.json();
          if (typeof data.version === 'number') lastServerVersion = data.version;
          setSaveBanner('已保存');
        }}
      }} catch (_) {{
        setSaveBanner('保存失败');
      }} finally {{
        savingInFlight = false;
      }}
    }}, 220);
  }}

  function applyColor(hex) {{
    const c = COLOR_MAP[hex] ? hex : '#1d4ed8';
    state.settings.revisionColor = c;
    document.documentElement.style.setProperty('--rev-ink', c);
    document.documentElement.style.setProperty('--rev-bg', COLOR_MAP[c]);
    document.querySelectorAll('.swatch[data-color]').forEach(btn => {{
      btn.setAttribute('aria-pressed', String(btn.dataset.color === c));
    }});
  }}

  function hasExternalModel() {{
    return Boolean((state.settings.baseUrl || '').trim() && (state.settings.model || '').trim());
  }}

  function syncModelDot() {{
    document.getElementById('model-dot').classList.toggle('ok', hasExternalModel());
  }}

  function reviewLabel(cid) {{
    const r = manifest.reviews[cid];
    if (!r) return cid;
    return r.num === 'Language' ? 'R1 Language' : `${{r.reviewer}} ${{r.num}}`;
  }}

  function buildQueuePrompt() {{
    if (!state.queue.length) return '';
    const items = state.queue.map(q => q.note ? `${{reviewLabel(q.reviewId)}}（${{q.note}}）` : reviewLabel(q.reviewId));
    return `请处理待改清单：${{items.join('；')}}`;
  }}

  function syncQueueUI() {{
    const btnQueue = document.getElementById('btn-queue');
    const qList = document.getElementById('q-list');
    const qMap = new Map((state.queue || []).map(q => [q.reviewId, q]));

    document.querySelectorAll('button[data-queue-toggle]').forEach(btn => {{
      const on = qMap.has(btn.dataset.queueToggle);
      btn.setAttribute('aria-pressed', String(on));
      btn.textContent = on ? '✓ 待改' : '+ 待改';
    }});

    const n = (state.queue || []).length;
    btnQueue.hidden = n === 0;
    btnQueue.textContent = `待改 ${{n}}`;
    if (n === 0) {{
      document.getElementById('pop-queue').hidden = true;
      btnQueue.setAttribute('aria-expanded', 'false');
    }}

    qList.innerHTML = '';
    (state.queue || []).forEach(q => {{
      const li = document.createElement('li');
      li.className = 'q-item';
      const main = document.createElement('div');
      main.className = 'q-item-main';
      main.innerHTML = `<div class="q-item-id">${{escHtml(reviewLabel(q.reviewId))}}</div>` +
        (q.note ? `<div class="q-item-note">${{escHtml(q.note)}}</div>` : '');
      main.addEventListener('click', () => {{ closePopovers(); jumpTo(q.reviewId); }});

      const rm = document.createElement('button');
      rm.type = 'button';
      rm.className = 'q-item-rm';
      rm.setAttribute('aria-label', `移出 ${{reviewLabel(q.reviewId)}}`);
      rm.textContent = '×';
      rm.addEventListener('click', () => {{
        state.queue = state.queue.filter(x => x.reviewId !== q.reviewId);
        syncQueueUI();
        persistState();
      }});

      li.append(main, rm);
      qList.appendChild(li);
    }});
  }}

  function upsertQueue(cid, noteText) {{
    const bid = getCardTargetBlock(cid);
    const idx = state.queue.findIndex(q => q.reviewId === cid);
    const entry = {{
      reviewId: cid,
      blockId: bid,
      note: (noteText || '').trim(),
      addedAt: new Date().toISOString()
    }};
    if (idx >= 0) {{
      if (entry.note) state.queue[idx] = entry;
    }} else {{
      state.queue.push(entry);
    }}
    syncQueueUI();
    persistState();
  }}

  function toggleQueue(cid) {{
    const idx = state.queue.findIndex(q => q.reviewId === cid);
    if (idx >= 0) {{
      state.queue.splice(idx, 1);
      syncQueueUI();
      persistState();
    }} else {{
      upsertQueue(cid, '');
    }}
  }}

  function syncSettingsUI() {{
    document.getElementById('cfg-url').value = state.settings.baseUrl || '';
    document.getElementById('cfg-key').value = state.settings.apiKey || '';
    document.getElementById('cfg-model').value = state.settings.model || '';
    applyColor(state.settings.revisionColor || '#1d4ed8');
    syncModelDot();
  }}

  function renderBlockView(bid) {{
    const row = document.getElementById(bid);
    const target = row && row.querySelector(`[data-block-text="${{bid}}"]`);
    if (!row || !target) return;
    const info = manifest.blocks[bid];
    if (!info) return;
    const rec = state.edits[bid];
    const accBtn = row.querySelector(`[data-accept-block="${{bid}}"]`);
    const rejBtn = row.querySelector(`[data-reject-block="${{bid}}"]`);
    const revTag = row.querySelector(`[data-rev-tag="${{bid}}"]`);
    const pendingMatch = findPendingChangeForBlock(bid);
    const latestMatch = findLatestRevisionForBlock(bid);

    if (rec && typeof rec.text === 'string' && rec.text !== info.plainEn) {{
      const itemColor = rec.color || (latestMatch && latestMatch.rev.color) || state.settings.revisionColor || '#1d4ed8';
      row.dataset.edited = 'true';
      row.dataset.pending = String(Boolean(pendingMatch));
      row.style.setProperty('--item-ink', itemColor);
      row.style.setProperty('--item-bg', hexToBg(itemColor));

      if (accBtn) accBtn.hidden = !pendingMatch;
      if (rejBtn) rejBtn.hidden = !pendingMatch;
      if (revTag) {{
        const lbl = pendingMatch
          ? (pendingMatch.rev.reviewId ? reviewLabel(pendingMatch.rev.reviewId) : '待审')
          : (latestMatch && latestMatch.rev.reviewId ? `${{reviewLabel(latestMatch.rev.reviewId)}} ✓` : (rec.sourceReviewId ? reviewLabel(rec.sourceReviewId) : '已改'));
        revTag.textContent = lbl;
        revTag.hidden = false;
      }}

      const pinsHtml = (info.comments || []).map(cid => {{
        const r = manifest.reviews[cid];
        if (!r) return '';
        const cls = r.reviewer === 'R1' ? 'pin-r1' : 'pin-r2';
        const lbl = r.num === 'Language' ? 'R1 Lang' : `${{r.reviewer}} ${{r.num}}`;
        return `<button type="button" class="pin ${{cls}}" data-cid="${{cid}}" aria-label="${{lbl}}">${{lbl}}</button>`;
      }}).join('');
      target.innerHTML = diffHtml(info.plainEn, rec.text) + (pinsHtml ? `<span class="edited-pins">${{pinsHtml}}</span>` : '');
    }} else {{
      row.dataset.edited = 'false';
      row.dataset.pending = 'false';
      row.style.removeProperty('--item-ink');
      row.style.removeProperty('--item-bg');
      if (accBtn) accBtn.hidden = true;
      if (rejBtn) rejBtn.hidden = true;
      if (revTag) revTag.hidden = true;
      target.innerHTML = origHtmlMap.get(bid) || escHtml(info.plainEn);
    }}
  }}

  function jumpToChange(bid) {{
    const row = document.getElementById(bid);
    if (!row) return;
    if (app.dataset.onlyAnnotated === 'true' && row.classList.contains('plain')) {{
      setToggle('only-annotated', false);
    }}
    document.querySelectorAll('.diff-ins.diff-pulse, .diff-del.diff-pulse').forEach(el => el.classList.remove('diff-pulse'));
    document.querySelectorAll('.row-focus').forEach(el => el.classList.remove('row-focus'));
    row.classList.add('row-focus');
    const firstDiff = row.querySelector('.diff-ins, .diff-del');
    const anchor = firstDiff || row;
    const dist = Math.abs(anchor.getBoundingClientRect().top - window.innerHeight / 2);
    anchor.scrollIntoView({{ behavior: dist > 1800 ? 'instant' : 'smooth', block: 'center' }});
    const spans = row.querySelectorAll('.diff-ins, .diff-del');
    spans.forEach(s => s.classList.add('diff-pulse'));
    setTimeout(() => {{
      spans.forEach(s => s.classList.remove('diff-pulse'));
      row.classList.remove('row-focus');
    }}, 1900);
  }}

  function decideChange(revId, bid, decision) {{
    const rev = (state.revisions || []).find(r => r.id === revId);
    if (!rev) return;
    const ch = (rev.changes || []).find(c => c.blockId === bid);
    if (!ch) return;
    ch.decision = decision;

    const info = manifest.blocks[bid];
    if (decision === 'rejected') {{
      if (!info || ch.before === info.plainEn) delete state.edits[bid];
      else state.edits[bid] = {{ text: ch.before, color: rev.color, sourceReviewId: rev.reviewId, updatedAt: new Date().toISOString() }};
    }} else if (decision === 'accepted') {{
      if (info && ch.after !== info.plainEn) {{
        state.edits[bid] = {{ text: ch.after, color: rev.color, sourceReviewId: rev.reviewId, updatedAt: new Date().toISOString() }};
      }}
    }}

    // Auto-archive batch once every change in it has a decision
    if ((rev.changes || []).every(c => c.decision !== 'pending')) {{
      const anyAccepted = rev.changes.some(c => c.decision === 'accepted');
      rev.status = anyAccepted ? 'archived' : 'reverted';
      rev.archivedAt = new Date().toISOString();
      if (anyAccepted && rev.reviewId) state.done[rev.reviewId] = true;
    }}

    renderBlockView(bid);
    syncDone();
    syncEditCount();
    renderRevisionsPopover();
    if (rev.reviewId) {{
      const d = document.querySelector(`[data-chat-drawer="${{rev.reviewId}}"]`);
      if (d && !d.hidden) renderChatDrawer(rev.reviewId);
    }}
    persistState();
  }}

  function archiveRevision(revId) {{
    const rev = (state.revisions || []).find(r => r.id === revId);
    if (!rev) return;
    (rev.changes || []).forEach(ch => {{
      if (ch.decision === 'pending') {{
        ch.decision = 'accepted';
        const info = manifest.blocks[ch.blockId];
        if (info && ch.after !== info.plainEn) {{
          state.edits[ch.blockId] = {{ text: ch.after, color: rev.color, sourceReviewId: rev.reviewId, updatedAt: new Date().toISOString() }};
        }}
        renderBlockView(ch.blockId);
      }}
    }});
    rev.status = 'archived';
    rev.archivedAt = new Date().toISOString();
    if (rev.reviewId) state.done[rev.reviewId] = true;
    syncDone();
    syncEditCount();
    renderRevisionsPopover();
    if (rev.reviewId) {{
      const d = document.querySelector(`[data-chat-drawer="${{rev.reviewId}}"]`);
      if (d && !d.hidden) renderChatDrawer(rev.reviewId);
    }}
    persistState();
  }}

  function revertRevision(revId) {{
    const rev = (state.revisions || []).find(r => r.id === revId);
    if (!rev) return;
    (rev.changes || []).forEach(ch => {{
      const info = manifest.blocks[ch.blockId];
      if (!info || ch.before === info.plainEn) delete state.edits[ch.blockId];
      else state.edits[ch.blockId] = {{ text: ch.before, color: rev.color, sourceReviewId: rev.reviewId, updatedAt: new Date().toISOString() }};
      ch.decision = 'rejected';
      renderBlockView(ch.blockId);
    }});
    rev.status = 'reverted';
    rev.archivedAt = new Date().toISOString();
    if (rev.reviewId) delete state.done[rev.reviewId];
    syncDone();
    syncEditCount();
    renderRevisionsPopover();
    if (rev.reviewId) {{
      const d = document.querySelector(`[data-chat-drawer="${{rev.reviewId}}"]`);
      if (d && !d.hidden) renderChatDrawer(rev.reviewId);
    }}
    persistState();
  }}

  function restoreRevision(revId) {{
    const rev = (state.revisions || []).find(r => r.id === revId);
    if (!rev) return;
    (rev.changes || []).forEach(ch => {{
      const info = manifest.blocks[ch.blockId];
      ch.decision = 'accepted';
      if (info && ch.after !== info.plainEn) {{
        state.edits[ch.blockId] = {{ text: ch.after, color: rev.color, sourceReviewId: rev.reviewId, updatedAt: new Date().toISOString() }};
      }}
      renderBlockView(ch.blockId);
    }});
    rev.status = 'archived';
    rev.archivedAt = new Date().toISOString();
    if (rev.reviewId) state.done[rev.reviewId] = true;
    syncDone();
    syncEditCount();
    renderRevisionsPopover();
    persistState();
  }}

  function renderRevisionsPopover() {{
    const body = document.getElementById('rev-body');
    const revs = state.revisions || [];
    const pending = revs.filter(r => r.status === 'pending');
    const archived = revs.filter(r => r.status !== 'pending').slice().reverse();

    const pTab = document.querySelector('[data-rev-tab="pending"]');
    const aTab = document.querySelector('[data-rev-tab="archived"]');
    if (pTab) {{ pTab.textContent = `待审 ${{pending.length}}`; pTab.setAttribute('aria-selected', String(activeRevTab === 'pending')); }}
    if (aTab) {{ aTab.textContent = `归档 ${{archived.length}}`; aTab.setAttribute('aria-selected', String(activeRevTab === 'archived')); }}

    const list = activeRevTab === 'pending' ? pending : archived;
    body.innerHTML = '';
    if (!list.length) {{
      body.innerHTML = `<div class="rev-empty">${{activeRevTab === 'pending' ? '暂无待审修改' : '暂无归档记录'}}</div>`;
      return;
    }}

    list.forEach(rev => {{
      const card = document.createElement('div');
      const isDefaultOpen = rev.status === 'pending' && (rev.changes || []).length <= 4;
      const isOpen = expandedRevIds.has(rev.id) || (isDefaultOpen && !expandedRevIds.has('closed:' + rev.id));
      card.className = isOpen ? 'rev-card is-open' : 'rev-card';
      const head = document.createElement('div');
      head.className = 'rev-card-head';

      const toggleBtn = document.createElement('button');
      toggleBtn.type = 'button';
      toggleBtn.className = 'rev-card-toggle';
      toggleBtn.setAttribute('aria-expanded', String(isOpen));
      const caret = document.createElement('span');
      caret.className = 'rev-caret';
      caret.textContent = '▸';
      const dot = document.createElement('span');
      dot.className = 'rev-dot';
      dot.style.background = rev.color || '#1d4ed8';
      const label = document.createElement('span');
      const statusTag = rev.status === 'reverted' ? '（已撤回）' : '';
      label.textContent = `${{rev.title || (rev.reviewId ? reviewLabel(rev.reviewId) : '修改')}}${{statusTag}}`;
      const cnt = document.createElement('span');
      cnt.className = 'rev-card-cnt';
      cnt.textContent = `${{(rev.changes || []).length}}处`;
      toggleBtn.append(caret, dot, label, cnt);
      toggleBtn.addEventListener('click', () => {{
        const nowOpen = !card.classList.contains('is-open');
        card.classList.toggle('is-open', nowOpen);
        toggleBtn.setAttribute('aria-expanded', String(nowOpen));
        if (nowOpen) {{
          expandedRevIds.add(rev.id);
          expandedRevIds.delete('closed:' + rev.id);
        }} else {{
          expandedRevIds.delete(rev.id);
          expandedRevIds.add('closed:' + rev.id);
        }}
      }});

      const acts = document.createElement('div');
      acts.className = 'rev-card-acts';
      const UNDO_SVG = '<svg width="14" height="14" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="M9 14 4 9l5-5"/><path d="M4 9h10.5a5.5 5.5 0 0 1 5.5 5.5a5.5 5.5 0 0 1-5.5 5.5H11"/></svg>';
      const REDO_SVG = '<svg width="14" height="14" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="m15 14 5-5-5-5"/><path d="M20 9H9.5A5.5 5.5 0 0 0 4 14.5A5.5 5.5 0 0 0 9.5 20H13"/></svg>';
      if (rev.status === 'pending') {{
        const btnAll = document.createElement('button');
        btnAll.type = 'button';
        btnAll.className = 'rev-mini-btn ok';
        btnAll.textContent = '同意并归档';
        btnAll.addEventListener('click', () => archiveRevision(rev.id));

        const btnUndo = document.createElement('button');
        btnUndo.type = 'button';
        btnUndo.className = 'rev-mini-btn icon-btn danger';
        btnUndo.innerHTML = UNDO_SVG;
        btnUndo.title = '撤回此次';
        btnUndo.setAttribute('aria-label', '撤回此次');
        btnUndo.addEventListener('click', () => revertRevision(rev.id));
        acts.append(btnAll, btnUndo);
      }} else if (rev.status === 'archived') {{
        const btnUndo = document.createElement('button');
        btnUndo.type = 'button';
        btnUndo.className = 'rev-mini-btn icon-btn danger';
        btnUndo.innerHTML = UNDO_SVG;
        btnUndo.title = '撤回此次';
        btnUndo.setAttribute('aria-label', '撤回此次');
        btnUndo.addEventListener('click', () => revertRevision(rev.id));
        acts.append(btnUndo);
      }} else {{
        const btnRestore = document.createElement('button');
        btnRestore.type = 'button';
        btnRestore.className = 'rev-mini-btn icon-btn';
        btnRestore.innerHTML = REDO_SVG;
        btnRestore.title = '恢复此次';
        btnRestore.setAttribute('aria-label', '恢复此次');
        btnRestore.addEventListener('click', () => restoreRevision(rev.id));
        acts.append(btnRestore);
      }}
      head.append(toggleBtn, acts);
      card.appendChild(head);

      const ul = document.createElement('ul');
      ul.className = 'rev-chg-list';
      (rev.changes || []).forEach(ch => {{
        const li = document.createElement('li');
        li.className = 'rev-chg';
        li.dataset.dec = ch.decision || 'pending';

        const jBtn = document.createElement('button');
        jBtn.type = 'button';
        jBtn.className = 'rev-chg-jump';
        const loc = document.createElement('span');
        loc.className = 'rev-chg-loc';
        loc.textContent = ch.section || (manifest.blocks[ch.blockId] && manifest.blocks[ch.blockId].section) || ch.blockId;
        const snip = document.createElement('span');
        snip.className = 'rev-chg-snip';
        snip.style.color = rev.color || '#1d4ed8';
        snip.textContent = ch.snippet || makeSnippet(ch.before || '', ch.after || '');
        jBtn.append(loc, snip);
        jBtn.addEventListener('click', () => {{
          closePopovers();
          jumpToChange(ch.blockId);
        }});

        li.appendChild(jBtn);
        if (rev.status === 'pending') {{
          const btns = document.createElement('span');
          btns.className = 'rev-chg-btns';
          const yes = document.createElement('button');
          yes.type = 'button';
          yes.className = 'dec-btn yes';
          yes.textContent = '✓';
          yes.setAttribute('aria-label', '同意此改动');
          yes.setAttribute('aria-pressed', String(ch.decision === 'accepted'));
          yes.addEventListener('click', () => decideChange(rev.id, ch.blockId, 'accepted'));

          const no = document.createElement('button');
          no.type = 'button';
          no.className = 'dec-btn no';
          no.textContent = '×';
          no.setAttribute('aria-label', '拒绝此改动');
          no.setAttribute('aria-pressed', String(ch.decision === 'rejected'));
          no.addEventListener('click', () => decideChange(rev.id, ch.blockId, 'rejected'));

          btns.append(yes, no);
          li.appendChild(btns);
        }}
        ul.appendChild(li);
      }});
      card.appendChild(ul);
      body.appendChild(card);
    }});
  }}

  function syncEditCount() {{
    const revs = state.revisions || [];
    const pendingChanges = revs
      .filter(r => r.status === 'pending')
      .reduce((acc, r) => acc + (r.changes || []).filter(c => c.decision === 'pending').length, 0);
    const archivedCount = revs.filter(r => r.status === 'archived').length;
    const editedBlocks = Object.keys(state.edits).filter(bid => {{
      const info = manifest.blocks[bid];
      return info && state.edits[bid] && state.edits[bid].text !== info.plainEn;
    }}).length;

    const show = pendingChanges > 0 || revs.length > 0 || editedBlocks > 0;
    editCountEl.hidden = !show;
    editCountEl.classList.toggle('has-pending', pendingChanges > 0);
    const nextBtn = document.getElementById('btn-next-pending');
    if (nextBtn) nextBtn.hidden = pendingChanges === 0;
    if (pendingChanges > 0) {{
      editCountEl.textContent = `待审 ${{pendingChanges}} 处`;
    }} else if (archivedCount > 0) {{
      editCountEl.textContent = `已归档 ${{archivedCount}} 次`;
    }} else {{
      editCountEl.textContent = `已改 ${{editedBlocks}}`;
    }}
  }}

  function editBlock(bid, newText, meta) {{
    const info = manifest.blocks[bid];
    if (!info) return false;
    const clean = String(newText || '').trim();
    const prevText = (state.edits[bid] && state.edits[bid].text) || info.plainEn;
    if (!clean || clean === info.plainEn) {{
      delete state.edits[bid];
    }} else {{
      const revId = meta && meta.reviewId || null;
      const color = (meta && meta.color) || pickNextColor();
      state.edits[bid] = {{
        text: clean,
        color,
        sourceReviewId: revId,
        updatedAt: new Date().toISOString()
      }};
      if (clean !== prevText && !(meta && meta.skipRevisionRecord)) {{
        state.revisions = state.revisions || [];
        state.revisions.push({{
          id: 'rev-' + Date.now(),
          reviewId: revId,
          title: revId ? `${{reviewLabel(revId)}} · 修改` : `手动编辑 · ${{info.section}}`,
          color,
          status: 'archived',
          createdAt: new Date().toISOString(),
          archivedAt: new Date().toISOString(),
          changes: [{{
            blockId: bid,
            section: info.section,
            before: prevText,
            after: clean,
            snippet: makeSnippet(prevText, clean),
            decision: 'accepted'
          }}]
        }});
      }}
    }}
    renderBlockView(bid);
    syncEditCount();
    renderRevisionsPopover();
    persistState();
    return true;
  }}

  function revertBlock(bid) {{
    delete state.edits[bid];
    renderBlockView(bid);
    syncEditCount();
    persistState();
  }}

  function openInlineEditor(bid) {{
    const row = document.getElementById(bid);
    const target = row && row.querySelector(`[data-block-text="${{bid}}"]`);
    const info = manifest.blocks[bid];
    if (!row || !target || !info || row.querySelector('.inline-editor')) return;

    const currentText = (state.edits[bid] && state.edits[bid].text) || info.plainEn;
    target.hidden = true;

    const editor = document.createElement('div');
    editor.className = 'inline-editor';
    const ta = document.createElement('textarea');
    ta.value = currentText;
    ta.rows = Math.max(3, Math.min(14, Math.ceil(currentText.length / 72)));

    const actions = document.createElement('div');
    actions.className = 'inline-editor-actions';

    const btnSave = document.createElement('button');
    btnSave.type = 'button';
    btnSave.className = 'btn-save';
    btnSave.textContent = '保存';

    const btnCancel = document.createElement('button');
    btnCancel.type = 'button';
    btnCancel.textContent = '取消';

    actions.append(btnSave, btnCancel);
    if (state.edits[bid]) {{
      const btnOrig = document.createElement('button');
      btnOrig.type = 'button';
      btnOrig.textContent = '还原原文';
      btnOrig.addEventListener('click', () => {{
        editor.remove();
        target.hidden = false;
        revertBlock(bid);
      }});
      actions.append(btnOrig);
    }}

    const commit = () => {{
      const val = ta.value;
      editor.remove();
      target.hidden = false;
      editBlock(bid, val, {{}});
    }};
    const cancel = () => {{
      editor.remove();
      target.hidden = false;
    }};

    btnSave.addEventListener('click', commit);
    btnCancel.addEventListener('click', cancel);
    ta.addEventListener('keydown', e => {{
      if ((e.metaKey || e.ctrlKey) && e.key === 'Enter') {{ e.preventDefault(); commit(); }}
      if (e.key === 'Escape') {{ e.preventDefault(); cancel(); }}
    }});

    editor.append(ta, actions);
    target.insertAdjacentElement('afterend', editor);
    ta.focus();
  }}

  // ---- Done counter ----
  function syncDone() {{
    const checks = document.querySelectorAll('.note-check');
    let doneCount = 0;
    checks.forEach(cb => {{
      const on = Boolean(state.done[cb.dataset.cid]);
      cb.checked = on;
      const note = document.getElementById('note-' + cb.dataset.cid);
      if (note) note.dataset.done = String(on);
      const chip = document.querySelector(`.idx-chip[data-jump="${{cb.dataset.cid}}"]`);
      if (chip) chip.dataset.done = String(on);
      if (on) doneCount++;
    }});
    counterEl.textContent = `${{doneCount}} / ${{checks.length}}`;
    document.querySelectorAll('.toc-link[data-toc-sec]').forEach(link => {{
      const sec = document.getElementById(link.dataset.tocSec);
      const cntBox = link.querySelector('.toc-cnts');
      if (!sec || !cntBox) return;
      let r1Left = 0, r2Left = 0;
      sec.querySelectorAll('.note-check[data-cid]').forEach(cb => {{
        const cid = cb.dataset.cid;
        if (state.done[cid]) return;
        const r = manifest.reviews[cid];
        if (!r) return;
        if (r.reviewer === 'R1') r1Left++;
        else r2Left++;
      }});
      cntBox.innerHTML =
        (r1Left ? `<span class="cnt cnt-r1">${{r1Left}}</span>` : '') +
        (r2Left ? `<span class="cnt cnt-r2">${{r2Left}}</span>` : '');
    }});
  }}

  // ---- Per-Card AI Chat Drawer ----
  function syncChatBadge(cid) {{
    const btn = document.querySelector(`[data-open-chat="${{cid}}"]`);
    if (!btn) return;
    const msgs = state.chats[cid] || [];
    btn.classList.toggle('has-msgs', msgs.length > 0);
    btn.textContent = msgs.length > 0 ? `讨论 ${{msgs.length}}` : '讨论';
  }}

  function getCardTargetBlock(cid) {{
    const drawer = document.querySelector(`[data-chat-drawer="${{cid}}"]`);
    const sel = drawer && drawer.querySelector('.chat-target');
    if (sel && sel.value) return sel.value;
    const rev = manifest.reviews[cid];
    if (rev && rev.blocks && rev.blocks.length) return rev.blocks[0];
    return 'b-abstract';
  }}

  function renderChatDrawer(cid) {{
    const drawer = document.querySelector(`[data-chat-drawer="${{cid}}"]`);
    if (!drawer) return;
    const rev = manifest.reviews[cid] || {{ blocks: [] }};
    const msgs = state.chats[cid] || [];
    const editableBlockIds = Object.keys(manifest.blocks);
    const linked = (rev.blocks || []).filter(b => manifest.blocks[b]);
    const currentSel = (drawer.querySelector('.chat-target') && drawer.querySelector('.chat-target').value) || linked[0] || 'b-abstract';

    drawer.innerHTML = '';

    // Top row: only show selector if multiple blocks or unlinked; show clear button if msgs exist
    if (linked.length !== 1 || msgs.length > 0) {{
      const top = document.createElement('div');
      top.className = 'chat-top';
      if (linked.length !== 1) {{
        const sel = document.createElement('select');
        sel.className = 'chat-target';
        sel.setAttribute('aria-label', '目标段落');
        const list = linked.length > 1 ? linked : editableBlockIds;
        list.forEach(bid => {{
          const info = manifest.blocks[bid];
          const opt = document.createElement('option');
          opt.value = bid;
          opt.textContent = `${{info.section}} · ${{info.plainEn.slice(0, 32)}}…`;
          if (bid === currentSel) opt.selected = true;
          sel.appendChild(opt);
        }});
        top.appendChild(sel);
      }} else {{
        top.appendChild(document.createElement('span'));
      }}
      if (msgs.length > 0) {{
        const clr = document.createElement('button');
        clr.type = 'button';
        clr.className = 'chat-clear';
        clr.textContent = '清空';
        clr.addEventListener('click', () => {{
          delete state.chats[cid];
          syncChatBadge(cid);
          renderChatDrawer(cid);
          persistState();
        }});
        top.appendChild(clr);
      }}
      drawer.appendChild(top);
    }}

    if (msgs.length > 0) {{
      const list = document.createElement('div');
      list.className = 'chat-msgs';
      msgs.forEach((m, idx) => {{
        const box = document.createElement('div');
        box.className = `chat-msg ${{m.role}}`;
        if (m.content) {{
          const txt = document.createElement('div');
          txt.textContent = m.content;
          box.appendChild(txt);
        }}
        if (m.proposal && m.proposal.revisedText) {{
          const p = m.proposal;
          const pBid = manifest.blocks[p.blockId] ? p.blockId : currentSel;
          const pInfo = manifest.blocks[pBid];
          const baseTxt = pInfo ? pInfo.plainEn : '';
          const pBox = document.createElement('div');
          pBox.className = 'prop-box';

          const sum = document.createElement('div');
          sum.className = 'prop-sum';
          sum.textContent = p.summary || '改写建议';

          const diff = document.createElement('div');
          diff.className = 'prop-diff';
          diff.innerHTML = diffHtml(baseTxt, p.revisedText, {{ compact: true }});

          const acts = document.createElement('div');
          acts.className = 'prop-actions';

          const btnCopy = document.createElement('button');
          btnCopy.type = 'button';
          btnCopy.textContent = '复制';
          btnCopy.addEventListener('click', async () => {{
            try {{ await navigator.clipboard.writeText(p.revisedText); }} catch (_) {{}}
            btnCopy.textContent = '已复制';
            setTimeout(() => {{ btnCopy.textContent = '复制'; }}, 1200);
          }});

          const btnApply = document.createElement('button');
          btnApply.type = 'button';
          btnApply.className = 'btn-apply';
          const already = state.edits[pBid] && state.edits[pBid].text === p.revisedText;
          if (already) {{ btnApply.classList.add('applied'); btnApply.textContent = '已应用'; }}
          else {{ btnApply.textContent = '应用到文章'; }}
          btnApply.addEventListener('click', () => {{
            editBlock(pBid, p.revisedText, {{ reviewId: cid }});
            const row = document.getElementById(pBid);
            if (row) row.scrollIntoView({{ behavior: 'smooth', block: 'center' }});
            renderChatDrawer(cid);
          }});

          acts.append(btnCopy, btnApply);
          pBox.append(sum, diff, acts);
          box.appendChild(pBox);
        }}
        list.appendChild(box);
      }});
      drawer.appendChild(list);
      list.scrollTop = list.scrollHeight;
    }}

    // Show quick-jump strip + batch approve if this card has an active/archived revision
    const linkedRevs = (state.revisions || []).filter(r => r.reviewId === cid && r.status !== 'reverted');
    const latestRev = linkedRevs[linkedRevs.length - 1];
    if (latestRev && latestRev.changes && latestRev.changes.length) {{
      const strip = document.createElement('div');
      strip.className = 'card-rev-strip';
      const head = document.createElement('div');
      head.className = 'rev-card-head';
      head.style.marginBottom = '0';
      const ttl = document.createElement('div');
      ttl.className = 'rev-card-title';
      const dot = document.createElement('span');
      dot.className = 'rev-dot';
      dot.style.background = latestRev.color || '#1d4ed8';
      const lbl = document.createElement('span');
      lbl.textContent = latestRev.status === 'pending' ? `定位改动（${{latestRev.changes.length}} 处）` : `已归档（${{latestRev.changes.length}} 处）`;
      ttl.append(dot, lbl);

      const acts = document.createElement('div');
      acts.className = 'rev-card-acts';
      if (latestRev.status === 'pending') {{
        const okBtn = document.createElement('button');
        okBtn.type = 'button';
        okBtn.className = 'rev-mini-btn ok';
        okBtn.textContent = '同意并归档';
        okBtn.addEventListener('click', () => archiveRevision(latestRev.id));
        const noBtn = document.createElement('button');
        noBtn.type = 'button';
        noBtn.className = 'rev-mini-btn danger';
        noBtn.textContent = '撤回';
        noBtn.addEventListener('click', () => revertRevision(latestRev.id));
        acts.append(okBtn, noBtn);
      }} else {{
        const noBtn = document.createElement('button');
        noBtn.type = 'button';
        noBtn.className = 'rev-mini-btn danger';
        noBtn.textContent = '撤回此次';
        noBtn.addEventListener('click', () => revertRevision(latestRev.id));
        acts.append(noBtn);
      }}
      head.append(ttl, acts);

      const chips = document.createElement('div');
      chips.className = 'card-rev-chips';
      latestRev.changes.forEach(ch => {{
        const b = document.createElement('button');
        b.type = 'button';
        b.className = 'card-rev-chip';
        const mark = ch.decision === 'accepted' ? '✓ ' : (ch.decision === 'rejected' ? '× ' : '');
        b.textContent = mark + (ch.snippet || ch.section || ch.blockId);
        b.style.borderColor = latestRev.color || '#1d4ed8';
        b.style.color = latestRev.color || '#1d4ed8';
        b.addEventListener('click', () => jumpToChange(ch.blockId));
        chips.appendChild(b);
      }});
      strip.append(head, chips);
      drawer.appendChild(strip);
    }}

    const form = document.createElement('div');
    form.className = 'chat-form';
    const ta = document.createElement('textarea');
    ta.placeholder = '输入修改想法…';
    const bar = document.createElement('div');
    bar.className = 'chat-form-bar';

    if (hasExternalModel() && msgs.length === 0) {{
      const btnQuick = document.createElement('button');
      btnQuick.type = 'button';
      btnQuick.textContent = '生成改写';
      btnQuick.addEventListener('click', () => sendChat(cid, '请针对这条审稿意见分析当前段落问题，并给出可直接替换的英文改写方案。'));
      bar.appendChild(btnQuick);
    }}

    const btnSend = document.createElement('button');
    btnSend.type = 'button';
    btnSend.className = 'btn-send';
    btnSend.textContent = hasExternalModel() ? '发送' : '加入待改';
    const doSend = () => {{
      const v = ta.value.trim();
      if (hasExternalModel()) {{
        if (!v) return;
        ta.value = '';
        sendChat(cid, v);
      }} else {{
        ta.value = '';
        if (v) sendChat(cid, v);
        else {{ upsertQueue(cid, ''); setSaveBanner('已加入待改'); }}
      }}
    }};
    btnSend.addEventListener('click', doSend);
    ta.addEventListener('keydown', e => {{
      if ((e.metaKey || e.ctrlKey) && e.key === 'Enter') {{ e.preventDefault(); doSend(); }}
    }});

    bar.appendChild(btnSend);
    form.append(ta, bar);
    drawer.appendChild(form);
  }}

  async function sendChat(cid, userText) {{
    // If no external model is configured, queue cleanly for left T3 Code chat instead of failing
    if (!hasExternalModel()) {{
      state.chats[cid] = (state.chats[cid] || []).concat([{{ role: 'user', content: userText }}]);
      upsertQueue(cid, userText);
      syncChatBadge(cid);
      renderChatDrawer(cid);
      setSaveBanner('已加入待改');
      try {{ await navigator.clipboard.writeText(buildQueuePrompt()); }} catch (_) {{}}
      return;
    }}
    if (!hasServer) {{
      state.chats[cid] = (state.chats[cid] || []).concat([
        {{ role: 'error', content: '当前为静态文件打开，请通过本地服务 http://127.0.0.1:8765/ 打开以使用模型对话。' }}
      ]);
      renderChatDrawer(cid);
      return;
    }}
    const bid = getCardTargetBlock(cid);
    const info = manifest.blocks[bid];
    const currentText = (state.edits[bid] && state.edits[bid].text) || (info ? info.plainEn : '');
    const history = (state.chats[cid] || []).filter(m => m.role === 'user' || m.role === 'assistant');

    state.chats[cid] = (state.chats[cid] || []).concat([{{ role: 'user', content: userText }}]);
    syncChatBadge(cid);
    renderChatDrawer(cid);

    const drawer = document.querySelector(`[data-chat-drawer="${{cid}}"]`);
    const btns = drawer ? drawer.querySelectorAll('.chat-form-bar button') : [];
    btns.forEach(b => {{ b.disabled = true; }});
    const sendBtn = drawer && drawer.querySelector('.btn-send');
    if (sendBtn) sendBtn.textContent = '思考中…';

    try {{
      const res = await fetch(`${{API_BASE}}/api/chat`, {{
        method: 'POST',
        headers: {{ 'Content-Type': 'application/json' }},
        body: JSON.stringify({{
          reviewId: cid,
          blockId: bid,
          currentText,
          message: userText,
          history,
          settings: state.settings
        }})
      }});
      const data = await res.json();
      if (!res.ok || !data.ok) {{
        state.chats[cid].push({{ role: 'error', content: data.error || `请求失败 (${{res.status}})` }});
      }} else {{
        state.chats[cid].push({{
          role: 'assistant',
          content: data.reply || (data.proposal ? data.proposal.summary : ''),
          proposal: data.proposal || null,
          rawContent: data.rawContent || data.reply || ''
        }});
      }}
    }} catch (err) {{
      state.chats[cid].push({{ role: 'error', content: `网络错误：${{err.message}}` }});
    }}
    syncChatBadge(cid);
    renderChatDrawer(cid);
    persistState();
  }}

  // ---- Filtering & Navigation ----
  function setFilter(f) {{
    app.dataset.filter = f;
    document.querySelectorAll('button[data-filter]').forEach(btn => {{
      btn.setAttribute('aria-current', String(btn.dataset.filter === f));
    }});
  }}

  function setToggle(name, value) {{
    const attr = name.replace(/-([a-z])/g, (_, c) => c.toUpperCase());
    const next = typeof value === 'boolean' ? value : app.dataset[attr] !== 'true';
    app.dataset[attr] = String(next);
    const btn = document.querySelector(`button[data-toggle="${{name}}"]`);
    if (btn) btn.setAttribute('aria-pressed', String(next));
  }}

  function jumpTo(cid) {{
    const note = document.getElementById('note-' + cid);
    if (!note) return;
    if (app.dataset.filter !== 'all') setFilter('all');
    const row = note.closest('.row');
    document.querySelectorAll('.row-focus').forEach(el => el.classList.remove('row-focus'));
    document.querySelectorAll('mark.hl-active').forEach(el => el.classList.remove('hl-active'));
    document.querySelectorAll('.note.pulse').forEach(el => el.classList.remove('pulse'));
    if (row) row.classList.add('row-focus');
    document.querySelectorAll(`mark[data-cid="${{cid}}"]`).forEach(m => m.classList.add('hl-active'));
    note.classList.add('pulse');
    note.scrollIntoView({{ behavior: 'smooth', block: 'center' }});
    setTimeout(() => note.classList.remove('pulse'), 1600);
  }}

  // ---- Popovers ----
  const popModel = document.getElementById('pop-model');
  const btnModel = document.getElementById('btn-model-cfg');
  const popExport = document.getElementById('pop-export');
  const btnExport = document.getElementById('btn-export');
  const popQueue = document.getElementById('pop-queue');
  const btnQueue = document.getElementById('btn-queue');
  const popRevs = document.getElementById('pop-revs');

  function closePopovers() {{
    popModel.hidden = true; btnModel.setAttribute('aria-expanded', 'false');
    popExport.hidden = true; btnExport.setAttribute('aria-expanded', 'false');
    popQueue.hidden = true; btnQueue.setAttribute('aria-expanded', 'false');
    popRevs.hidden = true; editCountEl.setAttribute('aria-expanded', 'false');
  }}

  editCountEl.addEventListener('click', e => {{
    e.stopPropagation();
    const open = popRevs.hidden;
    closePopovers();
    if (open) {{
      const hasPending = (state.revisions || []).some(r => r.status === 'pending');
      activeRevTab = hasPending ? 'pending' : 'archived';
      renderRevisionsPopover();
    }}
    popRevs.hidden = !open;
    editCountEl.setAttribute('aria-expanded', String(open));
  }});

  document.getElementById('btn-next-pending').addEventListener('click', e => {{
    e.stopPropagation();
    closePopovers();
    jumpNextPending();
  }});

  popRevs.addEventListener('click', e => e.stopPropagation());
  document.querySelectorAll('[data-rev-tab]').forEach(btn => {{
    btn.addEventListener('click', () => {{
      activeRevTab = btn.dataset.revTab;
      renderRevisionsPopover();
    }});
  }});

  btnQueue.addEventListener('click', e => {{
    e.stopPropagation();
    const open = popQueue.hidden;
    closePopovers();
    popQueue.hidden = !open;
    btnQueue.setAttribute('aria-expanded', String(open));
  }});

  popQueue.addEventListener('click', e => e.stopPropagation());

  document.getElementById('btn-queue-clear').addEventListener('click', () => {{
    state.queue = [];
    syncQueueUI();
    persistState();
  }});

  document.getElementById('btn-queue-copy').addEventListener('click', async () => {{
    const txt = buildQueuePrompt();
    if (!txt) return;
    try {{ await navigator.clipboard.writeText(txt); }} catch (_) {{}}
    const b = document.getElementById('btn-queue-copy');
    b.textContent = '已复制';
    setTimeout(() => {{ b.textContent = '复制指令'; }}, 1200);
  }});

  btnModel.addEventListener('click', e => {{
    e.stopPropagation();
    const open = popModel.hidden;
    closePopovers();
    popModel.hidden = !open;
    btnModel.setAttribute('aria-expanded', String(open));
  }});

  btnExport.addEventListener('click', e => {{
    e.stopPropagation();
    const open = popExport.hidden;
    closePopovers();
    popExport.hidden = !open;
    btnExport.setAttribute('aria-expanded', String(open));
  }});

  popModel.addEventListener('click', e => e.stopPropagation());
  popExport.addEventListener('click', e => e.stopPropagation());
  document.addEventListener('click', closePopovers);

  // Settings inputs
  ['cfg-url', 'cfg-key', 'cfg-model'].forEach(id => {{
    const el = document.getElementById(id);
    el.addEventListener('input', () => {{
      state.settings.baseUrl = document.getElementById('cfg-url').value.trim();
      state.settings.apiKey = document.getElementById('cfg-key').value.trim();
      state.settings.model = document.getElementById('cfg-model').value.trim();
      syncModelDot();
      persistState();
    }});
  }});

  document.querySelectorAll('[data-preset]').forEach(btn => {{
    btn.addEventListener('click', () => {{
      const p = PRESETS[btn.dataset.preset];
      if (!p) return;
      state.settings.baseUrl = p.baseUrl;
      if (p.apiKey !== undefined) state.settings.apiKey = p.apiKey;
      syncSettingsUI();
      persistState();
    }});
  }});

  document.querySelectorAll('.swatch[data-color]').forEach(btn => {{
    btn.addEventListener('click', () => {{
      applyColor(btn.dataset.color);
      persistState();
    }});
  }});

  document.getElementById('btn-fetch-models').addEventListener('click', async () => {{
    const st = document.getElementById('cfg-status');
    if (!hasServer) {{
      st.className = 'cfg-status err';
      st.textContent = '请通过 http://127.0.0.1:8765/ 打开以连接模型服务';
      return;
    }}
    st.className = 'cfg-status';
    st.textContent = '正在连接…';
    try {{
      const res = await fetch(`${{API_BASE}}/api/models`, {{
        method: 'POST',
        headers: {{ 'Content-Type': 'application/json' }},
        body: JSON.stringify({{ baseUrl: state.settings.baseUrl, apiKey: state.settings.apiKey }})
      }});
      const data = await res.json();
      if (!res.ok || !data.ok) {{
        st.className = 'cfg-status err';
        st.textContent = data.error || '连接失败';
        return;
      }}
      const dl = document.getElementById('cfg-model-list');
      dl.innerHTML = '';
      (data.models || []).forEach(m => {{
        const opt = document.createElement('option');
        opt.value = m;
        dl.appendChild(opt);
      }});
      if (!state.settings.model && data.models && data.models.length) {{
        state.settings.model = data.models[0];
        document.getElementById('cfg-model').value = data.models[0];
        syncModelDot();
        persistState();
      }}
      st.className = 'cfg-status ok';
      st.textContent = `已连接，可用模型 ${{data.models.length}} 个`;
    }} catch (err) {{
      st.className = 'cfg-status err';
      st.textContent = `连接失败：${{err.message}}`;
    }}
  }});

  function exportDocx(mode) {{
    closePopovers();
    if (!hasServer) {{
      alert('导出 Word 需通过本地服务打开：http://127.0.0.1:8765/');
      return;
    }}
    const color = encodeURIComponent(state.settings.revisionColor || '#1d4ed8');
    window.location.href = `${{API_BASE}}/api/export?mode=${{encodeURIComponent(mode)}}&color=${{color}}`;
  }}

  document.querySelectorAll('[data-export]').forEach(btn => {{
    btn.addEventListener('click', () => exportDocx(btn.dataset.export));
  }});

  // ---- Delegated Clicks & Double-Click ----
  document.addEventListener('click', e => {{
    const fBtn = e.target.closest('button[data-filter]');
    if (fBtn) return setFilter(fBtn.dataset.filter);

    const tBtn = e.target.closest('button[data-toggle]');
    if (tBtn) return setToggle(tBtn.dataset.toggle);

    const jBtn = e.target.closest('button[data-jump]');
    if (jBtn) return jumpTo(jBtn.dataset.jump);

    const eBtn = e.target.closest('button[data-edit-block]');
    if (eBtn) return openInlineEditor(eBtn.dataset.editBlock);

    const aBtn = e.target.closest('button[data-accept-block]');
    if (aBtn) {{
      const hit = findPendingChangeForBlock(aBtn.dataset.acceptBlock);
      if (hit) decideChange(hit.rev.id, hit.change.blockId, 'accepted');
      return;
    }}

    const xBtn = e.target.closest('button[data-reject-block]');
    if (xBtn) {{
      const hit = findPendingChangeForBlock(xBtn.dataset.rejectBlock);
      if (hit) decideChange(hit.rev.id, hit.change.blockId, 'rejected');
      return;
    }}

    const qBtn = e.target.closest('button[data-queue-toggle]');
    if (qBtn) return toggleQueue(qBtn.dataset.queueToggle);

    const cBtn = e.target.closest('button[data-open-chat]');
    if (cBtn) {{
      const cid = cBtn.dataset.openChat;
      const drawer = document.querySelector(`[data-chat-drawer="${{cid}}"]`);
      if (!drawer) return;
      const willOpen = drawer.hidden;
      drawer.hidden = !willOpen;
      cBtn.setAttribute('aria-expanded', String(willOpen));
      if (willOpen) renderChatDrawer(cid);
      return;
    }}

    const pin = e.target.closest('button.pin[data-cid], mark[data-cid]');
    if (pin) return jumpTo(pin.dataset.cid);
  }});

  document.addEventListener('dblclick', e => {{
    if (e.target.closest('button, input, textarea, a')) return;
    const target = e.target.closest('[data-block-text]');
    if (target) openInlineEditor(target.dataset.blockText);
  }});

  document.addEventListener('change', e => {{
    if (e.target.classList.contains('note-check')) {{
      state.done[e.target.dataset.cid] = e.target.checked;
      syncDone();
      persistState();
    }}
  }});

  function applyServerState(srv, isLiveUpdate) {{
    const prevEdits = state.edits || {{}};
    const prevChats = state.chats || {{}};
    const nextEdits = srv.edits || {{}};
    const nextChats = srv.chats || {{}};
    state.edits = nextEdits;
    state.done = srv.done || {{}};
    state.chats = nextChats;
    state.queue = Array.isArray(srv.queue) ? srv.queue : [];
    state.revisions = Array.isArray(srv.revisions) ? srv.revisions : [];
    if (srv.settings) Object.assign(state.settings, srv.settings);

    if (!isLiveUpdate) {{
      syncSettingsUI();
    }} else if (srv.settings && srv.settings.revisionColor) {{
      applyColor(srv.settings.revisionColor);
    }}

    const touched = new Set([...Object.keys(prevEdits), ...Object.keys(nextEdits)]);
    let newestBid = null;
    touched.forEach(bid => {{
      const row = document.getElementById(bid);
      if (row && row.querySelector('.inline-editor')) return;
      const before = prevEdits[bid] && prevEdits[bid].text;
      const after = nextEdits[bid] && nextEdits[bid].text;
      if (!isLiveUpdate || before !== after) {{
        renderBlockView(bid);
        if (isLiveUpdate && after && after !== before) newestBid = bid;
      }}
    }});

    Object.keys(manifest.reviews).forEach(cid => {{
      syncChatBadge(cid);
      const drawer = document.querySelector(`[data-chat-drawer="${{cid}}"]`);
      if (isLiveUpdate && drawer && !drawer.hidden) {{
        const draftTa = drawer.querySelector('.chat-form textarea');
        const draftVal = draftTa ? draftTa.value : '';
        const focused = draftTa && document.activeElement === draftTa;
        renderChatDrawer(cid);
        const newTa = drawer.querySelector('.chat-form textarea');
        if (newTa && draftVal) newTa.value = draftVal;
        if (newTa && focused) newTa.focus();
      }}
    }});

    syncQueueUI();
    syncEditCount();
    if (!popRevs.hidden) renderRevisionsPopover();
    syncDone();
    if (isLiveUpdate) {{
      setSaveBanner('已同步');
      if (newestBid) {{
        jumpToChange(newestBid);
      }}
    }}
  }}

  let lastHtmlVersion = 0;

  async function pollServerState() {{
    if (!hasServer || savingInFlight || document.hidden) return;
    try {{
      const res = await fetch(`${{API_BASE}}/api/state`, {{ cache: 'no-store' }});
      if (!res.ok) return;
      const payload = await res.json();
      if (!payload || !payload.hasServer) return;
      if (typeof payload.htmlVersion === 'number' && lastHtmlVersion && payload.htmlVersion !== lastHtmlVersion) {{
        location.reload();
        return;
      }}
      if (typeof payload.version === 'number' && payload.version !== lastServerVersion) {{
        lastServerVersion = payload.version;
        applyServerState(payload.state || {{}}, true);
      }}
    }} catch (_) {{}}
  }}

  // ---- Hydrate State (server first, localStorage fallback) ----
  async function init() {{
    try {{
      const localRaw = localStorage.getItem(LOCAL_KEY);
    if (localRaw) {{
      const parsed = JSON.parse(localRaw);
      if (parsed.edits) state.edits = parsed.edits;
      if (parsed.done) state.done = parsed.done;
      if (parsed.chats) state.chats = parsed.chats;
      if (Array.isArray(parsed.queue)) state.queue = parsed.queue;
      if (Array.isArray(parsed.revisions)) state.revisions = parsed.revisions;
      if (parsed.settings) Object.assign(state.settings, parsed.settings);
    }}
    }} catch (_) {{}}

    try {{
      const res = await fetch(`${{API_BASE}}/api/state`, {{ cache: 'no-store' }});
      if (res.ok) {{
        const payload = await res.json();
        if (payload && payload.hasServer) {{
          hasServer = true;
          lastServerVersion = typeof payload.version === 'number' ? payload.version : 0;
          lastHtmlVersion = typeof payload.htmlVersion === 'number' ? payload.htmlVersion : 0;
          applyServerState(payload.state || {{}}, false);
          setInterval(pollServerState, 1500);
          window.addEventListener('focus', pollServerState);
          document.addEventListener('visibilitychange', () => {{ if (!document.hidden) pollServerState(); }});
          return;
        }}
      }}
    }} catch (_) {{}}

    syncSettingsUI();
    Object.keys(state.edits).forEach(renderBlockView);
    Object.keys(manifest.reviews).forEach(syncChatBadge);
    syncQueueUI();
    syncEditCount();
    syncDone();
  }}

  init();

  // ---- Anchored 4-Step First-Time Tour ----
  const TOUR_KEY = 'revisedesk_tour_done_v1';
  let tourIdx = -1;
  let tourRing = null;
  let tourCard = null;

  function getTourSteps() {{
    return [
      {{
        find: () => document.querySelector('mark.hl-r1, mark.hl-r2') || document.querySelector('.row.annotated .paper-col'),
        title: '句内精准高亮与直接编辑',
        body: '橙/蓝高亮标出审稿人对应的具体句子，点编号徽标可双向定位；双击任意英文段落即可直接手动编辑。',
        prefer: 'bottom'
      }},
      {{
        find: () => document.querySelector('.note .note-q-btn'),
        title: '点击「+ 待改」联动左侧 AI',
        body: '勾选要修改的审稿条目（点旁边的「讨论」可写补充要求），随后在左侧对 AI 发「改」，右侧自动热同步修订。',
        prefer: 'left'
      }},
      {{
        find: () => (!editCountEl.hidden ? editCountEl : counterEl),
        title: '逐词审阅、归档与随时撤回',
        body: 'AI 改完后这里会弹出「待审」和「下一条 ↓」，正文显示删除线与彩色新增，确认归档后仍可按批次一键撤回。',
        prefer: 'bottom'
      }},
      {{
        find: () => document.getElementById('btn-export'),
        title: '一键导出 4 种期刊 Word',
        body: '支持导出 Word 原生修订版（含删除线）、标色修订版、干净终稿，以及规范的《Response to Reviewers》回复表。',
        prefer: 'bottom'
      }}
    ];
  }}

  function closeTour(markSeen) {{
    tourIdx = -1;
    if (tourRing) {{ tourRing.remove(); tourRing = null; }}
    if (tourCard) {{ tourCard.remove(); tourCard = null; }}
    if (markSeen) {{
      try {{ localStorage.setItem(TOUR_KEY, '1'); }} catch (_) {{}}
    }}
  }}

  function positionTour() {{
    if (tourIdx < 0 || !tourRing || !tourCard) return;
    const steps = getTourSteps();
    const step = steps[tourIdx];
    const target = step && step.find();
    if (!target) return closeTour(true);

    const rect = target.getBoundingClientRect();
    const pad = 5;
    const rx = Math.max(4, rect.left - pad);
    const ry = Math.max(4, rect.top - pad);
    const rw = Math.min(window.innerWidth - 8, rect.width + pad * 2);
    const rh = Math.min(window.innerHeight - 8, rect.height + pad * 2);

    tourRing.style.left = rx + 'px';
    tourRing.style.top = ry + 'px';
    tourRing.style.width = rw + 'px';
    tourRing.style.height = rh + 'px';

    const cw = 300;
    const ch = tourCard.offsetHeight || 168;
    const gap = 14;
    let side = step.prefer || 'bottom';
    let cx = 0, cy = 0;

    if (side === 'left' && rx - cw - gap > 12) {{
      cx = rx - cw - gap;
      cy = Math.max(12, Math.min(window.innerHeight - ch - 12, ry + rh / 2 - ch / 2));
    }} else if (side === 'bottom' && ry + rh + ch + gap < window.innerHeight - 10) {{
      cx = Math.max(12, Math.min(window.innerWidth - cw - 12, rx + rw / 2 - cw / 2));
      cy = ry + rh + gap;
    }} else if (ry - ch - gap > 12) {{
      side = 'top';
      cx = Math.max(12, Math.min(window.innerWidth - cw - 12, rx + rw / 2 - cw / 2));
      cy = ry - ch - gap;
    }} else {{
      side = 'bottom';
      cx = Math.max(12, Math.min(window.innerWidth - cw - 12, rx + rw / 2 - cw / 2));
      cy = Math.min(window.innerHeight - ch - 12, ry + rh + gap);
    }}

    tourCard.dataset.side = side;
    tourCard.style.left = Math.round(cx) + 'px';
    tourCard.style.top = Math.round(cy) + 'px';

    const arrow = tourCard.querySelector('.tour-arrow');
    if (arrow) {{
      if (side === 'bottom' || side === 'top') {{
        const ax = Math.max(16, Math.min(cw - 24, (rx + rw / 2) - cx - 5));
        arrow.style.left = Math.round(ax) + 'px';
        arrow.style.top = '';
      }} else {{
        const ay = Math.max(16, Math.min(ch - 24, (ry + rh / 2) - cy - 5));
        arrow.style.top = Math.round(ay) + 'px';
        arrow.style.left = '';
      }}
    }}
  }}

  function showTourStep(idx) {{
    const steps = getTourSteps();
    if (idx < 0 || idx >= steps.length) return closeTour(true);
    const step = steps[idx];
    const target = step.find();
    if (!target) return closeTour(true);

    tourIdx = idx;
    if (!tourRing) {{
      tourRing = document.createElement('div');
      tourRing.className = 'tour-ring';
      document.body.appendChild(tourRing);
    }}
    if (!tourCard) {{
      tourCard = document.createElement('div');
      tourCard.className = 'tour-card';
      tourCard.setAttribute('role', 'dialog');
      document.body.appendChild(tourCard);
    }}

    const isLast = idx === steps.length - 1;
    const dots = steps.map((_, i) => `<span class="tour-dot${{i === idx ? ' active' : ''}}"></span>`).join('');
    tourCard.innerHTML =
      `<div class="tour-arrow"></div>` +
      `<div class="tour-top"><span class="tour-step-lbl">${{idx + 1}} / ${{steps.length}}</span>` +
      `<button type="button" class="tour-skip" data-tour-skip>跳过</button></div>` +
      `<h4 class="tour-title">${{step.title}}</h4>` +
      `<p class="tour-body">${{step.body}}</p>` +
      `<div class="tour-foot"><div class="tour-dots">${{dots}}</div><div class="tour-btns">` +
      (idx > 0 ? `<button type="button" class="tour-btn" data-tour-prev>上一步</button>` : '') +
      `<button type="button" class="tour-btn tour-btn-next" data-tour-next>${{isLast ? '开始修订 ✓' : '下一步 →'}}</button>` +
      `</div></div>`;

    tourCard.querySelector('[data-tour-skip]').addEventListener('click', () => closeTour(true));
    const prevBtn = tourCard.querySelector('[data-tour-prev]');
    if (prevBtn) prevBtn.addEventListener('click', () => showTourStep(idx - 1));
    tourCard.querySelector('[data-tour-next]').addEventListener('click', () => isLast ? closeTour(true) : showTourStep(idx + 1));

    const r = target.getBoundingClientRect();
    const inView = r.top >= 64 && r.bottom <= window.innerHeight - 24;
    if (!inView && !target.closest('.bar')) {{
      target.scrollIntoView({{ behavior: 'instant', block: 'center' }});
    }}
    requestAnimationFrame(positionTour);
  }}

  window.addEventListener('resize', positionTour);
  window.addEventListener('scroll', positionTour, {{ passive: true }});
  document.addEventListener('keydown', e => {{
    if (tourIdx < 0) return;
    if (e.key === 'Escape') closeTour(true);
    else if (e.key === 'ArrowRight' || e.key === 'Enter') {{
      e.preventDefault();
      const steps = getTourSteps();
      tourIdx >= steps.length - 1 ? closeTour(true) : showTourStep(tourIdx + 1);
    }}
  }});

  const tourReplayBtn = document.getElementById('btn-tour-replay');
  if (tourReplayBtn) tourReplayBtn.addEventListener('click', () => showTourStep(0));

  // Auto-launch once after entering an enriched multi-project workbench
  const isHubProject = Boolean(document.querySelector('.back-hub-link'));
  const isUnenriched = Boolean(document.getElementById('btn-enrich'));
  if (isHubProject && !isUnenriched) {{
    let seen = false;
    try {{ seen = localStorage.getItem(TOUR_KEY) === '1'; }} catch (_) {{}}
    if (!seen) setTimeout(() => showTourStep(0), 420);
  }}

  window.ReviewWorkbench = {{
    setFilter,
    toggle: setToggle,
    jumpTo,
    jumpToChange,
    editBlock,
    revertBlock,
    openInlineEditor,
    toggleQueue,
    upsertQueue,
    decideChange,
    archiveRevision,
    revertRevision,
    restoreRevision,
    applyProposal: (reviewId, blockId, revisedText) => editBlock(blockId, revisedText, {{ reviewId }}),
    setRevisionColor: hex => {{ applyColor(hex); persistState(); }},
    exportDocx,
    getState: () => structuredClone(state),
    getManifest: () => manifest
  }};
}})();
</script>
</body>
</html>
"""

    return page


if __name__ == "__main__":
    build_html()
