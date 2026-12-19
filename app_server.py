#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""ReviseDesk multi-project local app server (Commercial-ready edition).

Runs independently on port 8766 (without touching the existing manuscript server on 8765):
  - GET  /                              : Guided manuscript & peer-review upload onboarding + Project Hub
  - POST /api/preview-manuscript        : Instant local .docx/.txt/.md parse preview
  - POST /api/preview-reviews           : Instant local review file / pasted email parse preview
  - GET  /api/projects                  : List all local revision projects
  - POST /api/projects                  : Create new revision project and build its workbench HTML
  - DELETE /api/projects/<pid>          : Delete a project
  - GET  /p/<pid>/                      : Open a project's revision workbench
  - GET/POST /p/<pid>/api/state         : Per-project atomic persistence + live sync
  - GET  /p/<pid>/api/export?mode=...   : Per-project 4-mode Word export (track / marked / clean / response)
  - POST /p/<pid>/api/models & /chat    : OpenAI-compatible AI proxy (DeepSeek / OpenAI / Ollama / relays)
"""

from __future__ import annotations

import argparse
import base64
import json
import os
import re
import shutil
import threading
import time
import urllib.parse
from http import HTTPStatus
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer

from build_workbench import build_html_from_data
from docx_exporter import build_docx_bytes, build_response_docx_bytes
from docx_parser import build_project_data, extract_text_from_upload, parse_manuscript, parse_reviews_text
from server import build_system_prompt, extract_proposal, normalize_base_url, proxy_http_json

WORKSPACE = os.path.dirname(os.path.abspath(__file__))
ONBOARDING_HTML = os.path.join(WORKSPACE, "onboarding.html")
PROJECTS_DIR = os.path.join(WORKSPACE, "projects")

STATE_LOCK = threading.Lock()

DEFAULT_PROJECT_STATE = {
    "edits": {},
    "done": {},
    "chats": {},
    "responses": {},
    "queue": [],
    "revisions": [],
    "settings": {
        "baseUrl": "http://127.0.0.1:11434/v1",
        "apiKey": "",
        "model": "",
        "revisionColor": "#1d4ed8",
    },
}


def _safe_slug(text: str) -> str:
    s = re.sub(r"[^a-zA-Z0-9_-]+", "-", (text or "project").strip()).strip("-").lower()
    return (s[:40] or "project")


def _project_dir(pid: str) -> str | None:
    if not re.fullmatch(r"[a-zA-Z0-9_-]{1,64}", pid or ""):
        return None
    p = os.path.join(PROJECTS_DIR, pid)
    return p if os.path.isdir(p) else None


def _load_proj_data(pdir: str) -> dict:
    with open(os.path.join(pdir, "workbench_data.json"), "r", encoding="utf-8") as f:
        return json.load(f)


def _load_proj_state(pdir: str) -> dict:
    spath = os.path.join(pdir, "workbench_state.json")
    with STATE_LOCK:
        if not os.path.exists(spath):
            return json.loads(json.dumps(DEFAULT_PROJECT_STATE))
        try:
            with open(spath, "r", encoding="utf-8") as f:
                st = json.load(f)
        except Exception:
            st = {}
        merged = json.loads(json.dumps(DEFAULT_PROJECT_STATE))
        for k in ("edits", "done", "chats", "responses"):
            if isinstance(st.get(k), dict):
                merged[k] = st[k]
        if isinstance(st.get("queue"), list):
            merged["queue"] = st["queue"]
        if isinstance(st.get("revisions"), list):
            merged["revisions"] = st["revisions"]
        if isinstance(st.get("settings"), dict):
            merged["settings"].update(st["settings"])
        return merged


def _save_proj_state(pdir: str, state: dict) -> dict:
    spath = os.path.join(pdir, "workbench_state.json")
    with STATE_LOCK:
        existing_responses = {}
        if os.path.exists(spath):
            try:
                with open(spath, "r", encoding="utf-8") as f:
                    prev = json.load(f)
                if isinstance(prev.get("responses"), dict):
                    existing_responses = prev["responses"]
            except Exception:
                pass
        merged = json.loads(json.dumps(DEFAULT_PROJECT_STATE))
        for k in ("edits", "done", "chats"):
            if isinstance(state.get(k), dict):
                merged[k] = state[k]
        merged["responses"] = state["responses"] if isinstance(state.get("responses"), dict) else existing_responses
        if isinstance(state.get("queue"), list):
            merged["queue"] = state["queue"]
        if isinstance(state.get("revisions"), list):
            merged["revisions"] = state["revisions"]
        if isinstance(state.get("settings"), dict):
            merged["settings"].update(state["settings"])
        tmp = spath + ".tmp"
        with open(tmp, "w", encoding="utf-8") as f:
            json.dump(merged, f, ensure_ascii=False, indent=2)
        os.replace(tmp, spath)
        return merged


def _mtime(path: str) -> float:
    try:
        return os.path.getmtime(path)
    except OSError:
        return 0.0


def detect_local_ai_config() -> dict | None:
    """Inspect standard user environment variables and local Ollama/LM Studio endpoints."""
    env_candidates = [
        ("DEEPSEEK_API_KEY", "DEEPSEEK_BASE_URL", "https://api.deepseek.com/v1", "deepseek-chat", "DeepSeek 环境变量"),
        ("OPENAI_API_KEY", "OPENAI_BASE_URL", "https://api.openai.com/v1", "gpt-4o", "OpenAI 环境变量"),
        ("OPENROUTER_API_KEY", "OPENROUTER_BASE_URL", "https://openrouter.ai/api/v1", "openai/gpt-4o", "OpenRouter 环境变量"),
        ("SILICONFLOW_API_KEY", "SILICONFLOW_BASE_URL", "https://api.siliconflow.cn/v1", "deepseek-ai/DeepSeek-V3", "SiliconFlow 环境变量"),
    ]
    for key_var, url_var, default_url, default_model, label in env_candidates:
        val = (os.environ.get(key_var) or "").strip()
        if val:
            base_url = (os.environ.get(url_var) or default_url).strip()
            masked = f"{val[:4]}…{val[-4:]}" if len(val) >= 10 else "已配置"
            return {
                "source": key_var,
                "label": label,
                "baseUrl": base_url,
                "model": default_model,
                "detail": f"检测到 {key_var} ({masked})，服务端自动安全复用，无需重复输入 Key",
            }

    local_runtimes = [
        ("ollama", "Ollama 本地模型", "http://127.0.0.1:11434/v1"),
        ("lmstudio", "LM Studio 本地模型", "http://127.0.0.1:1234/v1"),
    ]
    for src, label, base_url in local_runtimes:
        status, res = proxy_http_json(f"{base_url}/models", method="GET", api_key="", timeout=1.5)
        if status == 200 and isinstance(res, dict):
            models = [item.get("id") for item in res.get("data", []) if isinstance(item, dict) and item.get("id")]
            return {
                "source": src,
                "label": label,
                "baseUrl": base_url,
                "model": models[0] if models else "",
                "detail": f"本机服务在线，发现 {len(models)} 个可用模型" if models else "本机服务在线",
            }
    return None


def write_agent_guide(pdir: str, manuscript_id: str) -> None:
    guide = f"""# ReviseDesk AI 助手联动规范（{manuscript_id}）

本项目支持「左侧 AI 对话 · 右侧工作台实时热同步」免 API 协作模式。

## 工作流
1. 用户在右侧网页点击审稿意见卡片的 **+ 待改**（或在「讨论」中输入备注后点「加入待改」），内容会实时保存到本目录的 `workbench_state.json -> queue`。
2. 当用户在左侧对话框发送 **「改」** 时，请按以下步骤执行：
   - 读取 `workbench_state.json`（关注 `queue` 与 `chats`）及 `workbench_data.json`（获取原文 `plainEn` 与审稿意见）。
   - 为每条待改意见选择独立配色（`#7c3aed`, `#1d4ed8`, `#0f766e`, `#b45309`, `#be185d`, `#4338ca`, `#c2410c`, `#0369a1`）。
   - 做精准逐词英文改写（不编造未提供的统计值，缺数据用 `[待补: ...]` 占位）。
   - 原子写入 `workbench_state.json`：
     - 更新 `edits[blockId]`（`text`, `color`, `sourceReviewId`, `updatedAt`）
     - 向 `revisions` 追加一条 `status: "pending"` 批次（含每处 `blockId`, `section`, `before`, `after`, `snippet`, `decision: "pending"`）
     - 向 `responses[reviewId]` 写入对应正式英文审稿回复（供导出《Response to Reviewers》表自动填充）
     - 向 `chats[reviewId]` 追加中文修改说明并清空已处理的 `queue` 条目
3. 右侧工作台每 1.5 秒自动轮询并渲染 Word 修订风格的删除线 + 彩色新增对比，支持逐条定位、勾选归档、一键撤回以及导出 4 种 `.docx` 文件。
"""
    with open(os.path.join(pdir, "AI_AGENT_GUIDE.md"), "w", encoding="utf-8") as f:
        f.write(guide)


def ensure_projects_dir() -> None:
    os.makedirs(PROJECTS_DIR, exist_ok=True)


def list_projects() -> list[dict]:
    os.makedirs(PROJECTS_DIR, exist_ok=True)
    items = []
    for pid in sorted(os.listdir(PROJECTS_DIR)):
        pdir = os.path.join(PROJECTS_DIR, pid)
        dpath = os.path.join(pdir, "workbench_data.json")
        if not os.path.isfile(dpath):
            continue
        try:
            data = _load_proj_data(pdir)
            st = _load_proj_state(pdir)
            meta = {}
            mpath = os.path.join(pdir, "meta.json")
            if os.path.isfile(mpath):
                with open(mpath, "r", encoding="utf-8") as f:
                    meta = json.load(f)
            reviews = data.get("reviews", {})
            done = st.get("done", {})
            done_cnt = sum(1 for cid in reviews if done.get(cid))
            title = data.get("manuscriptTitle") or ""
            if not title:
                for sec in data.get("sections", []):
                    for b in sec.get("blocks", []):
                        if b.get("id") == "b-title":
                            title = b.get("plainEn", "")
                            break
            items.append({
                "id": pid,
                "manuscriptId": data.get("manuscriptId", pid),
                "title": title or pid,
                "journalName": data.get("journalName", ""),
                "totalReviews": len(reviews),
                "doneReviews": done_cnt,
                "protected": bool(meta.get("protected", False)),
                "createdAt": meta.get("createdAt", _mtime(dpath)),
                "url": f"/p/{pid}/",
            })
        except Exception:
            continue
    items.sort(key=lambda x: x["createdAt"], reverse=True)
    return items


class AppHandler(BaseHTTPRequestHandler):
    def log_message(self, fmt, *args):
        print(f"[ReviseDesk] {self.address_string()} - {fmt % args}", flush=True)

    def _send_json(self, obj: dict, status: int = 200):
        raw = json.dumps(obj, ensure_ascii=False).encode("utf-8")
        self.send_response(status)
        self.send_header("Content-Type", "application/json; charset=utf-8")
        self.send_header("Content-Length", str(len(raw)))
        self.send_header("Cache-Control", "no-store")
        self.end_headers()
        self.wfile.write(raw)

    def _send_html_file(self, fpath: str):
        if not os.path.isfile(fpath):
            self._send_json({"ok": False, "error": "Page not found"}, status=404)
            return
        with open(fpath, "rb") as f:
            raw = f.read()
        self.send_response(HTTPStatus.OK)
        self.send_header("Content-Type", "text/html; charset=utf-8")
        self.send_header("Content-Length", str(len(raw)))
        self.send_header("Cache-Control", "no-store")
        self.end_headers()
        self.wfile.write(raw)

    def _read_json(self) -> dict:
        length = int(self.headers.get("Content-Length", "0"))
        if length <= 0:
            return {}
        if length > 40 * 1024 * 1024:
            raise ValueError("上传文件过大（上限 40MB）")
        raw = self.rfile.read(length)
        return json.loads(raw.decode("utf-8"))

    def do_GET(self):
        parsed = urllib.parse.urlparse(self.path)
        path = parsed.path

        if path == "/favicon.ico":
            self.send_response(HTTPStatus.NO_CONTENT)
            self.end_headers()
            return

        if path in ("/", "/index.html"):
            self._send_html_file(ONBOARDING_HTML)
            return

        if path == "/api/projects":
            self._send_json({"ok": True, "projects": list_projects()})
            return

        if path == "/api/detect-ai":
            self._send_json({"ok": True, "found": detect_local_ai_config()})
            return

        m_st = re.match(r"^/api/projects/([^/]+)/status$", path)
        if m_st:
            pid = m_st.group(1)
            pdir = _project_dir(pid)
            if not pdir:
                self._send_json({"ok": False, "error": "Project not found"}, status=404)
                return
            data = _load_proj_data(pdir)
            revs = list((data.get("reviews") or {}).values())
            zh_done = sum(1 for r in revs if (r.get("zh") or "").strip())
            enriched = bool(data.get("enriched"))
            self._send_json({
                "ok": True,
                "id": pid,
                "enriched": enriched,
                "zhCount": zh_done,
                "totalReviews": len(revs),
                "url": f"/p/{pid}/",
            })
            return

        # Per-project routes: /p/<pid>/...
        m = re.match(r"^/p/([^/]+)(/.*)?$", path)
        if m:
            pid = m.group(1)
            sub = m.group(2) or "/"
            pdir = _project_dir(pid)
            if not pdir:
                self._send_json({"ok": False, "error": "Project not found"}, status=404)
                return

            if sub in ("/", "/index.html"):
                self._send_html_file(os.path.join(pdir, "index.html"))
                return

            if sub == "/api/state":
                self._send_json({
                    "ok": True,
                    "hasServer": True,
                    "version": _mtime(os.path.join(pdir, "workbench_state.json")),
                    "htmlVersion": _mtime(os.path.join(pdir, "index.html")),
                    "state": _load_proj_state(pdir),
                })
                return

            if sub == "/api/export":
                qs = urllib.parse.parse_qs(parsed.query)
                mode = (qs.get("mode") or ["track"])[0]
                if mode not in ("track", "marked", "clean", "response"):
                    mode = "track"
                st = _load_proj_state(pdir)
                data = _load_proj_data(pdir)
                ms_id = re.sub(r"[^A-Za-z0-9_.-]+", "_", data.get("manuscriptId", pid))
                color = (qs.get("color") or [st.get("settings", {}).get("revisionColor", "#1d4ed8")])[0]
                if mode == "response":
                    docx_bytes = build_response_docx_bytes(data, st, submitted_title=data.get("manuscriptTitle", ""))
                    filename = f"{ms_id}_response_to_reviewers.docx"
                else:
                    docx_bytes = build_docx_bytes(data, st, os.path.join(pdir, "media"), mode=mode, color=color)
                    suffix_map = {"track": "track_changes", "marked": "revised_marked", "clean": "revised_clean"}
                    filename = f"{ms_id}_{suffix_map[mode]}.docx"
                self.send_response(HTTPStatus.OK)
                self.send_header("Content-Type", "application/vnd.openxmlformats-officedocument.wordprocessingml.document")
                self.send_header("Content-Disposition", f'attachment; filename="{filename}"')
                self.send_header("Content-Length", str(len(docx_bytes)))
                self.send_header("Cache-Control", "no-store")
                self.end_headers()
                self.wfile.write(docx_bytes)
                return

        self._send_json({"ok": False, "error": "Not found"}, status=404)

    def do_POST(self):
        parsed = urllib.parse.urlparse(self.path)
        path = parsed.path

        try:
            body = self._read_json()
        except Exception as e:
            self._send_json({"ok": False, "error": f"请求解析失败：{e}"}, status=400)
            return

        if path == "/api/preview-manuscript":
            try:
                fn = body.get("filename", "manuscript.docx")
                raw = base64.b64decode(body.get("contentBase64", ""))
                res = parse_manuscript(fn, raw, media_out_dir=None)
                self._send_json({"ok": True, "title": res["title"], "stats": res["stats"]})
            except Exception as e:
                self._send_json({"ok": False, "error": str(e)}, status=400)
            return

        if path == "/api/preview-reviews":
            try:
                raw_text = (body.get("rawText") or "").strip()
                if not raw_text and body.get("contentBase64"):
                    raw_bytes = base64.b64decode(body["contentBase64"])
                    raw_text = extract_text_from_upload(body.get("filename", "reviews.txt"), raw_bytes)
                parsed_rv = parse_reviews_text(raw_text)
                sample = [
                    {
                        "id": cid,
                        "reviewer": r["reviewer"],
                        "num": r["num"],
                        "severity": r["severity"],
                        "preview": r["en"][:95] + ("…" if len(r["en"]) > 95 else ""),
                    }
                    for cid, r in list(parsed_rv["reviews"].items())[:5]
                ]
                self._send_json({
                    "ok": True,
                    "manuscriptId": parsed_rv["manuscriptId"],
                    "stats": parsed_rv["stats"],
                    "sample": sample,
                    "extractedText": raw_text,
                })
            except Exception as e:
                self._send_json({"ok": False, "error": str(e)}, status=400)
            return

        if path == "/api/projects":
            try:
                ms_fn = body.get("manuscriptFilename", "manuscript.docx")
                ms_bytes = base64.b64decode(body.get("manuscriptBase64", ""))
                rv_text = (body.get("reviewsText") or "").strip()
                if not rv_text and body.get("reviewsBase64"):
                    rv_text = extract_text_from_upload(
                        body.get("reviewsFilename", "reviews.txt"),
                        base64.b64decode(body["reviewsBase64"]),
                    )
                ms_id = (body.get("manuscriptId") or "").strip()
                journal = (body.get("journalName") or "").strip()
                submitted_title = (body.get("submittedTitle") or "").strip()

                base_slug = _safe_slug(ms_id or os.path.splitext(ms_fn)[0])
                pid = base_slug
                suffix = 2
                while os.path.exists(os.path.join(PROJECTS_DIR, pid)):
                    pid = f"{base_slug}-{suffix}"
                    suffix += 1

                pdir = os.path.join(PROJECTS_DIR, pid)
                media_dir = os.path.join(pdir, "media")
                os.makedirs(media_dir, exist_ok=True)

                proj_data = build_project_data(
                    ms_fn,
                    ms_bytes,
                    rv_text,
                    media_out_dir=media_dir,
                    manuscript_id=ms_id,
                    journal_name=journal,
                )
                if submitted_title:
                    proj_data["manuscriptTitle"] = submitted_title

                with open(os.path.join(pdir, "workbench_data.json"), "w", encoding="utf-8") as f:
                    json.dump(proj_data, f, ensure_ascii=False, indent=2)

                init_state = json.loads(json.dumps(DEFAULT_PROJECT_STATE))
                ai_cfg = body.get("aiSettings") or {}
                for k in ("baseUrl", "apiKey", "model", "useEnvSource"):
                    if isinstance(ai_cfg.get(k), str) and ai_cfg[k].strip():
                        init_state["settings"][k] = ai_cfg[k].strip()
                _save_proj_state(pdir, init_state)
                write_agent_guide(pdir, proj_data.get("manuscriptId", pid))

                with open(os.path.join(pdir, "meta.json"), "w", encoding="utf-8") as f:
                    json.dump({"protected": False, "createdAt": time.time()}, f)

                html_out = build_html_from_data(
                    proj_data,
                    media_dir=media_dir,
                    api_prefix=f"/p/{pid}",
                    back_href="/",
                    show_draft_todo=False,
                )
                with open(os.path.join(pdir, "index.html"), "w", encoding="utf-8") as f:
                    f.write(html_out)

                self._send_json({"ok": True, "id": pid, "url": f"/p/{pid}/"})
            except Exception as e:
                self._send_json({"ok": False, "error": str(e)}, status=400)
            return

        # Per-project POST APIs
        m = re.match(r"^/p/([^/]+)(/.*)$", path)
        if m:
            pid, sub = m.group(1), m.group(2)
            pdir = _project_dir(pid)
            if not pdir:
                self._send_json({"ok": False, "error": "Project not found"}, status=404)
                return

            if sub == "/api/state":
                saved = _save_proj_state(pdir, body)
                self._send_json({
                    "ok": True,
                    "version": _mtime(os.path.join(pdir, "workbench_state.json")),
                    "state": saved,
                })
                return

            if sub == "/api/models":
                base_url = normalize_base_url(body.get("baseUrl", ""))
                api_key = (body.get("apiKey") or "").strip()
                if not base_url:
                    self._send_json({"ok": False, "error": "请先填写 Base URL"}, status=400)
                    return
                status, res = proxy_http_json(f"{base_url}/models", method="GET", api_key=api_key, timeout=20)
                if status != 200 or not isinstance(res, dict):
                    self._send_json({"ok": False, "error": f"获取模型列表失败（HTTP {status}）"}, status=502)
                    return
                models = sorted({item["id"] for item in res.get("data", []) if isinstance(item, dict) and item.get("id")})
                self._send_json({"ok": True, "models": models})
                return

            if sub == "/api/chat":
                st_cur = _load_proj_state(pdir)
                base_url = normalize_base_url(body.get("baseUrl", "") or st_cur.get("settings", {}).get("baseUrl", ""))
                api_key = (body.get("apiKey") or "").strip()
                if not api_key:
                    env_src = (st_cur.get("settings", {}).get("useEnvSource") or "").strip()
                    if env_src in ("DEEPSEEK_API_KEY", "OPENAI_API_KEY", "OPENROUTER_API_KEY", "SILICONFLOW_API_KEY"):
                        api_key = (os.environ.get(env_src) or "").strip()
                model = (body.get("model") or st_cur.get("settings", {}).get("model", "")).strip()
                if not base_url or not model:
                    self._send_json({"ok": False, "error": "请先在右上角「模型」配置 Base URL 和模型名称"}, status=400)
                    return
                data = _load_proj_data(pdir)
                sys_prompt = build_system_prompt(data, body.get("reviewId", ""), body.get("blockId", ""), body.get("currentText", ""))
                messages = [{"role": "system", "content": sys_prompt}]
                for msg in body.get("messages", []):
                    if msg.get("role") in ("user", "assistant") and isinstance(msg.get("content"), str):
                        messages.append({"role": msg["role"], "content": msg["content"]})
                status, res = proxy_http_json(
                    f"{base_url}/chat/completions",
                    method="POST",
                    payload={"model": model, "messages": messages, "temperature": 0.35},
                    api_key=api_key,
                    timeout=120,
                )
                if status != 200 or not isinstance(res, dict):
                    self._send_json({"ok": False, "error": f"模型调用失败（HTTP {status}）"}, status=502)
                    return
                raw_reply = (((res.get("choices") or [{}])[0]).get("message") or {}).get("content") or ""
                reply_text, proposal = extract_proposal(raw_reply, body.get("blockId", ""))
                self._send_json({"ok": True, "reply": reply_text, "proposal": proposal})
                return

        self._send_json({"ok": False, "error": "Not found"}, status=404)

    def do_DELETE(self):
        parsed = urllib.parse.urlparse(self.path)
        m = re.match(r"^/api/projects/([^/]+)$", parsed.path)
        if not m:
            self._send_json({"ok": False, "error": "Not found"}, status=404)
            return
        pid = m.group(1)
        pdir = _project_dir(pid)
        if not pdir:
            self._send_json({"ok": False, "error": "Project not found"}, status=404)
            return
        mpath = os.path.join(pdir, "meta.json")
        if os.path.isfile(mpath):
            with open(mpath, "r", encoding="utf-8") as f:
                if json.load(f).get("protected"):
                    self._send_json({"ok": False, "error": "示例项目不可删除"}, status=400)
                    return
        shutil.rmtree(pdir)
        self._send_json({"ok": True})


def main():
    global PROJECTS_DIR
    parser = argparse.ArgumentParser(description="ReviseDesk multi-project onboarding & workbench server")
    parser.add_argument("--host", default="127.0.0.1")
    parser.add_argument("--port", type=int, default=8766)
    parser.add_argument("--data-dir", default="", help="Directory to store user projects")
    parser.add_argument("--open-browser", action="store_true", help="Auto-open default browser")
    args = parser.parse_args()

    if args.data_dir:
        PROJECTS_DIR = os.path.abspath(os.path.expanduser(args.data_dir))
    ensure_projects_dir()
    httpd = ThreadingHTTPServer((args.host, args.port), AppHandler)
    url = f"http://{args.host}:{args.port}/"
    print(f"ReviseDesk running at {url}", flush=True)
    if args.open_browser:
        import webbrowser
        threading.Timer(0.35, lambda: webbrowser.open(url)).start()
    try:
        httpd.serve_forever()
    except KeyboardInterrupt:
        print("\nShutting down ReviseDesk.", flush=True)


if __name__ == "__main__":
    main()
