#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Local workbench server for academic manuscript revision.

Features:
  - Serves manuscript_review_reader.html and static assets
  - Persists edits, review completion, per-card AI chats & model settings to workbench_state.json
  - Proxies OpenAI-compatible chat & model listing (supports 中转站, Ollama, LM Studio, DeepSeek, OpenAI)
  - Exports real .docx (both color-marked revision and clean submission versions)
"""

import argparse
import json
import os
import re
import threading
import urllib.error
import urllib.parse
import urllib.request
from http import HTTPStatus
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer

from docx_exporter import build_docx_bytes, build_response_docx_bytes

WORKSPACE = os.path.dirname(os.path.abspath(__file__))
DATA_PATH = os.path.join(WORKSPACE, "workbench_data.json")
STATE_PATH = os.path.join(WORKSPACE, "workbench_state.json")
HTML_PATH = os.path.join(WORKSPACE, "manuscript_review_reader.html")
MEDIA_DIR = os.path.join(WORKSPACE, "media")

STATE_LOCK = threading.Lock()

DEFAULT_STATE = {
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


def load_data() -> dict:
    with open(DATA_PATH, "r", encoding="utf-8") as f:
        return json.load(f)


def load_state() -> dict:
    with STATE_LOCK:
        if not os.path.exists(STATE_PATH):
            return json.loads(json.dumps(DEFAULT_STATE))
        try:
            with open(STATE_PATH, "r", encoding="utf-8") as f:
                st = json.load(f)
        except Exception:
            st = {}
        merged = json.loads(json.dumps(DEFAULT_STATE))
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


def state_version() -> float:
    try:
        return os.path.getmtime(STATE_PATH)
    except OSError:
        return 0.0


def html_version() -> float:
    try:
        return os.path.getmtime(HTML_PATH)
    except OSError:
        return 0.0


def save_state(state: dict) -> dict:
    with STATE_LOCK:
        existing_responses = {}
        if os.path.exists(STATE_PATH):
            try:
                with open(STATE_PATH, "r", encoding="utf-8") as f:
                    prev = json.load(f)
                if isinstance(prev.get("responses"), dict):
                    existing_responses = prev["responses"]
            except Exception:
                pass
        merged = json.loads(json.dumps(DEFAULT_STATE))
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
        tmp = STATE_PATH + ".tmp"
        with open(tmp, "w", encoding="utf-8") as f:
            json.dump(merged, f, ensure_ascii=False, indent=2)
        os.replace(tmp, STATE_PATH)
        return merged


def normalize_base_url(url: str) -> str:
    u = (url or "").strip().rstrip("/")
    if not u:
        return ""
    if u.endswith("/chat/completions"):
        u = u[: -len("/chat/completions")]
    return u


def extract_proposal(text: str, default_block_id: str) -> tuple[str, dict | None]:
    """Extract fenced ```proposal ...``` (or ```json ...```) revision object from model output."""
    if not text:
        return "", None

    patterns = [
        r"```proposal\s*(\{[\s\S]*?\})\s*```",
        r"```json\s*(\{[\s\S]*?\"revisedText\"[\s\S]*?\})\s*```",
    ]
    for pat in patterns:
        m = re.search(pat, text, flags=re.I)
        if m:
            raw_json = m.group(1)
            try:
                obj = json.loads(raw_json)
                if isinstance(obj, dict) and isinstance(obj.get("revisedText"), str) and obj["revisedText"].strip():
                    proposal = {
                        "blockId": obj.get("blockId") or default_block_id,
                        "summary": str(obj.get("summary") or "建议修改方案").strip(),
                        "revisedText": obj["revisedText"].strip(),
                    }
                    cleaned = (text[: m.start()] + text[m.end() :]).strip()
                    return cleaned, proposal
            except json.JSONDecodeError:
                pass
    return text.strip(), None


def build_system_prompt(data: dict, review_id: str, block_id: str, current_text: str) -> str:
    rev = data.get("reviews", {}).get(review_id, {})
    target_block = None
    for sec in data.get("sections", []):
        for b in sec.get("blocks", []):
            if b["id"] == block_id:
                target_block = b
                break
        if target_block:
            break

    orig_text = target_block.get("plainEn", "") if target_block else ""
    zh_text = target_block.get("zh", "") if target_block else ""
    journal_name = data.get("journalName") or "国际学术期刊"
    return (
        f"你是一位资深学术期刊（{journal_name}）英文审稿修改助手。\n"
        "用户正在逐条处理审稿意见并与你讨论如何修改当前英文段落。\n\n"
        f"【当前审稿意见】{rev.get('reviewer', '')} {rev.get('num', '')}（{rev.get('severity', '')}）\n"
        f"- 审稿意见中文概括：{rev.get('zh', '')}\n"
        f"- 审稿意见英文原文：{rev.get('en', '')}\n"
        f"- 初步修改思路：{rev.get('suggestion', '')}\n\n"
        f"【关联正文段落】blockId = {block_id}\n"
        f"- 原始英文：{orig_text}\n"
        f"- 当前版本英文：{current_text or orig_text}\n"
        f"- 中文参考译文：{zh_text}\n\n"
        "【回复要求】\n"
        "1. 用简洁、清晰的中文和用户讨论思路（避免空泛废话，绝不编造未提供的实验数据；若需补数据/统计值，用 [待补: ...] 占位）。\n"
        "2. 只要给出了可直接替换当前段落的英文改写版本，必须在回复最后附一个严格的 ```proposal 代码块：\n"
        "```proposal\n"
        f'{{"blockId": "{block_id}", "summary": "一句话说明改了什么", "revisedText": "完整替换后的英文段落（保留未改动的句子）"}}\n'
        "```\n"
        "3. `revisedText` 必须是完整、自然、可直接替换当前段落的纯英文文本（不要包含 HTML 标签、Markdown 符号或审稿人编号）。"
    )


def proxy_http_json(url: str, *, method: str = "GET", payload: dict | None = None, api_key: str = "", timeout: int = 90) -> tuple[int, dict | str]:
    headers = {"Accept": "application/json"}
    if api_key:
        headers["Authorization"] = f"Bearer {api_key}"
    body = None
    if payload is not None:
        headers["Content-Type"] = "application/json"
        body = json.dumps(payload).encode("utf-8")

    req = urllib.request.Request(url, data=body, headers=headers, method=method)
    try:
        with urllib.request.urlopen(req, timeout=timeout) as resp:
            raw = resp.read().decode("utf-8", errors="replace")
            try:
                return resp.status, json.loads(raw)
            except json.JSONDecodeError:
                return resp.status, raw
    except urllib.error.HTTPError as e:
        raw = e.read().decode("utf-8", errors="replace")
        try:
            return e.code, json.loads(raw)
        except json.JSONDecodeError:
            return e.code, raw
    except urllib.error.URLError as e:
        return 502, f"无法连接到模型服务（{url}）：{e.reason}"
    except TimeoutError:
        return 504, f"模型请求超时（>{timeout}s），请稍后重试或检查模型服务。"


class WorkbenchHandler(BaseHTTPRequestHandler):
    server_version = "ManuscriptWorkbench/1.0"

    def log_message(self, fmt, *args):
        # Quiet concise log
        print(f"[workbench] {self.address_string()} - {fmt % args}", flush=True)

    def _send_json(self, obj: dict, status: int = 200):
        raw = json.dumps(obj, ensure_ascii=False).encode("utf-8")
        self.send_response(status)
        self.send_header("Content-Type", "application/json; charset=utf-8")
        self.send_header("Content-Length", str(len(raw)))
        self.send_header("Cache-Control", "no-store")
        self.end_headers()
        self.wfile.write(raw)

    def _read_json(self) -> dict:
        length = int(self.headers.get("Content-Length", "0") or "0")
        if length <= 0:
            return {}
        raw = self.rfile.read(length).decode("utf-8")
        return json.loads(raw) if raw.strip() else {}

    def do_GET(self):
        parsed = urllib.parse.urlparse(self.path)
        path = parsed.path

        if path in ("/", "/index.html", "/manuscript_review_reader.html"):
            with open(HTML_PATH, "rb") as f:
                raw = f.read()
            self.send_response(HTTPStatus.OK)
            self.send_header("Content-Type", "text/html; charset=utf-8")
            self.send_header("Content-Length", str(len(raw)))
            self.send_header("Cache-Control", "no-store")
            self.end_headers()
            self.wfile.write(raw)
            return

        if path == "/favicon.ico":
            self.send_response(HTTPStatus.NO_CONTENT)
            self.end_headers()
            return

        if path == "/api/state":
            self._send_json({
                "ok": True,
                "hasServer": True,
                "version": state_version(),
                "htmlVersion": html_version(),
                "state": load_state(),
            })
            return

        if path == "/api/data":
            self._send_json({"ok": True, "data": load_data()})
            return

        if path == "/api/export":
            qs = urllib.parse.parse_qs(parsed.query)
            mode = (qs.get("mode") or ["track"])[0]
            if mode not in ("track", "marked", "clean", "response"):
                mode = "track"
            state = load_state()
            color = (qs.get("color") or [state.get("settings", {}).get("revisionColor", "#1d4ed8")])[0]
            data = load_data()
            if mode == "response":
                docx_bytes = build_response_docx_bytes(data, state)
                filename = f"{data.get('manuscriptId', 'manuscript')}_response_to_reviewers.docx"
            else:
                docx_bytes = build_docx_bytes(data, state, MEDIA_DIR, mode=mode, color=color)
                suffix_map = {"track": "track_changes", "marked": "revised_marked", "clean": "revised_clean"}
                filename = f"{data.get('manuscriptId', 'manuscript')}_{suffix_map[mode]}.docx"
            self.send_response(HTTPStatus.OK)
            self.send_header(
                "Content-Type",
                "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
            )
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
            self._send_json({"ok": False, "error": f"无效 JSON：{e}"}, status=400)
            return

        if path == "/api/state":
            saved = save_state(body)
            self._send_json({"ok": True, "version": state_version(), "state": saved})
            return

        if path == "/api/models":
            base_url = normalize_base_url(body.get("baseUrl", ""))
            api_key = (body.get("apiKey") or "").strip()
            if not base_url:
                self._send_json({"ok": False, "error": "请先填写 Base URL"}, status=400)
                return
            status, res = proxy_http_json(f"{base_url}/models", method="GET", api_key=api_key, timeout=20)
            if status != 200 or not isinstance(res, dict):
                err_msg = res.get("error", {}).get("message") if isinstance(res, dict) and isinstance(res.get("error"), dict) else str(res)
                self._send_json({"ok": False, "error": f"获取模型列表失败（HTTP {status}）：{err_msg[:260]}"}, status=502)
                return
            models = []
            for item in res.get("data", []):
                if isinstance(item, dict) and item.get("id"):
                    models.append(item["id"])
            models.sort()
            self._send_json({"ok": True, "models": models})
            return

        if path == "/api/chat":
            state = load_state()
            settings = dict(state.get("settings") or {})
            if isinstance(body.get("settings"), dict):
                settings.update({k: v for k, v in body["settings"].items() if v is not None})

            base_url = normalize_base_url(settings.get("baseUrl", ""))
            api_key = (settings.get("apiKey") or "").strip()
            model = (settings.get("model") or "").strip()
            if not base_url or not model:
                self._send_json({"ok": False, "error": "请先点击右上角「模型」配置 Base URL 和模型名称"}, status=400)
                return

            review_id = str(body.get("reviewId") or "")
            block_id = str(body.get("blockId") or "")
            current_text = str(body.get("currentText") or "")
            history = body.get("history") or []
            user_msg = str(body.get("message") or "").strip()
            if not user_msg:
                user_msg = "请结合这条审稿意见，分析当前段落的问题并给出一个可直接替换的英文改写方案。"

            data = load_data()
            sys_prompt = build_system_prompt(data, review_id, block_id, current_text)
            messages = [{"role": "system", "content": sys_prompt}]
            for turn in history[-12:]:
                role = turn.get("role")
                content = turn.get("rawContent") or turn.get("content") or ""
                if role in ("user", "assistant") and content:
                    messages.append({"role": role, "content": content})
            messages.append({"role": "user", "content": user_msg})

            payload = {
                "model": model,
                "messages": messages,
                "temperature": 0.4,
            }
            status, res = proxy_http_json(
                f"{base_url}/chat/completions",
                method="POST",
                payload=payload,
                api_key=api_key,
                timeout=120,
            )
            if status != 200 or not isinstance(res, dict):
                err_msg = res.get("error", {}).get("message") if isinstance(res, dict) and isinstance(res.get("error"), dict) else str(res)
                self._send_json({"ok": False, "error": f"模型调用失败（HTTP {status}）：{err_msg[:300]}"}, status=502)
                return

            try:
                raw_content = res["choices"][0]["message"]["content"]
            except Exception:
                self._send_json({"ok": False, "error": f"模型返回格式异常：{str(res)[:240]}"}, status=502)
                return

            reply_text, proposal = extract_proposal(raw_content, block_id)
            self._send_json({
                "ok": True,
                "reply": reply_text,
                "proposal": proposal,
                "rawContent": raw_content,
            })
            return

        self._send_json({"ok": False, "error": "Not found"}, status=404)


def main():
    parser = argparse.ArgumentParser(description="Run local manuscript review workbench server")
    parser.add_argument("--host", default="127.0.0.1")
    parser.add_argument("--port", type=int, default=int(os.environ.get("PORT", "8765")))
    args = parser.parse_args()

    ThreadingHTTPServer.allow_reuse_address = True
    httpd = ThreadingHTTPServer((args.host, args.port), WorkbenchHandler)
    print(f"Manuscript Workbench running at http://{args.host}:{args.port}/", flush=True)
    try:
        httpd.serve_forever()
    except KeyboardInterrupt:
        pass
    finally:
        httpd.server_close()


if __name__ == "__main__":
    main()
