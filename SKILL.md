---
name: revisedesk
description: 启动 ReviseDesk 学术论文审稿修订工作台并在 AI 内置浏览器分屏打开，支持上传论文/审稿意见、逐条审稿队列热同步修改、Word 修订模式与审稿意见回复表导出。
---

# ReviseDesk · AI 论文审稿修订工作台（Agent 联动规范）

## 1. 一键启动并在内置浏览器打开
当用户说「启动 ReviseDesk」「打开论文修订工作台」「帮我改审稿意见」时：
1. 检查本地端口 `8766` 是否已在运行（`curl -fsS http://127.0.0.1:8766/api/projects`）。
2. 若未运行，在后台静默启动服务（不要阻塞当前对话）：
   ```bash
   python3 "<本目录绝对路径>/app_server.py" --host 127.0.0.1 --port 8766
   ```
3. **优先在当前 AI 工具的内置浏览器 / 侧边预览窗口打开 `http://localhost:8766/`**（例如 T3 Code 调用 `preview_open(target={kind:"environment-port", port:8766})`，Cursor/VS Code 打开 Simple Browser；切勿强行抢占外部浏览器，保持「左 AI 对话 · 右工作台」同屏体验）。
4. 引导用户在右侧页面拖入论文 `.docx` 和审稿意见（`.docx` 或粘贴邮件），点击「生成工作台 →」。

## 2. 精读协议（用户发「精读」时触发）
当用户在右侧上传论文和审稿意见并生成工作台后，在左侧对话框发送 **「精读」** 时：
1. 找到 `<本目录>/projects/` 下最新创建（且 `enriched` 不为 `true`）的项目目录 `PDIR`。
2. 读取 `PDIR/workbench_data.json`，完成完整学术精读：
   - **全文中文对照**：为正文每个 editable block 写入准确自然的中文对照译文 `zh`。
   - **审稿意见提炼**：为每条 review 写入简洁中文概括 `zh`、可执行修改建议 `suggestion` 与精准锚定的正文段落 `blocks`（同步更新对应 block 的 `comments`）。
   - **具体句子高亮标注（必做）**：在关联段落的 `b["en"]` 中，精准定位每条审稿意见对应的具体句子或短语，用 `<mark class='hl-r1' data-cid='R1-1'>原句</mark><span class='tag tag-r1' data-cid='R1-1'>R1-#1</span>`（R2 用 `hl-r2` / `tag-r2`）包裹，切勿留白。
3. **严格提交顺序（防提前跳转）**：
   - 先调用 `build_workbench.build_html_from_data(data, media_dir=PDIR/media, api_prefix=f"/p/{pid}", back_href="/")` 原子写入 `PDIR/index.html`；
   - **最后**把 `data["enriched"] = True` 原子写回 `PDIR/workbench_data.json`——右侧等待弹窗检测到 `enriched: true` 后即刻自动进入完整双语精读工作台。

## 3. 联动改稿协议（用户发「改」时触发）
用户在右侧工作台勾选一条或多条审稿意见的 **+ 待改**（或在「讨论」里补充要求）后，会在左侧对话框发送 **「改」**：
1. 扫描 `<本目录>/projects/*/workbench_state.json`，找到 `queue` 非空的当前项目目录 `PDIR`。
2. 读取 `PDIR/workbench_state.json`（含 `queue` 与 `chats`）和 `PDIR/workbench_data.json`（含各段原文 `plainEn` 与审稿意见）。
3. 为队列中每条 `reviewId` 分配独立配色（优先从 `#7c3aed`, `#1d4ed8`, `#0f766e`, `#b45309`, `#be185d`, `#4338ca`, `#c2410c`, `#0369a1`, `#15803d` 中选未使用色）。
4. 按学术期刊规范做精准逐词英文改写：
   - **绝不编造未提供的实验数据或统计值**；需补跑原始数据的位置用 `[待补: ...]` 明确占位。
   - 保留未改动句子原样，便于工作台精准呈现删除线 + 彩色新增对比。
5. 原子写入（`.tmp` + `os.replace`）更新 `PDIR/workbench_state.json`：
   - `edits[blockId]` = `{ "text": after, "color": color, "sourceReviewId": reviewId, "updatedAt": iso }`
   - `revisions` 追加一条 `status: "pending"` 批次（含 `id`, `reviewId`, `title`, `color`, `createdAt`, `changes: [{blockId, section, before, after, snippet, decision: "pending"}]`）
   - `responses[reviewId]` 写入对应正式英文审稿回复（供右侧一键导出《Response to Reviewers》Word 回复表）
   - `chats[reviewId]` 追加简洁中文改稿说明
   - 从 `queue` 中清空已处理项
6. 右侧工作台会在 1.5 秒内自动热同步并高亮定位，无需用户刷新页面。
