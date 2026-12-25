# 格式工坊 · 架构与新人接手导览

本文档为首次接手项目的工程师提供 5 分钟全局地图，重点说明真实运行入口、核心流水线、模块分层以及历史遗留边界。

## 1. 运行入口（别被旧脚本误导）

| 入口 | 定位 | 说明 |
| :--- | :--- | :--- |
| `desktop.py` | **默认主入口**（桌面端） | pywebview 原生窗口 + 进程内 WSGI 桥直接应答 Flask，**不监听端口、不起后台服务**；关窗即退。`格式工坊.bat` / `开发版.bat` 无参双击即启动此入口。 |
| `app.py` | **核心 Web 应用 / 开发调试入口** | Flask 应用本体。`python app.py` 可起本地 `127.0.0.1:5000` 浏览器模式调试。 |
| `tools/app_ctl.py`、`tools/keepalive.py`、`tools/watch_server.py`、`旧脚本/` | **可选浏览器服务 / 历史遗留** | 仅服务旧版 HTTP 服务模式或运维诊断（如 `stop`/`status`/`shortcut`），桌面壳主路径已不再依赖 `keepalive`。 |

## 2. 两段式转换流水线与术语消歧

```text
上传 (.docx / .doc)
  └─ [Stage 1: _stage_parse]
       word_com.doc_to_docx (仅 .doc)
       → parse_docx.py          产出 manuscript.ir.json (Paper IR)
       → compliance_report.py   产出 triage.html（要件/字数/声明体检）
       → preflight.py           产出 preflight.html（版式偏差体检，只读）
  └─ [网页补录 /job/<id>/details]
       details_helper.py 收集缺失要件与首页脚注 → details.json
  └─ [Stage 2: _stage_render]
       → apply_details.py       将补录注入原稿 → filled.docx + filled.ir.json
       → render_from_ir.py      就地套格式 → manuscript.<jid>.docx + .audit.json
       → text_guard.py          运行时正文指纹守卫（红线：非白名单差异阻断交付）
       → anonymize.py           若期刊要求匿名，另出 manuscript.<jid>.anon.docx
       → render_audit.py        将 .audit.json 渲染为 audit.html
```

**常见命名消歧**：
- **DOCX 生成 vs. HTML 报告渲染器**：
  - DOCX 侧：`render_from_ir.py`（核心排版引擎，IR + 规则集 → 成品 `.docx` + `.audit.json`）、`render_sample.py`（期刊样板生成器，规则集 → `.sample.docx`）。
  - 4 个 HTML 报告渲染器（统一共用 `report_theme.BASE`）：`render_audit.py`（`audit.html`）、`render_spec.py`（`.spec.html`）、`render_compliance.py`（`triage.html`）、`render_preflight.py`（`preflight.html`）。
- **两套“体检”分工**：
  - `compliance_report.py`（+ `render_compliance.py`）→ `triage.html`：查内容要件缺失、总字数/摘要上限、必备声明。
  - `preflight.py`（+ `render_preflight.py`）→ `preflight.html`：只读核对原稿版式与目标刊规则集的偏差（区分 `auto` / `manual` / `inherited` / `ok`）。

## 3. `tools/` 模块逻辑分层

`tools/` 目前采用平铺目录以兼容 embeddable Python（`_pth`），按职责可分为 5 组：

1. **单一真源与底层原语（已拆出）**：
   - `fields_registry.py`：补录字段、脚注字段、注入锚点、规则标签键、语义块 `SEMANTIC` 的**唯一真源**（供 `details_helper` / `apply_details` / `render_from_ir` / `preflight` 共用）。
   - `ruleset_schema.py`：规则集必填键与形态校验（`missing_required_keys`）。
   - `numbering.py`：中英文标题编号、前缀剥离与参考文献编号原语（渲染与体检共用）。
   - `docx_fmt.py` / `xmlsafe.py` / `text_norm.py` / `text_guard.py` / `docx_meta.py` / `atomic_io.py`：DOCX 格式原语、XML 安全操作、文本守卫与原子写。
   - `word_com.py` / `doc2docx.ps1` / `docx2pdf.ps1`：`.doc` 魔数嗅探与本机 Word/WPS COM / LibreOffice 文档及预览 PDF 转换。
   - `inproc_runner.py`：核心流水线 7 个工具脚本的进程内调度器（免除子进程冷启开销，保留 `PAPER_FORCE_SUBPROCESS=1` 回退）。
2. **核心文档处理引擎**：
   - `parse_docx.py`、`ir_editor.py`（Paper IR 交互式结构大纲视图与只改类型不改文字的块纠偏器）、`apply_details.py`、`render_from_ir.py`、`anonymize.py`、`preflight.py`、`preflight_specs.py`（体检规则规格与行距/字号规范构建器）、`compliance_report.py`、`citation_ref.py`、`cite_styles/`。
3. **规则库与 AI 辅助**：
   - `extract_journal.py`（稿约取文、AI 抽取与规则构建）、`infer_ruleset.py`（样刊 DOCX 纯本地版式实测 `infer_from_docx` 与样刊+稿约双源融合 `infer_hybrid`）、`draft_editor.py`（复核页表单、手工修正、结构开关与发布校验）、`audit_rulesets.py`、`normalize_rulesets.py`、`normalize_keys.py`、`build_journal.py`、`build_index.py`、`rules_ref.py`、`assume_groups.py`、`ai_assist.py`（多模型路由、可逆隐私脱敏、SQLite 响应缓存、并发分批分类与 Ollama 探测）、`ai_workflows.py`（参考文献结构化与引用核验、语义级匿名审查、显式草稿起草、VLM 版式巡检与上下文投稿顾问）、`ocr.py`。
4. **Web 路由、流水线编排与任务存储**：
   - `pipeline_runner.py`（两段式解析体检 `stage_parse` 与补录渲染交付 `stage_render`、原子提交/回滚、隐私闸门与文字白名单守卫）、`journal_catalog.py`（期刊规则集加载、拼音排序与签名缓存）。
   - `web_jobs.py`（任务转换、补录、IR 结构大纲纠偏与 Few-shot 闭环、结果、原生可筛选审计速览、原稿/成品并排视觉 Diff 预览、多刊批量导出、5 个 AI 只读质检/草稿路由、重排、下载与历史）、`web_query.py`（期刊库、样张预览、格式查询与换刊差异）、`web_journals.py`（期刊草稿、稿约抽取、样刊反推、双源融合、复核与事务性发布）、`web_settings.py`（设置页：多模型路由/脱敏缓存配置、本机 Ollama 探测、作者档案、桌面壳偏好）、`web_lifecycle.py`（日志、端口探测、脱离启动与生命周期钩子）。
   - `jobstore.py`、`state_db.py`（SQLite 任务索引 + 审稿返修记忆 Manuscript Profile + AI 响应缓存 `ai_cache` + Few-shot 样本库 `ai_fewshot`）、`details_helper.py`、`query_view.py`、`author_profile.py`、`app_paths.py`、`app_version.py`、`report_theme.py`、`render_audit.py`、`render_spec.py`、`render_compliance.py`、`render_preflight.py`、`render_sample.py`。
5. **桌面壳辅助、打包与 Windows 进程运维**：
   - `desktop_win32.py`（Win32 标题栏融色、单实例互斥量、工作区钳制与窗口几何记忆）、`desktop_wsgi.py`（进程内 WSGI 适配与启动/失败页 HTML）。
   - `build_portable.py`、`build_installer.py`、`build_launcher.py`、`release.py`、`make_icon.py`、`package_docs.py`、`app_ctl.py`、`keepalive.py`、`watch_server.py`、`launcher.py`、`*.ps1`。

## 4. 测试目录导航（`tests/`）

- **功能/模块测试**：`test_preflight.py`、`test_anonymize.py`、`test_citation*.py`、`test_doc_import.py`、`test_text_guard.py`、`test_desktop_shell.py`、`test_idempotent.py`、`test_render_parity.py`、`test_p0_inproc_and_preview.py`、`test_p0_ir_outline_and_diff.py`、`test_p0_state_db_and_memory.py`、`test_p1_ux_workbench.py`、`test_p2_infer_ruleset.py`、`test_p2_batch_export.py`、`test_ai_suite_upgrade.py` 等。
- **验收测试**：`test_acceptance_*.py`（端到端主流程、空卷、规范卫生）。
- **历史回归测试（`test_fix_*`）**：前缀 `b6`/`b7`（第 6/7 批集成修复）、`d02`–`d16`（桌面壳缺陷修复）、`f16`/`f20`/`f50`/`f54`/`f58`（格式化与审计追踪修复）、`n01n05`（字符归一修复）。新增测试请直接按功能域命名，不要再沿用工单编号前缀。

## 5. 待继续推进的长期演进项

1. 引入后台异步任务队列与可取消转换 API（兼容桌面壳进程内 WSGI 桥，不依赖阻塞式长连接）。
2. 逐步将前端工作台升级至组件化体验（深色模式、快捷键、去 iframe 的原生可筛选审计与体检视图），并补充「样刊 DOCX 反推规则集」引擎与多刊批量导出。
3. 将 `tools/` 按上述分层迁入标准包结构（需同步更新 embeddable Python `_pth` 与打包脚本），按业务域合并归类 `tests/test_fix_*`。
