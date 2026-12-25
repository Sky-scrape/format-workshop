"""期刊草稿与建刊工作流路由模块：稿约抽取、草稿复核、手工修正、事务性发布与丢弃。

从 app.py 拆出，通过 register(flask_app, app_mod) 以原端点名注册到 Flask 应用；
所有路径、锁、外部调用均动态读取 app_mod 属性，确保测试中的 monkeypatch 100% 生效。
"""

from __future__ import annotations

import json
import shutil
import uuid
from pathlib import Path

from flask import abort, redirect, render_template, request, url_for


def draft_dir(app_mod, jid):
    if not app_mod.JID_RE.match(jid or ""):
        abort(404)
    d = app_mod.DRAFT_DIR / jid
    if not d.is_dir():
        abort(404)
    return d


def draft_list(app_mod):
    rows = []
    if app_mod.DRAFT_DIR.exists():
        for d in sorted(app_mod.DRAFT_DIR.iterdir()):
            f = d / "draft.json"
            if not (d.is_dir() and f.exists()):
                continue
            try:
                r = json.loads(f.read_text(encoding="utf-8"))
                rep = app_mod.read_json(d / "report.json", {}) or {}
            except (OSError, ValueError):
                continue
            rows.append({
                "id": d.name,
                "name": (r.get("journal") or {}).get("name_zh") or d.name,
                "publishable": bool(rep.get("ok_to_publish")),
                "extracted": (rep.get("stats") or {}).get("extracted", 0),
                "inherited": (rep.get("stats") or {}).get("inherited", 0),
            })
    return rows


def _journal_new_ctx(app_mod, error=None):
    journals = app_mod.load_journals()
    return {
        "ai_ok": app_mod.ai_assist.available(),
        "cfg": app_mod.ai_assist.load_config(),
        "error": error,
        "ocr_ok": app_mod.ocr.available(),
        "ocr_engine": app_mod.ocr.engine_name(),
        "drafts": draft_list(app_mod),
        "journals": journals,
        "existing": {j["id"] for j in journals},
    }


def _draft_report(app_mod, d):
    """读草稿的 report.json 并归一成模板可安全下钻的形状。

    report.json 缺失 / 截断 / 手改坏时（比如只留下 draft.json 的现场），
    journal_draft.html 第 59 行的 report.stats.extracted 会把页面拖成
    jinja2 UndefinedError 500——发布闸前的报错回显（_journal_publish 的
    back()）复用同一模板，同样中招。这里补齐模板用到的每个键，坏报告
    按空报告渲染：错误清单一空，ok_to_publish=False 天然挡住发布。
    """
    report = app_mod.read_json_safe(d / "report.json")
    if not isinstance(report, dict):
        report = {}
    if not isinstance(report.get("stats"), dict):
        report["stats"] = {}
    if not isinstance(report.get("errors"), list):
        report["errors"] = []
    report.setdefault("ok_to_publish", False)
    return report


def _draft_ctx(app_mod, jid, rules, report, error=None):
    """复核页的统一上下文。GET、保存失败回显与发布失败回显共用一份，
    避免三处各拼一遍、漏掉新字段（比如手工修正表单）。"""
    ext = (rules.get("verification") or {}).get("extraction") or {}
    if not isinstance(ext, dict):
        ext = {}
    if not isinstance(ext.get("manual"), dict):
        ext["manual"] = {}
    return {
        "jid": jid,
        "rules": rules,
        "report": report,
        "ext": ext,
        "journal": rules.get("journal") or {},
        "evidence": ext.get("used") or {},
        "inherited": ext.get("inherited") or [],
        "dropped": ext.get("dropped") or [],
        "field_groups": app_mod.extract_journal.editable_fields(rules),
        "structural": app_mod.extract_journal.structural_fields(rules),
        "ai_on": app_mod.ai_assist.available(),
        "error": error,
    }


def _render_draft(app_mod, jid, rules, report, error=None, status=200):
    return (
        render_template(
            "journal_draft.html", **_draft_ctx(app_mod, jid, rules, report, error)
        ),
        status,
    )


def _journal_publish(app_mod, jid):
    # 持锁后重新读取草稿与目标状态：覆盖确认不能停留在构建开始前的旧现场。
    d = draft_dir(app_mod, jid)
    rules = app_mod.read_json(d / "draft.json", {}) or {}
    report = _draft_report(app_mod, d)

    def back(msg, status=400):
        return _render_draft(app_mod, jid, rules, report, error=msg, status=status)

    if not report.get("ok_to_publish"):
        return back("还有阻断性错误，先把错误项修掉")
    if request.form.get("confirm") != "on":
        return back("请先勾选「我已逐项核对」——草稿不能未经核对就进规则库")
    target = app_mod.RULES_DIR / f"{jid}.json"
    if target.exists() and request.form.get("overwrite") != "on":
        return back(f"{jid}.json 已存在。确实要覆盖请勾选覆盖选项")

    # 先在草稿目录完成全部构建。以前先覆盖正式 JSON，再吞掉构建异常并删除
    # 草稿/备份，会留下「新规则 + 旧样板」且无法恢复的现场。
    try:
        app_mod.run(["tools/build_journal.py", str(d / "draft.json")])
        for suffix in (".sample.docx", ".spec.html"):
            if not (d / f"{jid}{suffix}").is_file():
                raise app_mod.ConvertError("规则集产物不完整", f"缺少 {jid}{suffix}")
    except Exception as e:  # noqa: BLE001
        app_mod.app.logger.exception("规则集构建失败，正式库未修改：%s", jid)
        return back(
            f"发布未完成：{e}。正式规则库未修改，草稿已保留，请修正后重试。", 500
        )

    destinations = [target] + [
        app_mod.RULES_DIR / f"{jid}{s}"
        for s in (".sample.docx", ".sample.pdf", ".spec.html")
    ]
    token = uuid.uuid4().hex
    backups, applied = {}, []
    # 复制用 os.replace 是「移动」：复制后草稿里的 PDF 会消失。必须在移动
    # 之前记下本轮是否真的生成了 PDF，否则后面的「无 PDF 清理旧预览」会把
    # 刚发布的 PDF 当成旧件删掉。
    built_pdf = (d / f"{jid}.sample.pdf").is_file()
    try:
        for dst in destinations:
            bak = None
            if dst.exists():
                bak = d / f".publish-backup.{token}.{len(backups)}"
                shutil.copy2(dst, bak)
            backups[dst] = bak

        app_mod.write_json_atomic(target, rules)
        applied.append(target)
        for suffix in (".sample.docx", ".sample.pdf", ".spec.html"):
            src = d / f"{jid}{suffix}"
            if src.is_file():               # PDF 可因未安装 LibreOffice 而缺省
                dst = app_mod.RULES_DIR / src.name
                app_mod.replace_with_retry(src, dst)
                applied.append(dst)
    except Exception:  # noqa: BLE001
        app_mod.app.logger.exception("规则集落位失败：%s", jid)
        rollback_errors = []
        for dst in reversed(applied):
            bak = backups[dst]
            try:
                if bak is None:
                    dst.unlink(missing_ok=True)
                else:
                    app_mod.replace_with_retry(bak, dst)
            except OSError as rollback_error:
                rollback_errors.append(f"{dst.name}: {rollback_error}")
        msg = "发布落位失败，已恢复旧版；草稿与备份均已保留，请关闭占用文件后重试。"
        if rollback_errors:
            msg = "发布落位失败，且部分旧版未能自动恢复；备份保留在草稿目录，请先人工核对。"
        return back(msg, 500)

    # 本轮没有 PDF 时，旧 PDF 不能留下冒充新样板预览；清理失败只记日志，
    # 规格页本身已不含旧预览，不影响已经成功的发布。
    if not built_pdf:
        try:
            (app_mod.RULES_DIR / f"{jid}.sample.pdf").unlink(missing_ok=True)
        except OSError:
            app_mod.app.logger.warning("旧样板 PDF 暂未删除：%s", jid)
    try:
        shutil.rmtree(d)                  # 只有全部成功才允许清草稿与备份
    except OSError:
        app_mod.app.logger.warning("发布成功，但草稿目录暂未清理：%s", jid)
    return redirect(url_for("journal_spec", jid=jid))


def register(flask_app, app_mod):
    """将新建期刊与草稿复核/发布/丢弃路由注册到 flask_app，保持原有 endpoint 名称。"""

    def journal_new():
        return render_template("journal_new.html", **_journal_new_ctx(app_mod))

    def journal_extract():
        def back(msg, status=400):
            return (
                render_template("journal_new.html", **_journal_new_ctx(app_mod, msg)),
                status,
            )

        f = request.files.get("file")
        jid = (request.form.get("jid") or "").strip().lower()
        name = (request.form.get("name") or "").strip()
        baseline = (request.form.get("baseline") or "").strip().lower()
        if baseline and (
            not app_mod.JID_RE.match(baseline)
            or not (app_mod.RULES_DIR / f"{baseline}.json").exists()
        ):
            baseline = ""                # 选择项被篡改/规则集已删：退回自动基线
        mode = (request.form.get("mode") or "auto").strip().lower()
        if mode not in ("auto", "manual", "sample", "hybrid"):
            mode = "auto"
        guide_f = request.files.get("guide_file")
        if not f or not f.filename:
            return back("请选择一份稿约或样刊文件：PDF、Word（.docx）或 TXT 都可以")
        suffix = Path(f.filename).suffix.lower()
        if mode in ("sample", "hybrid"):
            if suffix != ".docx":
                return back("「样刊 DOCX 反推」与「样刊+稿约融合」主文件只支持 .docx 样刊或官方 Word 模板；纯稿约请点「AI 抽取」或「手工建库」。")
            if mode == "hybrid":
                if not guide_f or not guide_f.filename:
                    return back("启用「样刊 + 稿约融合」时，请在下方补充上传一份稿约文件（PDF / .docx / TXT）。")
                g_suffix = Path(guide_f.filename).suffix.lower()
                if g_suffix not in app_mod.extract_journal.SOURCE_SUFFIXES:
                    return back("稿约文件只支持 PDF、Word（.docx）或 TXT。")
        elif suffix not in app_mod.extract_journal.SOURCE_SUFFIXES:
            return back(
                "只收 PDF、Word（.docx）或 TXT。.doc 老格式请先另存为 .docx；"
                "扫描件请用 PDF/Word，并确认本机 OCR 可用。"
            )
        if not app_mod.JID_RE.match(jid):
            return back("期刊代号只能用小写字母、数字、下划线，2–24 位，例如 jryj")
        # AI 不可用而用户仍点了「抽取」时，不把整条路堵死：改走手工建库，
        # 读文后生成基线草稿，字段在复核页填。用户明确选 manual 时同理。
        manual = mode == "manual" or (mode == "auto" and not app_mod.ai_assist.available())
        lock = app_mod.job_lock(f"journal:{jid}")
        if not lock.acquire(blocking=False):
            return back("这本期刊正在抽取或发布，请稍候再试。", 409)
        try:
            # 持锁后再查一次，避免长时间抽取期间另一请求已完成同名发布。
            if (app_mod.RULES_DIR / f"{jid}.json").exists():
                return back(f"代号 {jid} 已被占用，换一个")

            d = app_mod.DRAFT_DIR / jid
            d.mkdir(parents=True, exist_ok=True)
            src = d / f"source{suffix}"
            f.save(src)

            try:
                if mode == "hybrid":
                    import infer_ruleset
                    g_suffix = Path(guide_f.filename).suffix.lower()
                    g_src = d / f"guide{g_suffix}"
                    guide_f.save(g_src)
                    rules, report, text = infer_ruleset.infer_hybrid(
                        src,
                        g_src,
                        jid=jid,
                        name_zh=name,
                        baseline_id=baseline,
                        log=app_mod.app.logger.warning,
                    )
                elif mode == "sample":
                    import infer_ruleset
                    rules, report, text = infer_ruleset.infer_from_docx(
                        src,
                        jid=jid,
                        name_zh=name,
                        baseline_id=baseline,
                    )
                else:
                    # 抽取过程的事件（截断降级重试、OCR 丢页/低文字层）必须记进
                    # 服务日志——CLI 链路走 stderr，web 链路不传 log 就全部静默，
                    # draft.json 里只有结果，查不到「发生过」。
                    rules, report, text = app_mod.extract_journal.extract(
                        src,
                        jid=jid,
                        name_zh=name,
                        log=app_mod.app.logger.warning,
                        manual=manual,
                        baseline_id=baseline,
                    )
            except Exception as e:  # noqa: BLE001
                app_mod.app.logger.exception("建刊抽取/反推失败")
                return back(f"解析文件失败：{e}")

            app_mod.write_json_atomic(d / "draft.json", rules)
            app_mod.write_json_atomic(d / "report.json", report)
            # 取文结果单独落一份，供复核时检索；不能用 source.txt 命名——上传的
            # 稿约本身可能就叫 source.txt，会把原件覆盖掉。
            (d / "source_text.txt").write_text(text, encoding="utf-8")
            return redirect(url_for("journal_draft", jid=jid))
        finally:
            lock.release()

    def journal_draft(jid):
        d = draft_dir(app_mod, jid)
        rules = app_mod.read_json(d / "draft.json", {}) or {}
        return _render_draft(app_mod, jid, rules, _draft_report(app_mod, d))

    def journal_draft_edit(jid):
        """把复核页手工修正的字段写回草稿，并重新计算继承披露与校验结果。"""
        if not app_mod.JID_RE.match(jid or ""):
            abort(404)
        lock = app_mod.job_lock(f"journal:{jid}")
        if not lock.acquire(blocking=False):
            return app_mod.busy_409(
                "这本期刊正在处理",
                "抽取或发布尚未结束，本次修改没有保存。请稍候再试。",
            )
        try:
            d = draft_dir(app_mod, jid)
            rules = app_mod.read_json(d / "draft.json", {}) or {}
            if not rules:
                return (
                    render_template(
                        "error.html",
                        code="404",
                        title="草稿不存在",
                        hint="这份草稿可能已被删除；请返回规则库重新建刊。",
                    ),
                    404,
                )
            values = {k[2:]: v for k, v in request.form.items() if k.startswith("f_")}
            structural = None
            if request.form.get("s_structural"):
                # 复选框未勾选时浏览器不提交该键：按 context 里的完整清单补齐
                # False，否则「取消必备」在服务端读不到、等于没保存。
                ctx = app_mod.extract_journal.structural_fields(rules)
                structural = {
                    "anonymous": "s_anon" in request.form,
                    "author_page": "s_author_page" in request.form,
                    "english_section": request.form.get("s_english_section", ""),
                    "blocks": {
                        b["index"]: f"s_blk_{b['index']}" in request.form
                        for b in ctx["blocks"]
                    },
                    "statements": {
                        s["key"]: f"s_st_{s['key']}" in request.form
                        for s in ctx["statements"]
                    },
                }
            new_rules, report, errors = app_mod.extract_journal.apply_manual(
                rules, values, structural=structural
            )
            if errors:
                # 有错就整单不落盘：不能把一半修正写进草稿，复核页显示的
                # 值与磁盘上的值必须是同一份。
                return _render_draft(
                    app_mod,
                    jid,
                    rules,
                    _draft_report(app_mod, d),
                    error="；".join(errors),
                    status=400,
                )
            app_mod.write_json_atomic(d / "draft.json", new_rules)
            app_mod.write_json_atomic(d / "report.json", report)
            return redirect(url_for("journal_draft", jid=jid))
        finally:
            lock.release()

    def journal_publish(jid):
        if not app_mod.JID_RE.match(jid or ""):
            abort(404)
        lock = app_mod.job_lock(f"journal:{jid}")
        if not lock.acquire(blocking=False):
            return app_mod.busy_409(
                "这本期刊正在发布",
                "另一轮构建或清理尚未结束，本次没有重复发布。请稍候再试。",
            )
        try:
            return _journal_publish(app_mod, jid)
        finally:
            lock.release()

    def journal_discard(jid):
        if not app_mod.JID_RE.match(jid or ""):
            abort(404)
        lock = app_mod.job_lock(f"journal:{jid}")
        if not lock.acquire(blocking=False):
            return app_mod.busy_409(
                "期刊草稿正在处理中",
                "构建或发布尚未结束，本次没有丢弃草稿。",
            )
        try:
            try:
                shutil.rmtree(draft_dir(app_mod, jid))
            except OSError:
                return (
                    render_template(
                        "error.html",
                        code="…",
                        title="草稿暂未丢弃",
                        hint="有文件仍被占用，请关闭预览窗口后重试。",
                    ),
                    409,
                )
            return redirect(url_for("journals"))
        finally:
            lock.release()

    def journal_export(jid):
        """导出单本期刊规则集 JSON 文件，方便课题组内共享与备份。"""
        if not app_mod.JID_RE.match(jid or ""):
            abort(404)
        p = app_mod.RULES_DIR / f"{jid}.json"
        if not p.is_file():
            abort(404)
        name = ((app_mod.rules_of(jid) or {}).get("journal") or {}).get("name_zh") or jid
        return app_mod.attachment(
            p, f"{name}-{jid}.json", f"{jid}.json", "application/json"
        )

    def journal_import():
        """导入规则包（.json）：校验结构后落入草稿区，仍走复核与发布闸门。"""
        f = request.files.get("file")
        if not f or not f.filename:
            return render_template("journals.html", journals=app_mod.load_journals(),
                                   drafts=app_mod.draft_list(),
                                   import_error="请选择一份 .json 期刊规则包文件。"), 400
        if not f.filename.lower().endswith(".json"):
            return render_template("journals.html", journals=app_mod.load_journals(),
                                   drafts=app_mod.draft_list(),
                                   import_error="规则包只支持 .json 格式文件。"), 400
        try:
            raw_bytes = f.read(2 * 1024 * 1024)
            rules = json.loads(raw_bytes.decode("utf-8"))
        except Exception as e:  # noqa: BLE001
            return render_template("journals.html", journals=app_mod.load_journals(),
                                   drafts=app_mod.draft_list(),
                                   import_error=f"JSON 解析失败：{e}"), 400
        if not isinstance(rules, dict) or not isinstance(rules.get("journal"), dict) or not isinstance(rules.get("blocks"), list):
            return render_template("journals.html", journals=app_mod.load_journals(),
                                   drafts=app_mod.draft_list(),
                                   import_error="不是有效的格式工坊规则包（缺少 journal 或 blocks 字段）。"), 400
        jid = (request.form.get("jid") or (rules.get("journal") or {}).get("id") or Path(f.filename).stem).strip().lower()
        import re as _re
        jid = _re.sub(r"[^a-z0-9_]", "_", jid)[:24].strip("_")
        if not app_mod.JID_RE.match(jid):
            jid = f"imp_{uuid.uuid4().hex[:6]}"
        rules.setdefault("journal", {})["id"] = jid
        d = app_mod.DRAFT_DIR / jid
        d.mkdir(parents=True, exist_ok=True)
        report = {
            "ok_to_publish": True,
            "errors": [],
            "stats": {"extracted": len(rules.get("blocks") or []), "inherited": 0},
        }
        try:
            import ruleset_schema
            errs = ruleset_schema.validate(rules)
            if errs:
                report["ok_to_publish"] = False
                report["errors"] = [str(x) for x in errs]
        except Exception:
            pass
        app_mod.write_json_atomic(d / "draft.json", rules)
        app_mod.write_json_atomic(d / "report.json", report)
        return redirect(url_for("journal_draft", jid=jid))

    flask_app.add_url_rule(
        "/journals/new", endpoint="journal_new", view_func=journal_new
    )
    flask_app.add_url_rule(
        "/journal/<jid>/export", endpoint="journal_export", view_func=journal_export
    )
    flask_app.add_url_rule(
        "/journals/import",
        endpoint="journal_import",
        view_func=journal_import,
        methods=["POST"],
    )
    flask_app.add_url_rule(
        "/journals/extract",
        endpoint="journal_extract",
        view_func=journal_extract,
        methods=["POST"],
    )
    flask_app.add_url_rule(
        "/journals/draft/<jid>", endpoint="journal_draft", view_func=journal_draft
    )
    flask_app.add_url_rule(
        "/journals/draft/<jid>/edit",
        endpoint="journal_draft_edit",
        view_func=journal_draft_edit,
        methods=["POST"],
    )
    flask_app.add_url_rule(
        "/journals/draft/<jid>/publish",
        endpoint="journal_publish",
        view_func=journal_publish,
        methods=["POST"],
    )
    flask_app.add_url_rule(
        "/journals/draft/<jid>/discard",
        endpoint="journal_discard",
        view_func=journal_discard,
        methods=["POST"],
    )
