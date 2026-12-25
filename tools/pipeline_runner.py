"""两段式论文排版流水线编排器：解析体检（stage_parse）与补录渲染交付（stage_render）。

从 app.py 拆出，使 Web 入口聚焦路由与中间件，核心任务锁、.staging 原子提交、
隐私元数据闸门、正文白名单守卫与回滚逻辑集中在此模块。
所有外部依赖均通过 app_mod 动态读取，保证现有测试中的 monkeypatch 100% 生效。
"""

from __future__ import annotations

import json
import shutil
import threading
import time
import uuid
from pathlib import Path

_tls = threading.local()


def stage_parse(app_mod, d, jid, original):
    """解析与重解析共用任务锁，防止进行中目录被删除或重复写入。"""
    lock = app_mod.job_lock(d.name)
    if not lock.acquire(blocking=False):
        raise app_mod.RenderBusy(d.name)
    try:
        return app_mod._stage_parse(d, jid, original)
    finally:
        lock.release()


def _stage_parse(app_mod, d, jid, original):
    """解析 + 体检。产出 manuscript.ir.json 与 triage.html。"""
    src, ir = d / "manuscript.docx", d / "manuscript.ir.json"
    _prog = getattr(app_mod, "set_progress", None)
    _tok = (app_mod.read_meta(d) or {}).get("_prog_token") or ""
    if _prog and _tok:
        _prog(_tok, "正在解析文档结构（段落、图表、公式与参考文献）", "2/4")
    out = app_mod.run(["tools/parse_docx.py", src, "-o", ir])
    for ln in (out or "").splitlines():
        ln = ln.strip()
        if ln:
            app_mod.app.logger.info("[parse] %s", ln)
    ir_data = app_mod.read_json(ir)
    # 空稿在这里就拦下：0 个内容块的文件能一路渲染出「0 块成品」，
    # 用户拿到一份什么都没排的稿子，比直接报错更糟。必须在生成任何
    # 交付物之前失败，避免任务目录里留下可下载的空成品。
    if not isinstance(ir_data, dict) or not (ir_data.get("blocks") or []):
        raise app_mod.ConvertError(
            "这份稿件没有可排版的内容",
            "解析出 0 个内容块。请确认上传的不是空文档；如果原稿是扫描件或 PDF "
            "改的后缀，请提供可编辑的 .docx 源文件。",
        )
    # 解析器看到的是任务目录里的 manuscript.docx，把来源名改回用户上传的文件名
    ir_changed = False
    if original and ir_data.get("source") != original:
        ir_data["source"] = original
        ir_changed = True
    # 审稿返修记忆：若同一篇稿件曾手工修正过结构块类型，自动还原到本轮新解析的 IR（不改正文）
    has_overrides = False
    try:
        import state_db
        mkey, _ = state_db.manuscript_key(ir_data, original or "")
        prof = state_db.load_manuscript_profile(app_mod.WORK, mkey) if mkey else None
        if prof and prof.get("ir_overrides"):
            ir_data, restored = state_db.apply_saved_overrides_to_ir(ir_data, prof["ir_overrides"])
            if restored:
                ir_changed = True
                has_overrides = True
                app_mod.app.logger.info("[memory] 任务 %s 自动还原 %d 处历史结构纠偏", d.name, restored)
    except Exception:  # noqa: BLE001
        pass
    if ir_changed:
        # IR 会被 retry/details 当作恢复依据；半截 JSON 不能被误判成有效现场。
        app_mod.write_json_atomic(ir, ir_data)
    if _prog and _tok:
        _prog(_tok, "正在生成投稿合规体检与匿名风险扫描", "3/4")
    app_mod.run(
        ["tools/compliance_report.py", ir, app_mod.RULES_DIR / f"{jid}.json", "-o", d / "triage.html"]
    )
    if _prog and _tok:
        _prog(_tok, "正在执行输入稿版式体检", "4/4")
    # 仅在无 AI 改动且无历史人工纠偏时复用同源 IR，确保 preflight 与旧版零偏差。
    # 保留 app_mod._run_preflight(d, jid) 两参签名，兼容外部薄封装与测试 monkeypatch。
    ai_used = bool((ir_data.get("ai") or {}).get("used"))
    _tls.preflight_ir = ir if (not ai_used and not has_overrides) else None
    try:
        app_mod._run_preflight(d, jid)
    finally:
        _tls.preflight_ir = None
    return ir_data


def _run_preflight(app_mod, d, jid):
    """输入稿版式体检（只读）。产物 preflight.json + preflight.html。

    体检失败不挡排版：它回答的是「原稿哪里不合本刊要求」，缺了这份附加
    信息的代价远小于整次上传失败。通过 .staging.preflight.* 中转后再
    原子落盘，避免并发读写留半截 JSON/HTML；失败时把原因记进 preflight.json
    的 error 并清理过期 HTML。
    """
    out_json, out_html = d / "preflight.json", d / "preflight.html"
    stg_json, stg_html = d / ".staging.preflight.json", d / ".staging.preflight.html"
    try:
        cmd = [
            "tools/preflight.py",
            d / "manuscript.docx",
            app_mod.RULES_DIR / f"{jid}.json",
            "-o",
            stg_json,
            "--html",
            stg_html,
        ]
        reuse_ir = getattr(_tls, "preflight_ir", None)
        if reuse_ir is not None and Path(reuse_ir) == (d / "manuscript.ir.json") and Path(reuse_ir).is_file():
            cmd += ["--ir", reuse_ir]
        app_mod.run(cmd)
        if stg_json.is_file():
            app_mod.replace_with_retry(stg_json, out_json)
        if stg_html.is_file():
            app_mod.replace_with_retry(stg_html, out_html)
    except Exception as e:  # noqa: BLE001 —— 体检是附加信息，不能拖垮上传
        app_mod.app.logger.warning("版式体检未完成（任务 %s）：%s", d.name, e)
        detail = getattr(e, "detail", "") or str(e) or type(e).__name__
        try:
            app_mod.write_json_atomic(
                out_json, {"error": app_mod._scrub_local_paths(detail)[-1500:]}
            )
            # 上一轮留下的旧报告必须清掉，否则页面会把旧结论当成这次的结果。
            out_html.unlink(missing_ok=True)
        except OSError:
            app_mod.app.logger.warning("版式体检失败现场暂未写入：%s", out_json)
    finally:
        for p in (stg_json, stg_html):
            try:
                p.unlink(missing_ok=True)
            except OSError:
                pass


def _check_meta(app_mod, path, strict_people=False):
    """交付前的硬闸门：元数据没清干净就不让文件出门。"""
    try:
        return app_mod.docx_meta.assert_clean(path, strict_people=strict_people)
    except app_mod.docx_meta.MetaLeakError as e:
        raise app_mod.ConvertError(
            "成品未通过隐私检查",
            "文档属性里仍残留作者、公司或 WPS 账号信息。已停止交付，请重试；"
            "若反复出现，把下方技术细节发给开发者。",
            str(e),
        ) from e


def _cleanup_staging(app_mod, d):
    """删掉本轮未提交的 .staging 临时产物。调用方必须持任务锁。"""
    for p in d.glob(".staging.*"):
        try:
            p.unlink(missing_ok=True)
        except OSError as e:
            app_mod.app.logger.warning("临时产物暂未删除：%s（%s）", p, e)


def _guard_product_text(
    app_mod, d, src, filled_docx, out_docx, render_ir, audit_json, rules_data
):
    """运行时文字白名单闸：成品相对「补录后的稿子」只允许已登记的字符归一。

    基线必须是 filled.docx（DESIGN §10.5）：补录注入本来就插入文字，拿原稿比
    会把注入段落整批判成改字。匿名稿不参与——匿名化是故意删身份文字，不在
    正文零改动的白名单口径里。
    """
    tg = app_mod.text_guard()
    ir_data = app_mod.read_json(render_ir, {}) or {}
    block_types = {
        b.get("idx"): b.get("type", "")
        for b in ir_data.get("blocks") or []
        if isinstance(b, dict)
    }
    items = (app_mod.read_json(audit_json, {}) or {}).get("items") or []
    blocks = rules_data.get("blocks") or []
    labels = {
        b.get("type"): b.get("label")
        for b in blocks
        if b.get("lang") == "zh"
        and b.get("type") in ("abstract", "keywords")
        and b.get("label")
    }
    # 关键词切词条口径与渲染器 split_keywords 同一：分隔符归一是规则集定义的
    # 白名单动作，不按目标分隔符切就会把它误判成改字。
    kw_sep = next(
        (
            b.get("separator")
            for b in blocks
            if b.get("type") == "keywords" and b.get("lang") == "zh"
        ),
        None,
    )
    baseline = filled_docx if filled_docx.is_file() else src
    violations = tg.whitelist_violations(
        tg.document_texts(baseline),
        tg.document_texts(out_docx),
        block_types,
        items,
        labels=labels,
        kw_sep=kw_sep,
    )
    if not violations:
        return
    # 不进入提交阶段：临时产物先清掉，旧一轮成品原样可下载。
    app_mod._cleanup_staging(d)
    shown = "；".join(
        f"块 {idx}（{btype or '未知类型'}）：{before} → {after}"
        for idx, btype, before, after in violations[:5]
    )
    more = f"（共 {len(violations)} 处，只列前 5 处）" if len(violations) > 5 else ""
    raise app_mod.ConvertError(
        "成品未通过文字白名单校验",
        "排版只允许已登记的字符归一（段首/段尾空白、全角字母数字、"
        "题注/标签/编号前缀、关键词分隔符）。"
        "检测到白名单之外的文字改动，已停止交付；请把下方技术细节发给开发者。",
        f"白名单外改动 {len(violations)} 处：{shown}{more}",
    )


def stage_render(app_mod, d, jid, original, prepare=None):
    """补录内容注入 → 排版 → 审计的入口：同任务一次只放一轮进来。

    prepare 用于提交本轮输入（details/reject/citation），也必须在持锁后执行。
    否则被 RenderBusy 挡回的请求虽已显示「没有提交」，却已改写下一轮输入。
    所有产物先写 .staging 临时名，全部成功后才进入提交阶段。
    """
    lock = app_mod.job_lock(d.name)
    if not lock.acquire(blocking=False):
        raise app_mod.RenderBusy(d.name)
    try:
        if prepare is not None:
            prepare()
        return app_mod._stage_render(d, jid, original)
    finally:
        lock.release()


def _prepare_filled_manuscript(app_mod, d, src, ir, rules):
    """读取 details.json 并在有非空字段时注入原稿，返回 (render_ir, filled_docx, injected)。"""
    # details.json 由路由在抢锁前原子写（tmp + os.replace）：半截 JSON 已不可能，
    # 但 Windows 上读方仍可能在替换瞬间撞上 sharing violation（毫秒不到的窗口）。
    # 这里重试而不是静默当空表——静默会把用户刚提交的补录内容整轮丢掉。
    details = {}
    for attempt in range(3):
        try:
            details = app_mod.read_json(d / "details.json", {}) or {}
            break
        except OSError:
            if attempt == 2:
                raise
            time.sleep(0.02)

    filled_docx, filled_ir = d / "filled.docx", d / "filled.ir.json"
    injected = []
    if any((details.get(k) or "").strip() for k in details):
        app_mod.run([
            "tools/apply_details.py",
            src,
            ir,
            d / "details.json",
            rules,
            "--docx-out",
            filled_docx,
            "--ir-out",
            filled_ir,
        ])
        for row in app_mod.read_json(filled_ir, {}).get("blocks", []):
            if row.get("injected"):
                injected.append(row["type"])
        return filled_ir, filled_docx, injected

    for p in (filled_docx, filled_ir):
        p.unlink(missing_ok=True)
    return ir, filled_docx, injected


def _build_anonymized_copy(app_mod, d, jid, tmp_docx, render_ir, rules, audit_json):
    """生成匿名稿并通过严格隐私校验，返回 (anon_docx, anon_tmp)。"""
    anon_docx = d / f"manuscript.{jid}.anon.docx"
    anon_tmp = d / f".staging.{jid}.anon.docx"
    anon_tmp.unlink(missing_ok=True)
    try:
        out = app_mod.run(["tools/anonymize.py", tmp_docx, render_ir, rules, "-o", anon_tmp])
        info = json.loads(out.strip().splitlines()[-1]) if out.strip() else {}
        if not anon_tmp.is_file() or anon_tmp.stat().st_size == 0:
            raise app_mod.ConvertError("匿名稿未生成", "匿名稿临时文件缺失或为空")
        # anonymize.py 在退出前已执行 assert_clean(a.out, strict_people=True) 并
        # fail-closed 删除异常产物；仅在它显式回传 meta_checked_strict=True 时
        # 跳过外层完全重复的二次严格扫描（mock 或旧版回退仍会完整校验）。
        if info.get("meta_checked_strict") is not True:
            app_mod._check_meta(anon_tmp, strict_people=True)
    except (app_mod.ConvertError, ValueError) as e:
        # 该刊要求匿名时，匿名稿是交付要件；生成失败或隐私检查不过，
        # 不能再把署名稿当成品交付，否则用户会以为已经匿名。
        raise app_mod.ConvertError(
            "匿名稿未通过隐私检查",
            "这份稿子要求匿名，但匿名稿没有生成成功，或元数据里仍有作者信息。"
            "已停止交付，请重试；若反复出现，把下方技术细节发给开发者。",
            str(e),
        ) from e
    if info.get("removed"):
        data = app_mod.read_json(audit_json, {"items": []}) or {"items": []}
        data["anonymize"] = {
            "removed": info["removed"],
            "file": anon_docx.name if anon_docx else "",
        }
        app_mod._write_text_atomic(
            audit_json, json.dumps(data, ensure_ascii=False, indent=2)
        )
    return anon_docx, anon_tmp


def _commit_render_outputs(app_mod, d, replacements, keep, meta):
    """备份将被覆盖的旧产物、原子落位全部新产物并发布 meta，失败时尽力回滚。"""
    token = uuid.uuid4().hex
    backups, applied = {}, []
    preserve_backups = set()
    try:
        for _src, dst in replacements:
            bak = None
            if dst.exists():
                bak = d / f".rollback.{token}.{len(backups)}"
                shutil.copy2(dst, bak)
            backups[dst] = bak
        for src, dst in replacements:
            app_mod.replace_with_retry(src, dst)
            applied.append(dst)
        app_mod.write_meta(d, meta)             # 元数据最后发布，始终指向完整的新一轮
    except Exception as commit_error:
        rollback_errors = []
        for dst in reversed(applied):
            bak = backups[dst]
            try:
                if bak is None:
                    dst.unlink(missing_ok=True)
                else:
                    app_mod.replace_with_retry(bak, dst)
            except OSError as e:
                if bak is not None:
                    preserve_backups.add(bak)  # 恢复失败时，备份就是唯一旧版，绝不能清理
                rollback_errors.append(f"{dst.name}: {e}")
        if rollback_errors:
            raise app_mod.ConvertError(
                "排版结果未能完整落位",
                "文件可能被 Word 或预览程序占用。请关闭相关窗口后重试；"
                "旧产物已尽力恢复；未恢复项的备份保留在任务目录（.rollback.*），请先核对再下载。",
                "; ".join(rollback_errors),
            ) from commit_error
        raise
    finally:
        for bak in backups.values():
            if bak is not None and bak not in preserve_backups:
                try:
                    bak.unlink(missing_ok=True)
                except OSError:
                    app_mod.app.logger.warning("回滚备份暂未删除：%s", bak)

    # 新 meta 已发布后再清旧刊遗留；清理失败不应把已成功的一轮误报为失败。
    for old in (
        list(d.glob("manuscript.*.docx"))
        + list(d.glob("manuscript.*.audit.json"))
        + list(d.glob(".staging.*"))
    ):
        if old.name == "manuscript.docx" or old.name in keep:
            continue
        try:
            old.unlink(missing_ok=True)
        except OSError:
            app_mod.app.logger.warning("旧产物暂未删除：%s", old)
    try:
        (d / "error.json").unlink(missing_ok=True)
    except OSError:
        app_mod.app.logger.warning("旧错误标记暂未删除：%s", d / "error.json")


def _stage_render(app_mod, d, jid, original):
    """排版与审计的主体。调用方必须已持有本任务的渲染锁。"""
    src, ir = d / "manuscript.docx", d / "manuscript.ir.json"
    rules = app_mod.RULES_DIR / f"{jid}.json"
    outdocx = d / f"manuscript.{jid}.docx"
    tmp_docx = d / f".staging.{jid}.docx"
    tmp_docx.unlink(missing_ok=True)      # 上次中断可能留下的半成品

    t0 = time.time()
    render_ir, filled_docx, injected = _prepare_filled_manuscript(
        app_mod, d, src, ir, rules
    )

    rules_data = app_mod.read_json(rules, {}) or {}
    reject_file = d / "reject.json"
    meta = app_mod.read_meta(d)
    cmd = ["tools/render_from_ir.py", render_ir, rules, "-o", tmp_docx]
    if reject_file.is_file():
        cmd += ["--reject", reject_file]
    if meta.get("citation"):
        cmd.append("--citation")
    app_mod.run(cmd)
    app_mod._check_meta(tmp_docx)
    audit_json = tmp_docx.with_suffix(".audit.json")
    # 运行时文字白名单闸（README 的「非白名单差异不交付」）：必须在匿名稿
    # 生成之前——匿名稿是故意删文字，不适用正文比对口径。
    app_mod._guard_product_text(
        d, src, filled_docx, tmp_docx, render_ir, audit_json, rules_data
    )
    # 体检报告按"注入之后"的稿子重跑，否则填完英文摘要仍会显示"缺 6 项"
    tmp_triage = d / ".staging.triage.html"
    app_mod.run(["tools/compliance_report.py", render_ir, rules, "-o", tmp_triage])

    # 匿名稿：该刊要求正文匿名时另出一份，只删身份信息（§11.4 双版本交付）
    anon_docx = None
    anon_tmp = None
    if (rules_data.get("submission") or {}).get("anonymous"):
        anon_docx, anon_tmp = _build_anonymized_copy(
            app_mod, d, jid, tmp_docx, render_ir, rules, audit_json
        )

    tmp_audit_html = d / ".staging.audit.html"
    app_mod.run(
        ["tools/render_audit.py", audit_json, "-o", tmp_audit_html, "--job", d.name]
    )

    audit = app_mod.read_json(audit_json, {"items": []})
    audit_items = audit.get("items", [])
    # 首页数字只能数真改动：渲染器把「看过但没动」的说明项（含域锁定、
    # 跳过的引用转换、伪表格公式）也记进同一个列表，直接取 len 会把说明
    # 当改动报给用户——报告自己虚报，整套审计就没有说服力了。
    n_changed = sum(1 for it in audit_items if it.get("changed", True))
    n_notes = len(audit_items) - n_changed
    # 驳回有没有真的落上：reject.json 里的 id 若与审计条目对不上
    # （编码错位、稿子重传后指纹变了、手工拼的 id），渲染器会静默跳过——
    # 用户以为驳回成功实则原改动照做。这里数出未命中数，日志留痕 + meta
    # 带到结果页提示重驳回。
    requested_ids = []
    if reject_file.is_file():
        raw_reject = app_mod.read_json_safe(reject_file)
        if isinstance(raw_reject, dict):
            requested_ids = [x for x in raw_reject.get("ids", []) if x]
    if requested_ids:
        known = {it.get("id") for it in audit_items if it.get("id")}
        unmatched = [x for x in requested_ids if x not in known]
        if unmatched:
            app_mod.app.logger.warning(
                "驳回 id 未命中任何审计条目（任务 %s，%d/%d 条）：%s",
                d.name,
                len(unmatched),
                len(requested_ids),
                unmatched[:10],
            )
    else:
        unmatched = []
    ir_data = app_mod.read_json(render_ir) or {}
    j = app_mod.journal_by_id(jid) or {"id": jid, "name": jid}

    meta = app_mod.read_meta(d)
    meta.update({
        "job": d.name,
        "journal": jid,
        "journal_name": j["name"],
        "original": original,
        "stem": Path(original).stem or "稿件",
        "blocks": ir_data.get("block_total"),
        "audit_total": n_changed,
        "audit_notes": n_notes,
        "audit_checked": audit.get("checked_blocks"),
        "elapsed": round(time.time() - t0, 1),
        "created": time.strftime("%Y-%m-%d %H:%M"),
        "docx": outdocx.name,
        "docx_anon": anon_docx.name if anon_docx else "",
        "anon_removed": len(
            (app_mod.read_json(audit_json, {}) or {})
            .get("anonymize", {})
            .get("removed", [])
        ),
        "rejected": len(audit.get("rejected", [])),
        "rejected_unmatched": len(unmatched),
        "injected": injected,
        "stage": "rendered",
    })
    final_audit = outdocx.with_suffix(".audit.json")
    tmp_audit = tmp_docx.with_suffix(".audit.json")
    keep = {outdocx.name, final_audit.name}
    replacements = []
    if anon_docx:
        keep.add(anon_docx.name)
        replacements.append((anon_tmp, anon_docx))
    replacements.extend([
        (tmp_docx, outdocx),
        (tmp_audit, final_audit),
        (tmp_triage, d / "triage.html"),
        (tmp_audit_html, d / "audit.html"),
    ])
    _commit_render_outputs(app_mod, d, replacements, keep, meta)
    return meta
