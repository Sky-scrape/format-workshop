"""任务转换流水线、历史记录、结果交付与报告预览路由模块。

从 app.py 拆出，通过 register(flask_app, app_mod) 以原端点名注册到 Flask 应用；
所有路径、锁、阶段执行与错误页均动态读取 app_mod 属性，确保测试 monkeypatch 100% 生效。
"""

from __future__ import annotations

import io
import json
import shutil
import time
import traceback
import uuid
import zipfile
from pathlib import Path
from urllib.parse import quote

from flask import (Response, abort, jsonify, redirect, render_template,
                   request, send_from_directory, url_for)


def remember_details(app_mod, d, data):
    """保存补录表单状态；与渲染轮次共用任务锁，抢不到返回 False。

    阻断（缺件）与正常提交都要先把用户填的值落盘：缺件被退回时页面要带着
    已填内容重开，不能让人重输一遍。抢锁失败时不落笔——此刻另一轮渲染正在
    写同一份 details.json。
    """
    lock = app_mod.job_lock(d.name)
    if not lock.acquire(blocking=False):
        return False
    try:
        app_mod.write_json_atomic(d / "details.json", data)
        try:
            import state_db
            meta = app_mod.read_meta(d)
            ir = app_mod.read_json_safe(d / "manuscript.ir.json")
            mkey, mtitle = state_db.manuscript_key(ir, meta.get("original", ""))
            if mkey:
                state_db.save_manuscript_details(
                    app_mod.WORK, mkey, mtitle, data, journal=meta.get("journal", "")
                )
        except Exception:  # noqa: BLE001
            pass
        return True
    finally:
        lock.release()


def register(flask_app, app_mod):
    """将任务转换、补录、结果、重排、下载、历史与删除路由注册到 flask_app。"""

    def history():
        app_mod.sweep()
        rows = []
        for d in app_mod.WORK.iterdir() if app_mod.WORK.exists() else []:
            if not d.is_dir() or not app_mod.JOB_RE.match(d.name):
                continue
            # 逐条兜底：目录在遍历途中被清理、meta 读出意外结构，都只跳过这一行，
            # 不让一条坏数据把整个 history 页拖成 500
            try:
                m = app_mod.read_meta(d)
                if not m.get("original"):
                    continue
                # 解析失败（stage=uploaded 且无 IR）的任务不能给「继续补录」：
                # 补录页渲染得出表单、提交后渲染必败，落到「重新上传」
                # 死路。这里仅做轻量存在性/非空检查，避免历史页每次扫盘全量解析所有 IR；
                # IR 存在但损坏时不误伤——details 路由会重解析自救。
                ir_path = d / "manuscript.ir.json"
                try:
                    ir_ok = ir_path.is_file() and ir_path.stat().st_size > 1
                except OSError:
                    ir_ok = False
                stage = m.get("stage") or ("rendered" if m.get("docx") else "details")
                # 失败态现场推导：error.json 在场且没有可用成品——解析失败
                # 的任务 fail_page 不改 meta.stage（回滚契约不许碰），历史页
                # 若仍按 stage 渲染就会把失败任务照「待补录」摆出来、诱导用户去
                # 把同一错误再踩一遍。已交付任务的重渲染失败不算失败：成品还在、
                # 可下载，标「失败」反而把可用产物藏起来。
                docx_usable = bool(m.get("docx")) and (d / m["docx"]).is_file()
                has_anon = bool(m.get("docx_anon")) and (d / m["docx_anon"]).is_file()
                rows.append({
                    "job": d.name,
                    "original": m.get("original"),
                    "journal": m.get("journal_name") or m.get("journal", ""),
                    "journal_id": m.get("journal", ""),
                    "created": m.get("created", ""),
                    "stage": stage,
                    "failed": (d / "error.json").is_file() and not docx_usable,
                    "parse_failed": not ir_ok,
                    "has_anon": has_anon,
                    "pinned": bool(m.get("pinned")),
                    "audit": m.get("audit_total"),
                    "mtime": d.stat().st_mtime,
                    "mkey": m.get("mkey") or "",
                })
            except OSError:
                continue
        q = (request.args.get("q") or "").strip()
        status = (request.args.get("status") or "all").strip().lower()
        if status not in ("all", "pinned", "rendered", "details", "failed"):
            status = "all"
        import state_db
        filtered = state_db.sync_and_query_jobs(
            app_mod.WORK, rows, q=q, status=status, limit=30
        )
        return render_template(
            "history.html",
            rows=filtered,
            total_count=len(rows),
            q=q,
            status=status,
        )

    def job_delete(job):
        """单任务删除：任务目录里有论文标题与成品，24 小时 TTL 之内
        同机他人仍能看到——历史页要给「现在就删」的入口，隐私承诺才算落地。

        两层校验分开：id 格式不对是请求本身的问题（400），格式对但目录已不在
        （TTL 清掉了 / 已删过）按 404 兜底，都过才 rmtree。
        """
        if not app_mod.JOB_RE.match(job or ""):
            abort(400)
        d = app_mod.WORK / job
        if not d.is_dir():
            abort(404)
        try:
            removed = app_mod.remove_job_dir(d)
        except OSError:
            app_mod.app.logger.exception("任务删除失败：%s", job)
            return (
                render_template(
                    "error.html",
                    code="…",
                    title="任务暂未删除",
                    hint="有文件仍被 Word、预览程序或其他进程占用。请关闭相关窗口后重试；"
                    "本次没有显示为删除成功。",
                ),
                409,
            )
        if not removed:
            return app_mod.busy_409(
                "任务正在处理中",
                "排版尚未结束，为避免破坏成品，本次没有删除。请稍候再试。",
            )
        try:
            import state_db
            state_db.delete_job_record(app_mod.WORK, job)
        except Exception:  # noqa: BLE001
            pass
        return redirect(url_for("history"))

    def convert():
        f = request.files.get("file")
        jid = request.form.get("journal") or ""
        # keep 判断先过 JID_RE：..\ 反斜杠 id 不能参与 RULES_DIR 拼接，
        # 不合法的落到 keep="" 走「请选择目标期刊」的既有 400 分支
        keep = (
            jid
            if (
                app_mod.JID_RE.match(jid)
                and (app_mod.RULES_DIR / f"{jid}.json").exists()
            )
            else ""
        )
        if not f or not f.filename:
            return app_mod.render_workspace("请选择一份 DOCX 稿件", keep), 400
        name = Path(f.filename).name
        if not name.lower().endswith((".docx", ".doc")):
            return (
                app_mod.render_workspace(
                    "成品只能从 .docx / .doc 生成：排版是在你的原文件上改的，"
                    "图片、公式、脚注都靠原对象原样保留。PDF 里这些已是画面，"
                    "取不回可编辑对象，硬转出来的稿子交给编辑部反而更危险。"
                    "手头只有 PDF 的话，请向作者要源文件。",
                    keep,
                ),
                400,
            )
        if not keep:
            return app_mod.render_workspace("请选择一本目标期刊后再开始转换", ""), 400

        prog = (request.form.get("prog_token") or "").strip()
        _prog = getattr(app_mod, "set_progress", None)
        app_mod.sweep()
        job = uuid.uuid4().hex[:12]
        d = app_mod.WORK / job
        d.mkdir(parents=True, exist_ok=True)
        app_mod.write_meta(
            d,
            {
                "job": job,
                "journal": jid,
                "original": name,
                "stem": Path(name).stem or "稿件",
                "stage": "uploaded",
                "_prog_token": prog,
            },
        )

        try:
            if name.lower().endswith(".doc"):
                if _prog:
                    _prog(prog, "正在将旧版 .doc 转为 .docx", "1/4")
                raw = d / "upload.doc"
                f.save(raw)
                doc = app_mod.doc_to_docx(raw, d)
                shutil.move(str(doc), str(d / "manuscript.docx"))
                raw.unlink(missing_ok=True)
            else:
                f.save(d / "manuscript.docx")
            if _prog:
                _prog(prog, "正在解析稿件结构与执行体检", "2/4")
            app_mod.stage_parse(d, jid, name)
        except app_mod.ConvertError as e:
            if _prog:
                _prog(prog, "解析未完成", "", done=True)
            return app_mod.fail_page(d, e)
        except Exception:  # noqa: BLE001
            if _prog:
                _prog(prog, "解析出现异常", "", done=True)
            return app_mod.fail_page(
                d,
                app_mod.ConvertError(
                    *app_mod.explain(""), detail=traceback.format_exc()[-1500:]
                ),
            )

        meta = app_mod.read_meta(d)
        meta["stage"] = "details"
        meta.pop("_prog_token", None)
        app_mod.write_meta(d, meta)
        if request.form.get("fast_track") == "1":
            rules = app_mod.rules_of(jid) or {}
            prefill = {}
            try:
                import state_db
                ir = app_mod.read_json_safe(d / "manuscript.ir.json")
                mkey, _mtitle = state_db.manuscript_key(ir, name)
                if mkey:
                    prof = state_db.load_manuscript_profile(app_mod.WORK, mkey)
                    if isinstance(prof, dict) and isinstance(prof.get("details"), dict):
                        prefill = {
                            k: v
                            for k, v in prof["details"].items()
                            if isinstance(k, str) and isinstance(v, str) and v.strip()
                        }
            except Exception:  # noqa: BLE001
                prefill = {}
            try:
                rows_raw = app_mod._rows_raw(d, rules, strict=True)
                missing = app_mod.blocking_missing(rows_raw, prefill, rules)
            except Exception:  # noqa: BLE001
                missing = ["_check_error"]
            if not missing:
                def _fast_prepare():
                    if prefill:
                        app_mod.write_json_atomic(d / "details.json", prefill)
                    if prog:
                        cur_m = app_mod.read_meta(d)
                        cur_m["_prog_token"] = prog
                        app_mod.write_meta(d, cur_m)

                try:
                    if _prog:
                        _prog(prog, "信息齐全，正在直接排版出稿", "3/4")
                    app_mod.stage_render(d, jid, name, prepare=_fast_prepare)
                    if _prog:
                        _prog(prog, "排版与审计校验完成", "4/4", done=True)
                    return redirect(url_for("result", job=job))
                except Exception as exc:  # noqa: BLE001
                    app_mod.app.logger.warning(
                        "快轨直出回退到补录页（任务 %s）：%s", job, exc
                    )
        if _prog:
            _prog(prog, "解析与体检完成", "4/4", done=True)
        return redirect(url_for("details", job=job))

    def details(job):
        d = app_mod.job_dir(job)
        meta = app_mod.read_meta(d)
        if not meta.get("journal"):
            return redirect(url_for("workspace"))

        # 换刊补录（结果页换到要求更多构件的刊）只在本页显示/本轮渲染用目标刊：
        # meta 仍由 stage_render 成功后改写，失败时旧成品与旧刊信息原样保留。
        requested_jid = request.values.get("journal")
        target_jid = requested_jid or meta["journal"]
        rules = app_mod.rules_of(target_jid)
        if requested_jid and not rules:
            abort(404)          # 显式换刊目标必须真实存在；旧任务规则被删仍按空规则降级
        rules = rules or {}

        # 换刊补录页不能继续展示旧目标刊的体检结论：预览的是「原稿 vs 目标刊」，
        # 目标一变就必须重跑。抢不到任务锁说明另一轮正在写现场，宁可先不展示，
        # 也不给旧刊口径的结论。
        switched = target_jid != meta.get("journal")
        preflight_current = not switched
        if switched and (d / "manuscript.docx").exists():
            lock = app_mod.job_lock(d.name)
            if lock.acquire(blocking=False):
                try:
                    app_mod._run_preflight(d, target_jid)
                    preflight_current = True
                finally:
                    lock.release()

        def page_context(base_meta):
            ctx = app_mod.details_context(d, base_meta)
            # 换刊时提示人员信息承接（DESIGN §13.3）：作者页/首页脚注里的内容
            # 不会自动跟着换刊产物走，提前说清楚，别等出稿后才发现少了。
            ctx["switch_notes"] = (
                app_mod.author_info_handoff(
                    app_mod.rules_of(meta.get("journal") or "") or {},
                    rules,
                    ctx.get("saved") or {},
                )
                if switched
                else []
            )
            # 原作者页字段 → 首页脚注草稿（只填进输入框，用户可改；不自动落稿）
            old_rules = app_mod.rules_of(meta.get("journal") or "") or {}
            ctx["handoff_prefill"] = (
                app_mod.author_page_handoff_text(old_rules, ctx.get("saved") or {})
                if switched
                and app_mod._author_page_enabled(old_rules)
                and not app_mod._author_page_enabled(rules)
                else ""
            )
            if not preflight_current:
                ctx["preflight"] = None
                ctx["has_preflight"] = False
            import ir_editor
            ctx["ir_outline"] = ir_editor.outline_summary(
                app_mod.read_json_safe(d / "manuscript.ir.json")
            )
            return ctx

        def view_meta(base):
            if target_jid == base.get("journal"):
                return base
            return {
                **base,
                "journal": target_jid,
                "journal_name": (app_mod.journal_by_id(target_jid) or {}).get(
                    "name", target_jid
                ),
            }

        # 文件存在但 JSON 已截断时不能被「存在即有效」骗过；原稿仍在就直接重解析。
        ir_path = d / "manuscript.ir.json"
        if ir_path.exists() and not isinstance(app_mod.read_json_safe(ir_path), dict):
            try:
                app_mod.stage_parse(d, target_jid, meta.get("original", "稿件.docx"))
            except app_mod.RenderBusy as e:
                return app_mod.busy_page(e)
            except app_mod.ConvertError as e:
                return app_mod.fail_page(d, e)
            except Exception:  # noqa: BLE001
                return app_mod.fail_page(
                    d,
                    app_mod.ConvertError(
                        *app_mod.explain(""), detail=traceback.format_exc()[-1500:]
                    ),
                )
            meta = app_mod.read_meta(d)

        if request.method == "POST":
            data, oversized = app_mod.details_helper.collect_details_form(
                request.form, rules
            )
            # 服务端长度闸：前端没有 maxlength，80MB 的 POST 体不该
            # 原样落盘再注入成品。超限是请求本身的问题，按 400 拒掉。
            if oversized:
                return (
                    render_template(
                        "error.html",
                        code="400",
                        title="填写内容过长",
                        hint=f"{'、'.join(oversized)} 超过 {app_mod.DETAIL_FIELD_MAX} 字上限，"
                        "请删减后再提交（一篇论文用不到这么长）。",
                    ),
                    400,
                )
            citation = request.form.get("citation") == "on"
            # 本机作者档案：用户显式勾选「记住这些信息」才落盘（§10.7 默认
            # 会话级）。只收与论文无关的身份字段，论文专属字段由模块白名单挡掉。
            if request.form.get("remember_profile") == "on":
                app_mod.author_profile.remember(data)

            # 结构性要件阻断（DESIGN §10.4）：稿件本体缺件时不允许开始排版。
            # 放在长度闸之后——超长输入先按请求错误拒掉，不必跑体检。
            try:
                rows_raw = app_mod._rows_raw(d, rules, strict=True)
            except Exception:  # noqa: BLE001 —— 查不到缺件不等于没有缺件，不能失败开放
                return app_mod.fail_page(
                    d,
                    app_mod.ConvertError(
                        "无法核对稿件必备要件",
                        "体检过程出错，未开始排版。请重试；若反复出现，把下方技术细节发给开发者。",
                        traceback.format_exc()[-1500:],
                    ),
                )
            blocking = app_mod.blocking_missing(rows_raw, data, rules)
            if blocking:
                # 表单状态必须留下：用户填的英文摘要不能因为正文还缺件就被丢掉。
                if not remember_details(app_mod, d, data):
                    return app_mod.busy_page(app_mod.RenderBusy(job))
                page_meta = view_meta(app_mod.read_meta(d))
                ctx = page_context(page_meta)
                ctx["submit_blocked"] = True
                return (
                    render_template("details.html", job=job, meta=page_meta, **ctx),
                    400,
                )

            prog = (request.form.get("prog_token") or "").strip()
            _prog = getattr(app_mod, "set_progress", None)

            def prepare():
                # 输入与开关都在持锁后落笔：忙碌请求必须真正零副作用。
                app_mod.write_json_atomic(d / "details.json", data)
                current = app_mod.read_meta(d)
                # 引用体系重排是唯一会改写正文/条目文字的开关，默认关，需显式勾选。
                current["citation"] = citation
                if prog:
                    current["_prog_token"] = prog
                app_mod.write_meta(d, current)

            try:
                if _prog:
                    _prog(prog, "正在注入补录信息并按目标刊重排", "1/3")
                app_mod.stage_render(
                    d, target_jid, meta.get("original", "稿件.docx"), prepare=prepare
                )
            except app_mod.RenderBusy as e:      # 忙碌态先于 ConvertError：不能落笔写现场
                return app_mod.busy_page(e)
            except app_mod.ConvertError as e:
                if _prog:
                    _prog(prog, "排版未完成", "", done=True)
                return app_mod.fail_page(d, e)
            except Exception:  # noqa: BLE001
                if _prog:
                    _prog(prog, "排版出现异常", "", done=True)
                return app_mod.fail_page(
                    d,
                    app_mod.ConvertError(
                        *app_mod.explain(""), detail=traceback.format_exc()[-1500:]
                    ),
                )
            # 换刊后输入稿体检的目标刊变了，旧报告不能再挂着；同刊重排沿用原报告。
            if target_jid != meta.get("journal") and (d / "manuscript.docx").exists():
                lock = app_mod.job_lock(d.name)
                if lock.acquire(blocking=False):
                    try:
                        app_mod._run_preflight(d, target_jid)
                    finally:
                        lock.release()
            if _prog:
                _prog(prog, "排版与审计校验完成", "3/3", done=True)
            return redirect(url_for("result", job=job))

        page_meta = view_meta(meta)
        return render_template(
            "details.html", job=job, meta=page_meta, **page_context(page_meta)
        )

    def result(job):
        d = app_mod.job_dir(job)
        meta = app_mod.read_meta(d)
        if not meta.get("docx"):
            return redirect(url_for("details", job=job))
        j = app_mod.journal_by_id(meta["journal"]) or {
            "id": meta["journal"],
            "name": meta.get("journal_name", meta["journal"]),
            "auth_class": "a-pub",
            "auth_label": "未声明",
            "status_label": "未知",
            "status": "unverified",
        }
        audit_preview = {
            "items": [],
            "categories": [],
            "total": 0,
            "truncated": False,
            "has_rejectable": False,
            "hidden_rejected": [],
        }
        jid_val = meta.get("journal") or ""
        audit_raw = (
            app_mod.read_json_safe(d / f"manuscript.{jid_val}.audit.json")
            if jid_val
            else None
        )
        try:
            from render_audit import REJECTABLE
        except Exception:  # noqa: BLE001
            REJECTABLE = set()
        rejected_ids = set()
        rej_raw = app_mod.read_json_safe(d / "reject.json")
        if isinstance(rej_raw, dict) and isinstance(rej_raw.get("ids"), list):
            rejected_ids = {str(x) for x in rej_raw["ids"] if x}
        if isinstance(audit_raw, dict) and isinstance(audit_raw.get("items"), list):
            raw_items = [it for it in audit_raw["items"] if isinstance(it, dict)]
            cat_counts = {}
            preview_rows = []
            shown_ids = set()
            has_rejectable = False
            for it in raw_items:
                act = str(it.get("action") or "格式调整")
                cat_counts[act] = cat_counts.get(act, 0) + 1
                if len(preview_rows) < 250:
                    item_id = str(it.get("id") or "")
                    is_rej = bool(item_id) and (act in REJECTABLE) and bool(it.get("changed", True))
                    if is_rej:
                        has_rejectable = True
                        shown_ids.add(item_id)
                    preview_rows.append({
                        "id": item_id,
                        "action": act,
                        "kind": str(it.get("kind") or "change"),
                        "before": str(it.get("before") or "")[:140],
                        "after": str(it.get("after") or "")[:140],
                        "target": str(it.get("target") or it.get("block_type") or "")[:60],
                        "rejectable": is_rej,
                        "rejected": is_rej and (item_id in rejected_ids),
                    })
            audit_preview = {
                "items": preview_rows,
                "categories": sorted(cat_counts.items(), key=lambda kv: -kv[1])[:10],
                "total": len(raw_items),
                "truncated": len(raw_items) > 250,
                "has_rejectable": has_rejectable,
                "hidden_rejected": sorted(rejected_ids - shown_ids),
            }
        return render_template(
            "result.html",
            job=job,
            journal=j,
            meta=meta,
            journals=app_mod.load_journals(),
            audit_preview=audit_preview,
            # 旧任务没有版式体检：第三个 tab 不渲染，也不报错
            has_preflight=(d / "preflight.html").is_file(),
        )

    def reject_edits(job):
        """按用户勾选的「保留原文」重渲染：其余改动保持不变，可反复提交。"""
        d = app_mod.job_dir(job)
        meta = app_mod.read_meta(d)
        if not meta.get("docx"):
            abort(404)
        ids = [x for x in request.form.getlist("rid") if x and len(x) < 200]
        if len(ids) > app_mod.REJECT_IDS_MAX:    # 条数闸：审计条目到不了这个量级
            abort(400)

        def prepare():
            app_mod.write_json_atomic(d / "reject.json", {"ids": ids})

        try:
            app_mod.stage_render(
                d,
                meta["journal"],
                meta.get("original", "稿件.docx"),
                prepare=prepare,
            )
        except app_mod.RenderBusy as e:      # 忙碌态先于 ConvertError：不能落笔写现场
            return app_mod.busy_page(e)
        except app_mod.ConvertError as e:
            return app_mod.fail_page(d, e)
        except Exception:  # noqa: BLE001
            return app_mod.fail_page(
                d,
                app_mod.ConvertError(
                    *app_mod.explain(""), detail=traceback.format_exc()[-1500:]
                ),
            )
        return redirect(url_for("result", job=job))

    def switch_journal(job):
        """结果页一键换刊重排：复用源稿与已填补录数据，清空旧刊 reject.json。"""
        if not app_mod.JOB_RE.match(job or ""):
            abort(404)
        d = app_mod.job_dir(job)
        jid = (request.form.get("journal") or "").strip()
        if not (
            jid
            and app_mod.JID_RE.match(jid)
            and app_mod.journal_by_id(jid)
            and (app_mod.RULES_DIR / f"{jid}.json").is_file()
        ):
            abort(400)
        if not (d / "manuscript.docx").is_file():
            abort(404)
        meta = app_mod.read_meta(d)
        if (
            jid == meta.get("journal")
            and meta.get("docx")
            and (d / meta["docx"]).is_file()
        ):
            return redirect(url_for("result", job=job))

        probe_lock = app_mod.job_lock(d.name)
        if not probe_lock.acquire(blocking=False):
            return app_mod.busy_page(app_mod.RenderBusy(job))
        probe_lock.release()

        original = meta.get("original", "稿件.docx")
        if not isinstance(app_mod.read_json_safe(d / "manuscript.ir.json"), dict):
            try:
                app_mod.stage_parse(d, jid, original)
            except app_mod.RenderBusy as e:
                return app_mod.busy_page(e)
            except app_mod.ConvertError as e:
                return app_mod.fail_page(d, e)
            except Exception:  # noqa: BLE001
                return app_mod.fail_page(
                    d,
                    app_mod.ConvertError(
                        *app_mod.explain(""), detail=traceback.format_exc()[-1500:]
                    ),
                )

        rules = app_mod.rules_of(jid) or {}
        try:
            rows_raw = app_mod._rows_raw(d, rules, strict=True)
        except Exception:  # noqa: BLE001
            return app_mod.fail_page(
                d,
                app_mod.ConvertError(
                    "无法核对稿件必备要件",
                    "换刊前的体检过程出错，未开始排版。请重试；若反复出现，把下方技术细节发给开发者。",
                    traceback.format_exc()[-1500:],
                ),
            )
        saved = app_mod.read_json(d / "details.json", {}) or {}
        if app_mod.blocking_missing(rows_raw, saved, rules):
            return redirect(url_for("details", job=job, journal=jid))

        reject_path = d / "reject.json"
        reject_backup = {"exists": False, "bytes": None}

        def prepare():
            if reject_path.is_file():
                reject_backup["exists"] = True
                reject_backup["bytes"] = reject_path.read_bytes()
                reject_path.unlink(missing_ok=True)

        def restore_reject():
            if not (reject_backup["exists"] and reject_backup["bytes"] is not None):
                return
            lock = app_mod.job_lock(d.name)
            if not lock.acquire(blocking=False):
                return
            try:
                data = json.loads(reject_backup["bytes"].decode("utf-8"))
                app_mod.write_json_atomic(reject_path, data)
            except Exception:  # noqa: BLE001
                try:
                    reject_path.write_bytes(reject_backup["bytes"])
                except OSError:
                    pass
            finally:
                lock.release()

        try:
            app_mod.stage_render(d, jid, original, prepare=prepare)
        except app_mod.RenderBusy as e:
            return app_mod.busy_page(e)
        except app_mod.ConvertError as e:
            restore_reject()
            return app_mod.fail_page(d, e)
        except Exception:  # noqa: BLE001
            restore_reject()
            return app_mod.fail_page(
                d,
                app_mod.ConvertError(
                    *app_mod.explain(""), detail=traceback.format_exc()[-1500:]
                ),
            )

        if jid != meta.get("journal") and (d / "manuscript.docx").is_file():
            lock = app_mod.job_lock(d.name)
            if lock.acquire(blocking=False):
                try:
                    app_mod._run_preflight(d, jid)
                finally:
                    lock.release()
        return redirect(url_for("result", job=job))

    def retry(job):
        d = app_mod.job_dir(job)
        meta = app_mod.read_meta(d)
        jid = request.form.get("journal") or meta.get("journal")
        # 换刊目标先过 JID_RE：不合法的 id 会被拼进渲染路径、原样写进 meta
        if not (
            jid
            and app_mod.JID_RE.match(jid)
            and (app_mod.RULES_DIR / f"{jid}.json").exists()
        ):
            abort(400)
        if not (d / "manuscript.docx").exists():
            abort(404)
        if not meta.get("docx"):
            # 还没有成品：换刊只是改后续渲染的目标，改完回补录页
            if not isinstance(app_mod.read_json_safe(d / "manuscript.ir.json"), dict):
                # IR 不存在或已截断：去补录页再渲染只会把死循环走下去。
                # 先按新刊重跑解析；再失败会落到 failed 页的「重新上传」出路。
                meta["journal"] = jid
                meta["journal_name"] = (app_mod.journal_by_id(jid) or {}).get(
                    "name", jid
                )
                try:
                    app_mod.stage_parse(d, jid, meta.get("original", "稿件.docx"))
                except app_mod.RenderBusy as e:
                    return app_mod.busy_page(e)
                except app_mod.ConvertError as e:
                    return app_mod.fail_page(d, e)
                except Exception:  # noqa: BLE001
                    return app_mod.fail_page(
                        d,
                        app_mod.ConvertError(
                            *app_mod.explain(""),
                            detail=traceback.format_exc()[-1500:],
                        ),
                    )
                meta["stage"] = "details"
                app_mod.write_meta(d, meta)
            else:
                # IR 还能用：目标刊已变，输入稿体检与 meta 写入需持锁进行
                lock = app_mod.job_lock(d.name)
                if not lock.acquire(blocking=False):
                    return app_mod.busy_page(app_mod.RenderBusy(job))
                try:
                    meta = app_mod.read_meta(d)
                    meta["journal"] = jid
                    meta["journal_name"] = (app_mod.journal_by_id(jid) or {}).get(
                        "name", jid
                    )
                    app_mod._run_preflight(d, jid)
                    app_mod.write_meta(d, meta)
                finally:
                    lock.release()
            return redirect(url_for("details", job=job))

        # 换刊重排同样受结构性要件阻断：目标刊要的构件稿件里没有、补录也没填，
        # 直接渲染就会交付缺件稿。先落到目标刊的补录页，让用户在表单里补齐。
        rules = app_mod.rules_of(jid) or {}
        try:
            rows_raw = app_mod._rows_raw(d, rules, strict=True)
        except Exception:  # noqa: BLE001 —— 查不到缺件不等于没有缺件，不能失败开放
            return app_mod.fail_page(
                d,
                app_mod.ConvertError(
                    "无法核对稿件必备要件",
                    "换刊前的体检过程出错，未开始排版。请重试；若反复出现，把下方技术细节发给开发者。",
                    traceback.format_exc()[-1500:],
                ),
            )
        saved = app_mod.read_json(d / "details.json", {}) or {}
        if app_mod.blocking_missing(rows_raw, saved, rules):
            return redirect(url_for("details", job=job, journal=jid))
        try:
            # 换刊字段由 stage_render 成功后随 meta 一起改写；提前写入的话，
            # 一次失败的换刊会让 meta 指向新刊、成品还是旧刊
            app_mod.stage_render(d, jid, meta.get("original", "稿件.docx"))
        except app_mod.RenderBusy as e:      # 忙碌态先于 ConvertError：不能落笔写现场
            return app_mod.busy_page(e)
        except app_mod.ConvertError as e:
            return app_mod.fail_page(d, e)
        except Exception:  # noqa: BLE001  与 details / reject 同款兜底：非 ConvertError
            return app_mod.fail_page(
                d,
                app_mod.ConvertError(
                    *app_mod.explain(""),   # 也不许裸 500、不写现场
                    detail=traceback.format_exc()[-1500:],
                ),
            )
        if jid != meta.get("journal") and (d / "manuscript.docx").exists():
            lock = app_mod.job_lock(d.name)
            if lock.acquire(blocking=False):
                try:
                    app_mod._run_preflight(d, jid)
                finally:
                    lock.release()
        return redirect(url_for("result", job=job))

    @app_mod.job_read_locked
    def failed(job):
        """失败页回访。fail_page 会重写 error.json 与 meta（带写副作用的 GET），
        必须与渲染提交互斥：渲染进行中访问会把旧失败写回、盖掉已提交的新 meta
        （error.json 复活 / meta 回退），与 download/job_file 同款闸。"""
        d = app_mod.job_dir(job)
        p = d / "error.json"
        if not p.exists():
            return redirect(url_for("workspace"))
        e = app_mod.read_json_safe(p) or {}
        return app_mod.fail_page(
            d,
            app_mod.ConvertError(
                e.get("title", "转换没有完成"),
                e.get("hint", ""),
                e.get("detail", ""),
            ),
        )

    @app_mod.job_read_locked
    def download(job, kind):
        d = app_mod.job_dir(job)
        meta = app_mod.read_meta(d)
        stem = meta.get("stem") or "稿件"
        jn = meta.get("journal_name") or meta.get("journal", "")
        if kind in ("docx", "docx-anon"):
            jid = meta.get("journal") or ""
            if not app_mod.JID_RE.match(jid):
                abort(404)
            anonymous = kind == "docx-anon"
            field = "docx_anon" if anonymous else "docx"
            name = meta.get(field) or ""
            # meta 也可能在硬杀后由人工修复；下载只允许当前刊对应的单一文件名，
            # 不接受绝对路径、../、反斜杠或把署名稿冒充匿名稿的字段值。
            expected = f"manuscript.{jid}{'.anon' if anonymous else ''}.docx"
            if name != expected:
                abort(404)
            p = d / name
            label = "匿名稿" if anonymous else "署名稿"
            if not p.is_file():
                abort(404)
            return app_mod.attachment(
                p,
                f"{stem}-{jn}-{label}.docx",
                f"manuscript-{meta.get('journal', 'paper')}-{kind}.docx",
                "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
            )
        if kind in app_mod.REPORT_FILES:
            name = app_mod.REPORT_FILES[kind]
            p = d / name
            if not p.is_file():
                abort(404)
            label = {
                "triage": "投稿体检",
                "audit": "审计报告",
                "preflight": "版式体检",
            }[kind]
            return app_mod.attachment(
                p, f"{stem}-{label}-{jn}.html", f"paper-{kind}.html", "text/html"
            )
        if kind == "bundle":
            jid = meta.get("journal") or ""
            if not app_mod.JID_RE.match(jid):
                abort(404)
            items = []
            for anonymous, field, label in (
                (True, "docx_anon", "匿名稿"),
                (False, "docx", "署名稿"),
            ):
                expected = f"manuscript.{jid}{'.anon' if anonymous else ''}.docx"
                if meta.get(field) == expected and (d / expected).is_file():
                    items.append((d / expected, f"{stem}-{jn}-{label}.docx"))
            for rkind, rlabel in (("triage", "投稿体检"), ("audit", "审计报告"), ("preflight", "版式体检")):
                rp = d / app_mod.REPORT_FILES[rkind]
                if rp.is_file():
                    items.append((rp, f"{stem}-{rlabel}-{jn}.html"))
            if not items:
                abort(404)
            date_str = time.strftime("%Y%m%d")
            folder_name = f"{stem}-{jn}-{date_str}"
            buf = io.BytesIO()
            with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as zf:
                for src_path, arc_name in items:
                    zf.write(src_path, arcname=f"{folder_name}/{arc_name}")
            buf.seek(0)
            zip_name = f"{folder_name}.zip"
            resp = Response(buf.getvalue(), mimetype="application/zip")
            resp.headers["Content-Disposition"] = (
                f'attachment; filename="paper-bundle.zip"; '
                f"filename*=UTF-8''{quote(zip_name)}"
            )
            return resp
        abort(404)

    def job_pin(job):
        """切换任务置顶保留状态（置顶后免受 24 小时 TTL 自动清理）。"""
        d = app_mod.job_dir(job)
        lock = app_mod.job_lock(d.name)
        if not lock.acquire(blocking=False):
            return app_mod.busy_409("任务正在处理中", "请稍后再修改保留状态。")
        try:
            m = app_mod.read_meta(d)
            m["pinned"] = not bool(m.get("pinned"))
            app_mod.write_meta(d, m)
        finally:
            lock.release()
        return redirect(url_for("history"))

    def ir_outline(job):
        """交互式 IR 结构大纲纠偏：仅修改段落块语义类型，绝不触碰正文文字。"""
        d = app_mod.job_dir(job)
        payload = request.get_json(silent=True) or {}
        overrides = payload.get("overrides")
        if not isinstance(overrides, dict):
            return jsonify(ok=False, message="缺少有效的结构纠偏参数。"), 400
        lock = app_mod.job_lock(d.name)
        if not lock.acquire(blocking=False):
            return jsonify(ok=False, message="任务正在处理中，请稍后再保存结构纠偏。"), 409
        try:
            ir_path = d / "manuscript.ir.json"
            ir = app_mod.read_json_safe(ir_path)
            if not isinstance(ir, dict):
                return jsonify(ok=False, message="找不到可编辑的解析结构文件。"), 404
            import ir_editor
            old_by_idx = {
                str(b.get("idx")): (str(b.get("type") or ""), str(b.get("text") or ""))
                for b in (ir.get("blocks") or []) if isinstance(b, dict)
            }
            new_ir, changed = ir_editor.apply_block_overrides(ir, overrides)
            if changed:
                app_mod.write_json_atomic(ir_path, new_ir)
                meta = app_mod.read_meta(d)
                try:
                    import state_db
                    mkey, mtitle = state_db.manuscript_key(new_ir, meta.get("original", ""))
                    if mkey:
                        state_db.save_manuscript_overrides(app_mod.WORK, mkey, mtitle, new_ir, overrides)
                    fs_samples = []
                    for k_idx, new_t in overrides.items():
                        old_t, txt = old_by_idx.get(str(k_idx), ("", ""))
                        if txt and new_t and new_t != old_t:
                            fs_samples.append({"snippet": txt[:80], "old_type": old_t, "new_type": str(new_t)})
                    if fs_samples:
                        state_db.record_fewshot_examples(app_mod.WORK, fs_samples, journal=meta.get("journal", ""))
                except Exception:  # noqa: BLE001
                    pass
                jid = meta.get("journal") or ""
                if jid and (app_mod.RULES_DIR / f"{jid}.json").is_file():
                    try:
                        app_mod.run([
                            "tools/compliance_report.py",
                            ir_path,
                            app_mod.RULES_DIR / f"{jid}.json",
                            "-o",
                            d / "triage.html",
                        ])
                    except Exception:  # noqa: BLE001
                        app_mod.app.logger.warning("结构纠偏后刷新体检失败（任务 %s）", job)
            return jsonify(
                ok=True,
                changed=changed,
                outline=ir_editor.outline_summary(new_ir),
                message=(f"已保存 {changed} 处结构纠偏，后续排版将按新结构生效。" if changed else "未检测到结构改动。"),
            )
        finally:
            lock.release()

    @app_mod.job_read_locked
    def visual_preview(job):
        """按需触发本机排版视觉抽检（生成原稿与成品前两页 PNG 缩略图供并排对照）。"""
        d = app_mod.job_dir(job)
        meta = app_mod.read_meta(d)
        docx_name = meta.get("docx") or ""
        if not docx_name or not (d / docx_name).is_file():
            return jsonify(ok=False, message="找不到已排版的成品文件。"), 404
        import visual_preview as vp
        orig_path = d / "manuscript.docx"
        res = vp.render_compare_preview(
            orig_path if orig_path.is_file() else None,
            d / docx_name,
            d,
            max_pages=2,
        )
        urls = [url_for("job_preview_img", job=job, name=n) for n in res["images"]]
        orig_urls = [url_for("job_preview_img", job=job, name=n) for n in res["orig_images"]]
        return jsonify(ok=res["ok"], images=urls, orig_images=orig_urls, message=res["message"])

    @app_mod.job_read_locked
    def job_preview_img(job, name):
        """返回本机视觉抽检生成的缩略图（严格限制 preview_p[1-4].png 与 orig_p[1-4].png）。"""
        allowed = (
            "preview_p1.png", "preview_p2.png", "preview_p3.png", "preview_p4.png",
            "orig_p1.png", "orig_p2.png", "orig_p3.png", "orig_p4.png",
        )
        if name not in allowed:
            abort(404)
        d = app_mod.job_dir(job)
        if not (d / name).is_file():
            abort(404)
        return send_from_directory(d, name, mimetype="image/png")

    def _run_matrix_eval(ir, jids):
        """对同一份稿件 IR 横向运行多本期刊的只读合规预体检。"""
        cr = app_mod.compliance()
        results = []
        for jid in jids:
            rules = app_mod.rules_of(jid)
            if not rules:
                continue
            jm = app_mod.journal_by_id(jid) or {"id": jid, "name": jid}
            res = cr.check(ir, rules)
            missing = [
                n for t, _lang, n, ok, req in res.get("rows_raw", [])
                if not ok and req
                and t not in cr.NON_ACTIONABLE
                and t not in cr.EXTERNAL_BLOCKS
                and t not in cr.DETAIL_BLOCKS
            ]
            tl = res.get("total_limit") or {}
            al = res.get("abstract_limit") or {}
            cite = res.get("citation") or {}
            anon = res.get("anonymous") or {}
            risks = res.get("anonymity_risks") or []
            results.append({
                "jid": jid,
                "name": jm.get("name", jid),
                "en": jm.get("en", ""),
                "missing": missing,
                "total_limit": tl,
                "abstract_limit": al,
                "citation": cite,
                "anon_required": bool(anon.get("required")),
                "anon_risk_count": len(risks),
            })
        return results

    def triage_matrix():
        """多刊横向预体检：上传一次稿件或复用已有任务，勾选 2–6 本刊秒出横向体检矩阵。"""
        journals = app_mod.load_journals()
        error = None
        results = []
        selected = []
        job_id = (request.values.get("job") or "").strip()
        source_name = ""

        if request.method == "POST":
            selected = [
                x.strip() for x in request.form.getlist("journals")
                if x.strip() and app_mod.JID_RE.match(x.strip()) and app_mod.rules_of(x.strip())
            ][:6]
            if len(selected) < 2:
                error = "请至少勾选 2 本意向目标期刊（最多 6 本）进行横向预体检。"
            else:
                ir = None
                if job_id and app_mod.JOB_RE.match(job_id):
                    d = app_mod.WORK / job_id
                    ir = app_mod.read_json_safe(d / "manuscript.ir.json")
                    meta = app_mod.read_meta(d) if d.is_dir() else {}
                    source_name = meta.get("original") or ""
                else:
                    f = request.files.get("file")
                    if not f or not f.filename:
                        error = "请上传一份 .docx 或 .doc 稿件。"
                    else:
                        fname = Path(f.filename).name
                        if not fname.lower().endswith((".docx", ".doc")):
                            error = "多刊预体检仅支持 .docx / .doc 稿件。"
                        else:
                            app_mod.sweep()
                            job_id = uuid.uuid4().hex[:12]
                            d = app_mod.WORK / job_id
                            d.mkdir(parents=True, exist_ok=True)
                            app_mod.write_meta(d, {
                                "job": job_id, "journal": selected[0],
                                "original": fname, "stem": Path(fname).stem or "稿件",
                                "stage": "uploaded",
                            })
                            try:
                                if fname.lower().endswith(".doc"):
                                    raw = d / "upload.doc"
                                    f.save(raw)
                                    doc = app_mod.doc_to_docx(raw, d)
                                    shutil.move(str(doc), str(d / "manuscript.docx"))
                                    raw.unlink(missing_ok=True)
                                else:
                                    f.save(d / "manuscript.docx")
                                ir = app_mod.stage_parse(d, selected[0], fname)
                                meta = app_mod.read_meta(d)
                                meta["stage"] = "details"
                                app_mod.write_meta(d, meta)
                                source_name = fname
                            except Exception as e:  # noqa: BLE001
                                error = f"稿件解析失败：{e}"
                if not error and isinstance(ir, dict):
                    results = _run_matrix_eval(ir, selected)
        elif job_id and app_mod.JOB_RE.match(job_id):
            d = app_mod.WORK / job_id
            if d.is_dir():
                meta = app_mod.read_meta(d)
                source_name = meta.get("original") or ""
                if meta.get("journal"):
                    selected = [meta["journal"]]

        return render_template(
            "triage_matrix.html",
            journals=journals,
            selected=selected,
            results=results,
            job_id=job_id,
            source_name=source_name,
            error=error,
        )

    @app_mod.job_read_locked
    def job_file(job, name):
        """仅用于 iframe 预览报告（投稿体检 / 审计 / 输入稿体检）。"""
        if name not in app_mod.REPORT_FILES.values():
            abort(404)
        d = app_mod.job_dir(job)
        if not (d / name).is_file():
            abort(404)
        return send_from_directory(d, name)

    def batch_export(job):
        """多刊一键批量导出 ZIP：在隔离临时目录逐刊运行完整渲染与闸门校验，绝不改写原任务。"""
        import tempfile

        d = app_mod.job_dir(job)
        meta = app_mod.read_meta(d)
        if not (d / "manuscript.docx").is_file() or not (d / "manuscript.ir.json").is_file():
            abort(404)

        raw_jids = request.form.getlist("journals")
        jids = []
        seen = set()
        for x in raw_jids:
            jid = (x or "").strip()
            if jid and jid not in seen and app_mod.JID_RE.match(jid) and app_mod.rules_of(jid):
                seen.add(jid)
                jids.append(jid)
            if len(jids) >= 5:
                break
        if not jids:
            return jsonify(ok=False, message="请至少选择 1 本有效期刊（最多 5 本）进行批量导出。"), 400

        lock = app_mod.job_lock(d.name)
        if not lock.acquire(blocking=False):
            return jsonify(ok=False, message="该任务正在处理中，请稍后再批量导出。"), 409

        try:
            stem = meta.get("stem") or "稿件"
            original = meta.get("original") or f"{stem}.docx"
            saved = app_mod.read_json(d / "details.json", {}) or {}
            date_str = time.strftime("%Y%m%d")
            root_folder = f"{stem}-多刊批量导出-{date_str}"

            buf = io.BytesIO()
            summary_lines = [
                f"格式工坊 · 多刊批量导出汇总（{time.strftime('%Y-%m-%d %H:%M')}）",
                f"源稿件：{original}",
                f"目标期刊数：{len(jids)}",
                "",
            ]
            succeeded = 0

            with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as zf:
                for jid in jids:
                    jm = app_mod.journal_by_id(jid) or {"id": jid, "name": jid}
                    jn = jm.get("name", jid)
                    rules = app_mod.rules_of(jid) or {}
                    try:
                        rows_raw = app_mod._rows_raw(d, rules, strict=False)
                        missing = app_mod.blocking_missing(rows_raw, saved, rules)
                        if missing:
                            summary_lines.append(f"[跳过] {jn}（{jid}）：缺少必备要件（{'、'.join(missing)}），请先补录后单独导出。")
                            continue
                    except Exception as e:  # noqa: BLE001
                        summary_lines.append(f"[失败] {jn}（{jid}）：要件校验异常（{e}）。")
                        continue

                    with tempfile.TemporaryDirectory(prefix=f"batch_{jid}_") as td_str:
                        td = Path(td_str)
                        shutil.copy2(d / "manuscript.docx", td / "manuscript.docx")
                        shutil.copy2(d / "manuscript.ir.json", td / "manuscript.ir.json")
                        if (d / "details.json").is_file():
                            shutil.copy2(d / "details.json", td / "details.json")
                        app_mod.write_meta(td, {
                            "job": td.name,
                            "journal": jid,
                            "journal_name": jn,
                            "original": original,
                            "stem": stem,
                            "stage": "details",
                        })
                        try:
                            app_mod.stage_render(td, jid, original)
                            tmeta = app_mod.read_meta(td)
                            added = 0
                            for anonymous, field, label in (
                                (True, "docx_anon", "匿名稿"),
                                (False, "docx", "署名稿"),
                            ):
                                expected = f"manuscript.{jid}{'.anon' if anonymous else ''}.docx"
                                if tmeta.get(field) == expected and (td / expected).is_file():
                                    zf.write(td / expected, arcname=f"{root_folder}/{jn}/{stem}-{jn}-{label}.docx")
                                    added += 1
                            for rkind, rlabel in (("audit", "审计报告"), ("triage", "投稿体检")):
                                rp = td / app_mod.REPORT_FILES[rkind]
                                if rp.is_file():
                                    zf.write(rp, arcname=f"{root_folder}/{jn}/{stem}-{rlabel}-{jn}.html")
                            if added:
                                succeeded += 1
                                summary_lines.append(f"[成功] {jn}（{jid}）：已导出 {added} 份成品 DOCX 及配套报告。")
                            else:
                                summary_lines.append(f"[失败] {jn}（{jid}）：未生成可用成品文件。")
                        except Exception as e:  # noqa: BLE001
                            summary_lines.append(f"[失败] {jn}（{jid}）：{e}")

                zf.writestr(f"{root_folder}/导出汇总.txt", "\n".join(summary_lines).encode("utf-8"))

            if succeeded == 0:
                return jsonify(
                    ok=False,
                    message="所选期刊均未成功生成成品（可能存在必备要件缺失，请先在补录页补齐后重试）。",
                    summary=summary_lines,
                ), 400

            buf.seek(0)
            zip_name = f"{root_folder}.zip"
            resp = Response(buf.getvalue(), mimetype="application/zip")
            resp.headers["Content-Disposition"] = (
                f'attachment; filename="paper-batch-export.zip"; '
                f"filename*=UTF-8''{quote(zip_name)}"
            )
            return resp
        finally:
            lock.release()

    # ------------------------------------------------------------ AI 深度工作流路由（全只读/草稿，绝不改写正文）
    def _require_ai_ready():
        if not app_mod.ai_assist.available():
            return jsonify(ok=False, message="尚未启用 AI 配置，请先在「设置」页配置模型接口。"), 400
        return None

    @app_mod.job_read_locked
    def ai_draft_field(job):
        err = _require_ai_ready()
        if err:
            return err
        d = app_mod.job_dir(job)
        ir = app_mod.read_json_safe(d / "manuscript.ir.json")
        if not isinstance(ir, dict):
            return jsonify(ok=False, message="找不到稿件解析结果。"), 404
        meta = app_mod.read_meta(d)
        rules = app_mod.rules_of(meta.get("journal") or "") or {}
        payload = request.get_json(silent=True) or {}
        field = str(payload.get("field") or "").strip()
        try:
            import ai_workflows
            draft = ai_workflows.generate_detail_draft(field, ir, rules)
            return jsonify(ok=True, field=field, draft=draft)
        except ValueError as e:
            return jsonify(ok=False, message=str(e)), 400
        except Exception as e:  # noqa: BLE001
            return jsonify(ok=False, message=f"草稿生成失败：{e}"), 500

    @app_mod.job_read_locked
    def ai_anonymity_scan(job):
        err = _require_ai_ready()
        if err:
            return err
        d = app_mod.job_dir(job)
        ir = app_mod.read_json_safe(d / "manuscript.ir.json")
        if not isinstance(ir, dict):
            return jsonify(ok=False, message="找不到稿件解析结果。"), 404
        try:
            import ai_workflows
            findings = ai_workflows.audit_anonymity_semantic(ir, cache_dir=app_mod.WORK)
            return jsonify(ok=True, findings=findings, count=len(findings))
        except Exception as e:  # noqa: BLE001
            return jsonify(ok=False, message=f"匿名语义审查失败：{e}"), 500

    @app_mod.job_read_locked
    def ai_ref_check(job):
        err = _require_ai_ready()
        if err:
            return err
        d = app_mod.job_dir(job)
        ir = app_mod.read_json_safe(d / "manuscript.ir.json")
        if not isinstance(ir, dict):
            return jsonify(ok=False, message="找不到稿件解析结果。"), 404
        ref_items = [
            b for b in (ir.get("blocks") or [])
            if isinstance(b, dict) and b.get("type") == "reference_item"
        ]
        if not ref_items:
            return jsonify(ok=True, parsed=[], check={"total_refs": 0, "cited_numbers_count": 0, "out_of_range_citations": [], "incomplete_refs": [], "uncited_refs": []}, message="稿件中未检测到参考文献条目。")
        try:
            import ai_workflows
            parsed = ai_workflows.parse_references_ai(ref_items, cache_dir=app_mod.WORK)
            check = ai_workflows.cross_check_citations(ir, parsed)
            return jsonify(ok=True, parsed=parsed, check=check)
        except Exception as e:  # noqa: BLE001
            return jsonify(ok=False, message=f"参考文献核验失败：{e}"), 500

    @app_mod.job_read_locked
    def ai_visual_inspect(job):
        err = _require_ai_ready()
        if err:
            return err
        d = app_mod.job_dir(job)
        meta = app_mod.read_meta(d)
        imgs = [d / name for name in ("preview_p1.png", "preview_p2.png") if (d / name).is_file()]
        if not imgs:
            return jsonify(ok=False, message="请先点击上方「生成首页排版预览」，生成截图后再调用视觉质检。"), 400
        jname = meta.get("journal_name") or meta.get("journal") or "目标期刊"
        try:
            import ai_workflows
            report = ai_workflows.inspect_preview_visual(imgs, jname)
            return jsonify(ok=True, report=report)
        except Exception as e:  # noqa: BLE001
            return jsonify(ok=False, message=f"视觉版式质检失败：{e}"), 500

    @app_mod.job_read_locked
    def ai_advisor(job):
        err = _require_ai_ready()
        if err:
            return err
        d = app_mod.job_dir(job)
        ir = app_mod.read_json_safe(d / "manuscript.ir.json")
        meta = app_mod.read_meta(d)
        rules = app_mod.rules_of(meta.get("journal") or "") or {}
        preflight = app_mod.read_json_safe(d / "preflight.json")
        payload = request.get_json(silent=True) or {}
        question = str(payload.get("question") or "").strip()
        try:
            import ai_workflows
            answer = ai_workflows.ask_submission_advisor(
                question, ir=ir, rules=rules, meta=meta, preflight=preflight
            )
            return jsonify(ok=True, answer=answer)
        except ValueError as e:
            return jsonify(ok=False, message=str(e)), 400
        except Exception as e:  # noqa: BLE001
            return jsonify(ok=False, message=f"投稿顾问响应失败：{e}"), 500

    flask_app.add_url_rule("/history", endpoint="history", view_func=history)
    flask_app.add_url_rule(
        "/job/<job>/delete",
        endpoint="job_delete",
        view_func=job_delete,
        methods=["POST"],
    )
    flask_app.add_url_rule(
        "/job/<job>/pin",
        endpoint="job_pin",
        view_func=job_pin,
        methods=["POST"],
    )
    flask_app.add_url_rule(
        "/job/<job>/ir-outline",
        endpoint="ir_outline",
        view_func=ir_outline,
        methods=["POST"],
    )
    flask_app.add_url_rule(
        "/job/<job>/batch-export",
        endpoint="batch_export",
        view_func=batch_export,
        methods=["POST"],
    )
    flask_app.add_url_rule(
        "/job/<job>/ai/draft-field",
        endpoint="ai_draft_field",
        view_func=ai_draft_field,
        methods=["POST"],
    )
    flask_app.add_url_rule(
        "/job/<job>/ai/anonymity-scan",
        endpoint="ai_anonymity_scan",
        view_func=ai_anonymity_scan,
        methods=["POST"],
    )
    flask_app.add_url_rule(
        "/job/<job>/ai/ref-check",
        endpoint="ai_ref_check",
        view_func=ai_ref_check,
        methods=["POST"],
    )
    flask_app.add_url_rule(
        "/job/<job>/ai/visual-inspect",
        endpoint="ai_visual_inspect",
        view_func=ai_visual_inspect,
        methods=["POST"],
    )
    flask_app.add_url_rule(
        "/job/<job>/ai/advisor",
        endpoint="ai_advisor",
        view_func=ai_advisor,
        methods=["POST"],
    )
    flask_app.add_url_rule(
        "/job/<job>/visual-preview",
        endpoint="visual_preview",
        view_func=visual_preview,
        methods=["POST"],
    )
    flask_app.add_url_rule(
        "/job/<job>/preview/<name>",
        endpoint="job_preview_img",
        view_func=job_preview_img,
    )
    flask_app.add_url_rule(
        "/triage-matrix",
        endpoint="triage_matrix",
        view_func=triage_matrix,
        methods=["GET", "POST"],
    )
    flask_app.add_url_rule(
        "/convert", endpoint="convert", view_func=convert, methods=["POST"]
    )
    flask_app.add_url_rule(
        "/job/<job>/details",
        endpoint="details",
        view_func=details,
        methods=["GET", "POST"],
    )
    flask_app.add_url_rule("/result/<job>", endpoint="result", view_func=result)
    flask_app.add_url_rule(
        "/job/<job>/reject",
        endpoint="reject_edits",
        view_func=reject_edits,
        methods=["POST"],
    )
    flask_app.add_url_rule(
        "/job/<job>/switch_journal",
        endpoint="switch_journal",
        view_func=switch_journal,
        methods=["POST"],
    )
    flask_app.add_url_rule(
        "/job/<job>/retry", endpoint="retry", view_func=retry, methods=["POST"]
    )
    flask_app.add_url_rule("/job/<job>/failed", endpoint="failed", view_func=failed)
    flask_app.add_url_rule(
        "/job/<job>/download/<kind>", endpoint="download", view_func=download
    )
    flask_app.add_url_rule(
        "/job/<job>/<name>", endpoint="job_file", view_func=job_file
    )
