"""期刊规则库、格式查询、样张预览与换刊差异视图路由模块。

从 app.py 拆出，通过 register(flask_app, app_mod) 以原端点名注册到 Flask 应用；
所有规则目录与辅助函数均动态读取 app_mod 属性，确保测试 monkeypatch 100% 生效。
"""

from __future__ import annotations

from flask import abort, render_template, request, send_from_directory


def journal_query_view(app_mod, jid):
    """把一本刊的规则集摊平成查询页的分区视图。"""
    return app_mod.query_view.build_journal_query_view(
        jid,
        rules=app_mod.rules_of(jid),
        journal_meta=app_mod.journal_by_id(jid),
        rules_dir=app_mod.RULES_DIR,
    )


def register(flask_app, app_mod):
    """将期刊浏览、样张、格式查询与换刊差异路由注册到 flask_app，保持原端点名。"""

    def journals():
        return render_template(
            "journals.html",
            journals=app_mod.load_journals(),
            drafts=app_mod.draft_list(),
        )

    def journal_spec(jid):
        if not app_mod.JID_RE.match(jid or ""):      # 同 draft_dir：..\ 穿透先拦下
            abort(404)
        p = app_mod.RULES_DIR / f"{jid}.spec.html"
        if not p.exists():
            abort(404)
        return send_from_directory(app_mod.RULES_DIR, p.name)

    def journal_sample_pdf(jid):
        """样张 PDF 内联预览：查询页 iframe 直出，浏览器原生缩放翻页。

        只服务 build_journal.py 渲染出的既有产物，不做任何转换——预览即交付物。
        """
        if not app_mod.JID_RE.match(jid or ""):      # 同 spec：..\ 穿透先拦下
            abort(404)
        p = app_mod.RULES_DIR / f"{jid}.sample.pdf"
        if not p.exists():
            abort(404)
        return send_from_directory(app_mod.RULES_DIR, p.name)

    def journal_sample_docx(jid):
        """样板 docx 下载：在 Word/WPS 里亲手核对版式（DESIGN §11.2 用途一）。"""
        if not app_mod.JID_RE.match(jid or ""):
            abort(404)
        p = app_mod.RULES_DIR / f"{jid}.sample.docx"
        if not p.exists():
            abort(404)
        name = ((app_mod.rules_of(jid) or {}).get("journal") or {}).get("name_zh") or jid
        return app_mod.attachment(
            p,
            f"{name}-版式样板.docx",
            f"{jid}-sample.docx",
            "application/vnd.openxmlformats-officedocument"
            ".wordprocessingml.document",
        )

    def query():
        """论文格式查询：选一本深查，勾到两三本自动进入逐项对比。

        选择状态放在 URL（?journals=a,b,c）：查到的结果可以收藏、发给自己，
        后退键符合直觉。id 先过 JID_RE 再过 rules_of，不合法或不存在的直接忽略。
        """
        sel = []
        for tok in (request.args.get("journals") or "").split(","):
            if len(sel) >= app_mod.QUERY_MAX:
                break
            tok = tok.strip()
            if (
                tok
                and tok not in sel
                and app_mod.JID_RE.match(tok)
                and app_mod.rules_of(tok)
            ):
                sel.append(tok)
        views = [app_mod.journal_query_view(jid) for jid in sel]
        n_diff = app_mod._mark_diffs(views)
        for v in views:
            others = [x for x in sel if x != v["id"]]
            v["remove_url"] = (
                "/query?journals=" + ",".join(others) if others else "/query"
            )
        return render_template(
            "query.html",
            views=views,
            ids=sel,
            groups=app_mod.journal_groups(),
            journals=app_mod.load_journals(),
            n_diff=n_diff,
            query_max=app_mod.QUERY_MAX,
        )

    def diff(job):
        d = app_mod.job_dir(job)
        meta = app_mod.read_meta(d)
        a_id = meta.get("journal")
        b_id = request.args.get("to") or ""
        ra, rb = app_mod.rules_of(a_id), app_mod.rules_of(b_id)
        if not ra or not rb:
            abort(404)

        changes = app_mod.query_view.build_diff_rows(ra, rb)
        ja = app_mod.journal_by_id(a_id) or {"name": a_id}
        jb = app_mod.journal_by_id(b_id) or {"name": b_id}
        return render_template(
            "diff.html",
            job=job,
            changes=changes,
            a=ja,
            b=jb,
            n_diff=sum(1 for c in changes if not c["same"]),
            handoff=app_mod.author_info_handoff(ra, rb),
        )

    flask_app.add_url_rule("/journals", endpoint="journals", view_func=journals)
    flask_app.add_url_rule(
        "/journal/<jid>/spec", endpoint="journal_spec", view_func=journal_spec
    )
    flask_app.add_url_rule(
        "/journal/<jid>/sample.pdf",
        endpoint="journal_sample_pdf",
        view_func=journal_sample_pdf,
    )
    flask_app.add_url_rule(
        "/journal/<jid>/sample",
        endpoint="journal_sample_docx",
        view_func=journal_sample_docx,
    )
    flask_app.add_url_rule("/query", endpoint="query", view_func=query)
    flask_app.add_url_rule("/job/<job>/diff", endpoint="diff", view_func=diff)
