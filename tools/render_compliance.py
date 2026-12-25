"""投稿合规体检报告 HTML 渲染器（将 compliance_report.check 的结果渲染为 triage.html）。

从 tools/compliance_report.py 拆出，与 render_audit.py / render_spec.py /
render_preflight.py 保持一致的「检查引擎 + HTML 渲染器」职责分层。
"""

from __future__ import annotations

import html

from report_theme import BASE

DEFAULT_NON_ACTIONABLE = {"article_number", "document_code", "received_date"}
DEFAULT_EXTERNAL_BLOCKS = {"highlights"}
DEFAULT_DETAIL_BLOCKS = {"corresponding_author"}
DEFAULT_SCOPE_FILTER = {
    "正文": "body",
    "正文（含字符）": "body",
    "全文": "all",
    "全文（含图表）": "all",
}
DEFAULT_APPENDIX_TABLE_MIN = 500


def render(
    ir,
    rules,
    res,
    *,
    non_actionable=DEFAULT_NON_ACTIONABLE,
    external_blocks=DEFAULT_EXTERNAL_BLOCKS,
    detail_blocks=DEFAULT_DETAIL_BLOCKS,
    scope_filter=DEFAULT_SCOPE_FILTER,
    appendix_table_min=DEFAULT_APPENDIX_TABLE_MIN,
):
    j = rules.get("journal") or {}
    ver = rules.get("verification") or {}
    src = ir.get("source") or "未命名稿件"
    rows_html = "".join(
        f'<tr><td>{html.escape(n)}</td>'
        # 三态：有 / 缺 / 另附——「另附」不是缺件，用 muted 与真缺失区分开
        f'<td class="{"ok" if v == "有" else "miss" if v == "缺" else "muted"}">{v}</td>'
        f'<td>{"必备" if req else "可选"}</td></tr>'
        for n, v, req in res["rows"]
    )
    words_html = "".join(
        f'<tr><td>{html.escape(k)}</td><td class="num">{html.escape(v)}</td></tr>'
        for k, v in res["words"]
    )

    c = res["citation"]
    # 零条参考文献时 detect_citation_style 给 (None, 0)，必然走 else 分支：
    # ok 只在 style 非空时才可能为 True，故 (True, None) 不可达。
    cite_text = (
        "一致，无需转换"
        if c["ok"]
        else f"稿件为{'顺序编码制' if c['actual'] == 'numbered' else '作者年制'}，"
        f"目标刊要求{'顺序编码制' if c['want'] == 'numbered' else '作者年制'}——需要重新格式化"
    )
    # 文章编号、文献标识码由编辑部给定，作者补不了，不计入"还差几项"也不进待办；
    # 另附要件（Highlights）与补录要件（通讯作者）同样不是正文缺件，单列说明。
    missing = [
        n
        for t, lang, n, ok, req in res.get("rows_raw", [])
        if not ok
        and req
        and t not in non_actionable
        and t not in external_blocks
        and t not in detail_blocks
    ]
    publisher_missing = [
        n
        for t, lang, n, ok, req in res.get("rows_raw", [])
        if not ok and req and t in non_actionable
    ]
    external_missing = [
        n
        for t, lang, n, ok, req in res.get("rows_raw", [])
        if not ok and (t, lang) in (res.get("external") or set())
    ]
    detail_missing = [
        n
        for t, lang, n, ok, req in res.get("rows_raw", [])
        if not ok and (t, lang) in (res.get("detail") or set())
    ]
    external_note = ""
    if external_missing:
        external_note = (
            '<p class="meta">'
            + html.escape("、".join(external_missing))
            + " 按该刊要求另附文件提交，不写入稿件，也不算作正文缺件。</p>"
        )
    detail_note = ""
    if detail_missing:
        detail_note = (
            '<p class="meta">'
            + html.escape("、".join(detail_missing))
            + " 在网页补录页填写，不写入正文，也不算作正文缺件。</p>"
        )
    tl, al = res.get("total_limit"), res.get("abstract_limit")

    def limit_cell(info, unit=""):
        """把「实测值 / 允许范围」渲染成一格，并区分硬性超限与建议值超出。

        规则集里字数上限有两种写法：单向的 `value`，和 `min`/`max` 区间
        （如统计研究「300–500 字为宜」）。两种都要能显示，否则写区间的刊
        在报告里等于没有这条限制。
        """
        if not info:
            return '<span class="muted">该刊未声明</span>'
        lo, hi = info.get("lo"), info.get("hi") or info.get("value")
        actual = info["actual"]
        target = (
            f"{lo:,}–{hi:,}"
            if (lo and hi)
            else (f"{hi:,}" if hi else f"≥{lo:,}")
        )
        if hi and actual > hi:
            word = "超出" if info.get("strict") else "高于建议值"
            cls = "bad" if info.get("strict") else "warn"
            tail = f'<span class="pill {cls}">{word} {actual - hi:,}{unit}</span>'
        elif lo and actual < lo:
            tail = f'<span class="pill warn">低于下限 {lo - actual:,}{unit}</span>'
        elif hi:
            tail = f'<span class="pill good">余量 {hi - actual:,}{unit}</span>'
        else:
            tail = '<span class="pill good">在范围内</span>'
        return f"{actual:,} / {target}{unit} {tail}"

    metric_name = {
        "A": "字符数（不计空格）",
        "B": "中文字符 + 英文单词",
        "C": "字符数（计空格）",
    }.get((tl or {}).get("metric"), "待确认")

    # 「统计范围」一格必须如实写明本次统计用的范围：规则集声明了且认识，
    # 就原样照抄；没声明或写法未识别而回退全文的，必须注明回退——
    # 不能标签写「正文」、数字却是全文口径。
    # 没声明总字数上限（tl 为空）时 A/B/C 数字照常按实际口径统计，标注
    # 同样跟随计算，不再写与计算相反的默认文案。
    scope_cell = '<span class="muted">规则集未声明统计范围，按全文口径统计</span>'
    if tl:
        if tl.get("scope"):
            scope_cell = html.escape(tl["scope"])
            if tl.get("scope_note"):
                scope_cell += (
                    f'<span class="muted">（{html.escape(tl["scope_note"])}）</span>'
                )
        else:
            scope_cell = '<span class="muted">规则集未声明统计范围，按全文口径统计</span>'
    else:
        declared = res.get("words_scope_declared", "")
        if declared in scope_filter:
            scope_cell = html.escape(declared)
        elif declared:
            scope_cell = (
                html.escape(declared)
                + '<span class="muted">（写法未识别，按全文口径统计）</span>'
            )

    kw = res.get("keywords_limit") or {}
    if not kw:
        kw_cell = '<span class="muted">该刊未声明关键词数量</span>'
    elif not kw.get("found"):
        kw_cell = '<span class="muted">稿件未检出关键词</span>'
    else:
        lo_kw, hi_kw = kw.get("min"), kw.get("max")
        rng = (
            f"{lo_kw}–{hi_kw} 个"
            if lo_kw and hi_kw
            else f"{hi_kw} 个以内"
            if hi_kw
            else f"不少于 {lo_kw} 个"
        )
        bad = (hi_kw and kw["count"] > hi_kw) or (lo_kw and kw["count"] < lo_kw)
        kw_cell = f'{kw["count"]} 个 / {rng} ' + (
            '<span class="pill warn">不在范围内</span>'
            if bad
            else '<span class="pill good">在范围内</span>'
        )

    ti = res.get("title_limit") or {}
    if not ti:
        title_cell = '<span class="muted">该刊未声明标题字数</span>'
    elif not ti.get("found"):
        title_cell = '<span class="muted">未检出标题</span>'
    else:
        title_cell = f'{ti["actual"]} / {ti["max"]} 字 ' + (
            '<span class="pill warn">超出</span>'
            if ti["over"]
            else '<span class="pill good">在范围内</span>'
        )

    manual = []
    anon = res.get("anonymous") or {}
    if anon.get("required") and anon.get("count"):
        manual.append(
            f"该刊要求正文匿名：稿件前置区仍保留 {anon['count']} 处作者信息"
            f"（{'、'.join(anon['lines'])}），投稿前须删除或改用匿名稿——"
            f"这属于身份信息，不是格式错误，本工具不会代删"
        )
    if res["equations_text"]:
        manual.append(
            f"检出 {res['equations_text']} 处公式以纯文本或伪表格形式存在，"
            f"目标刊要求使用 Word 公式编辑器或 MathType，需作者自行重建"
        )
    if missing:
        manual.append("缺失必备项：" + "、".join(missing) + "，需作者补充，工具不会代写")
    if publisher_missing:
        manual.append(
            "、".join(publisher_missing)
            + " 由编辑部提供（编号、日期等）或按刊物体例给定，无须你处理"
        )
    if tl and tl["over"] > 0:
        manual.append(
            f"总字数比该刊{'上限' if tl.get('strict') else '建议值'}多 {tl['over']:,}，"
            f"如何缩减由作者决定——本工具不会为迁就字数删改任何内容"
        )
    if tl and tl.get("under"):
        manual.append(
            f"总字数比该刊下限少 {tl['under']:,}，如何补足由作者决定——"
            f"本工具不会替你生成任何内容"
        )
    if al and al.get("found") and al["over"] > 0:
        manual.append(
            f"摘要 {al['actual']} 字，{'上限' if al.get('strict') else '建议值'} {al['value']} 字，"
            f"超出 {al['over']} 字，需作者自行精简"
        )
    if al and al.get("found") and al.get("under"):
        manual.append(
            f"摘要 {al['actual']} 字，低于该刊下限 {al['lo']} 字，需作者补充内容"
        )
    kw = res.get("keywords_limit") or {}
    if kw.get("found"):
        if kw.get("max") and kw["count"] > kw["max"]:
            manual.append(
                f"关键词 {kw['count']} 个，超过该刊上限 {kw['max']} 个，删哪个由作者决定"
            )
        elif kw.get("min") and kw["count"] < kw["min"]:
            manual.append(
                f"关键词 {kw['count']} 个，少于该刊下限 {kw['min']} 个，补什么由作者决定"
            )
    ti = res.get("title_limit") or {}
    if ti.get("over"):
        manual.append(
            f"标题 {ti['actual']} 字，超过该刊 {ti['max']} 字的上限，如何精简由作者决定"
        )

    st_rows = res.get("statements") or []
    for s in st_rows:
        if s["required"] and not s["found"]:
            manual.append(
                f"该刊要求{s['label']}，稿件中未检出相关文字——"
                f"若该声明由投稿系统单独收集，可忽略此条"
            )
    data_warns = res.get("warnings") or []
    warn_html = ""
    if data_warns:
        warn_html = (
            '<section class="warn"><h2>数据提示（判定基于有缺口的输入）</h2><ul>'
            + "".join(f"<li>{html.escape(w)}</li>" for w in data_warns)
            + "</ul></section>"
        )
    anon_risks = res.get("anonymity_risks") or []
    anon_risk_html = ""
    if anon_risks:
        anon_risk_html = (
            '<section class="warn"><h2>正文匿名化泄露风险扫描（仅报告，不修改正文）</h2>'
            '<table><tr><td class="k">位置</td><td class="k">风险类型</td><td class="k">检出片段</td></tr>'
            + "".join(
                f'<tr><td class="num">第 {html.escape(str(r["idx"]))} 块</td>'
                f'<td><span class="pill warn">{html.escape(r["kind"])}</span></td>'
                f'<td>{html.escape(r["snippet"])}</td></tr>'
                for r in anon_risks
            )
            + '</table><p class="meta">以上片段可能向双盲审稿人暴露作者身份（基金号、致谢、第一人称自引、邮箱/主页或机构自称）。'
            "是否脱敏由作者在原稿中自行决定——本工具不改写正文文字。</p></section>"
        )
    st_html = ""
    if st_rows:
        st_html = (
            '<section><h2>该刊要求的声明</h2><table>'
            '<tr><td class="k">声明</td><td class="k">要求</td>'
            '<td class="k">稿件中</td><td class="k">说明</td></tr>'
            + "".join(
                f'<tr><td class="k">{html.escape(s["label"])}</td>'
                f'<td>{"必填" if s["required"] else "可选"}</td>'
                f'<td>{"已提到" if s["found"] else "<span class=muted>未检出</span>"}</td>'
                f'<td>{html.escape(s["note"] or "—")}</td></tr>'
                for s in st_rows
            )
            + '</table><p class="meta">「未检出」只表示正文里没有相关文字，'
            "不代表一定缺失——版权转让、伦理审查这类声明常由投稿系统单独收集，"
            "正文里本来就不会出现。</p></section>"
        )
    st_html = anon_risk_html + st_html

    # ---- 判决句：作者只想知道"能不能投" ----
    n_missing = len(missing)
    over_total = tl["over"] if tl else 0
    under_total = tl.get("under", 0) if tl else 0
    over_abs = al["over"] if (al and al.get("found")) else 0
    cite_bad = c["ok"] is False

    bits = [f"还差 {n_missing} 项必备要件" if n_missing else "必备要件齐全"]
    if tl:
        scope_label = tl.get("scope_label", "正文")
        if over_total > 0:
            bits.append(
                f"{scope_label}超{'上限' if tl.get('strict') else '建议值'} {over_total:,} 字"
            )
        elif under_total > 0:
            # 低于下限同样是字数不合规，不能说「在范围内」
            bits.append(f"{scope_label}低于下限 {under_total:,} 字")
        else:
            bits.append(f"{scope_label}字数在范围内")
    if al and al.get("found"):
        bits.append(f"摘要超 {over_abs} 字" if over_abs > 0 else "摘要字数合规")
    if cite_bad:
        bits.append("引用体系需重排")
    elif c["ok"]:
        bits.append("引用体系一致")
    if anon.get("required") and anon.get("count"):
        bits.append("正文未匿名")
    verdict = "；".join(bits) + "。"

    if n_missing:
        nxt = f"先补齐这 {n_missing} 项必备要件，其余版式现在就可以排。"
    elif over_total > 0 or over_abs > 0:
        nxt = "格式上已可排版；字数怎么缩减由你决定，工具不会代删。"
    elif under_total > 0:
        nxt = "格式上已可排版；字数低于该刊下限，补足什么由你决定，工具不会代写。"
    elif anon.get("required") and anon.get("count"):
        nxt = "版式已可排版；投稿前记得按该刊要求做匿名处理（本工具不改动身份信息）。"
    else:
        nxt = "格式与字数都不挡路，可以直接进入排版。"

    todos = [f"补齐{m}" for m in missing]
    if anon.get("required") and anon.get("count"):
        todos.append(f"删除前置区 {anon['count']} 处作者信息（该刊要求匿名）")
    if over_total > 0:
        todos.append(
            f"{(tl or {}).get('scope_label', '正文')}缩减 {over_total:,} 字（口径：{metric_name}）"
        )
    if under_total > 0:
        todos.append(
            f"{(tl or {}).get('scope_label', '正文')}补足 {under_total:,} 字"
            f"（口径：{metric_name}）"
        )
    if over_abs > 0:
        todos.append(f"摘要压缩 {over_abs} 字")
    if res["equations_text"]:
        todos.append(f"重建 {res['equations_text']} 处文本公式")
    if cite_bad:
        todos.append("按目标刊重排参考文献")
    todos_html = "".join(
        f'<label class="todo"><input type="checkbox" data-i="{i}"><span>{html.escape(t)}</span></label>'
        for i, t in enumerate(todos)
    )

    sec_total = sum(s["words"] for s in res["sections"]) or 1
    sec_rows = "".join(
        f'<tr><td>{html.escape(s["title"][:22])}</td><td class="num">{s["words"]:,}</td>'
        f'<td class="num">{s["words"] / sec_total:.0%}'
        f'<span class="bar"><i style="width:{max(2, round(s["words"] / sec_total * 100))}%"></i></span></td>'
        f'<td class="num">{s["tables"] or "—"}</td></tr>'
        for s in res["sections"]
    )

    # 可附录化候选：给的是「若移入附录，正文可减少多少字」的估算。措辞必须
    # 与改写建议区分开——这是定位信息，搬不搬、搬哪张由作者决定。
    appendix = res.get("appendix_candidates") or []
    threshold = res.get("appendix_threshold", appendix_table_min)
    if appendix:
        ap_rows = "".join(
            f'<tr><td>{html.escape(a["label"][:40])}</td>'
            f'<td class="num">{a["rows"]} × {a["cols"]}</td>'
            f'<td class="num">{a["A"]:,} / {a["B"]:,} / {a["C"]:,}</td></tr>'
            for a in appendix
        )
        tl = res.get("total_limit") or {}
        metric = tl.get("metric") or "B"
        saved = sum(a.get(metric, a["B"]) for a in appendix)
        over = tl.get("over") or 0
        if over > 0:
            left = over - saved
            gap = (
                f"全部移入后正文仍比上限多约 {left:,} 字"
                if left > 0
                else "全部移入后正文可回到上限以内"
            )
            gap += "（按表格文字估算，不含题注与表注）"
        else:
            gap = "当前正文未超上限；若需压缩篇幅，可优先考虑这些表"
        appendix_html = (
            f'<h2 style="margin-top:22px">可附录化候选（定位用，不是修改建议）</h2>'
            f"<table><thead><tr><th>表格</th><th>行 × 列</th><th>字数（A / B / C）</th></tr></thead>"
            f"{ap_rows}</table>"
            f'<p class="meta">门槛：{threshold:,} 字（B 口径，中文字符 + 英文单词）。'
            f"候选合计 {saved:,} 字（{metric} 口径）；{gap}。"
            f"把表移入附录会改变正文结构，是否移、移到哪由作者决定——"
            f"本工具不会搬动任何表，也不会为迁就字数删改内容。</p>"
        )
    elif res.get("tables"):
        appendix_html = (
            f'<h2 style="margin-top:22px">可附录化候选（定位用，不是修改建议）</h2>'
            f'<p class="meta">没有达到 {threshold:,} 字（B 口径）门槛的表格；'
            f"正文篇幅主要由文字段落构成，分节字数见上表。</p>"
        )
    else:
        appendix_html = ""

    kpi = f"""
<div class="kpi">
  <div class="{'hl-bad' if missing else 'hl-ok'}"><b>{len(missing)}</b><span>缺失必备项</span></div>
  <div><b>{limit_cell(tl) if tl else '—'}</b><span>{(tl or {}).get('scope_label', '正文')}口径字数 {('· ' + metric_name) if tl else ''}</span></div>
  <div><b>{limit_cell(al, ' 字') if al else '—'}</b><span>中文摘要字数</span></div>
  <div class="{'hl-bad' if c['ok'] is False else 'hl-ok'}"><b>{'需重排' if c['ok'] is False else '一致'}</b><span>引用体系</span></div>
</div>"""

    return f"""<!DOCTYPE html>
<html lang="zh-CN"><head><meta charset="utf-8">
<meta name="viewport" content="width=device-width,initial-scale=1">
<title>投稿体检 · {html.escape(src.replace('.docx', ''))} → {html.escape(j.get('name_zh') or j.get('name_en') or '未知期刊')}</title>
<style>{BASE}
td.ok{{color:var(--accent)}} td.miss{{color:var(--danger);font-weight:500}}
td.num{{font-variant-numeric:tabular-nums;white-space:nowrap}}
td.k{{color:var(--ink3);white-space:nowrap;width:150px}}
.kpi{{display:flex;margin:0 0 18px;background:var(--surface);border:1px solid var(--line);
border-radius:14px;overflow:hidden}}
.kpi>div{{flex:1;padding:14px 18px;border-left:1px solid var(--line2);min-width:0}}
.kpi>div:first-child{{border-left:none}}
.kpi b{{display:block;font-size:14px;font-weight:600;color:var(--ink);line-height:1.6;
font-variant-numeric:tabular-nums}}
.kpi span{{display:block;font-size:11.5px;color:var(--ink3);margin-top:2px}}
.kpi .hl-bad b{{color:var(--danger)}} .kpi .hl-ok b{{color:var(--accent)}}
.pill{{display:inline-block;font-size:11px;padding:1px 8px;border-radius:999px;
margin-left:5px;vertical-align:1px}}
.pill.bad{{background:var(--danger-bg);color:var(--danger)}}
.pill.warn{{background:var(--gold-bg);color:var(--gold)}}
.pill.good{{background:var(--accent-soft);color:var(--accent)}}
.muted{{color:var(--ink3)}}
.verdict{{background:var(--surface);border:1px solid var(--line);border-left:4px solid var(--accent);
border-radius:12px;padding:16px 20px;margin:0 0 14px}}
.verdict .v{{font-size:15px;font-weight:600;margin:0 0 6px;line-height:1.7}}
.verdict .vn{{font-size:12.5px;color:var(--ink2);margin:0;line-height:1.8}}
.todos-wrap{{background:var(--surface);border:1px solid var(--line);border-radius:12px;
padding:14px 20px;margin:0 0 18px}}
.todos-wrap h2{{margin:0 0 10px;border:none;padding:0;font-size:12px;color:var(--ink3);
font-weight:500;letter-spacing:.4px}}
.todos-wrap .empty{{font-size:12.5px;color:var(--accent);margin:0}}
.todo{{display:flex;align-items:flex-start;gap:9px;font-size:13px;padding:5px 0;cursor:pointer;
line-height:1.6}}
.todo input{{margin:3px 0 0;width:14px;height:14px;accent-color:var(--accent);flex:none}}
.todo input:checked+span{{text-decoration:line-through;color:var(--ink3)}}
ul{{margin:0;padding-left:19px;font-size:13.5px;color:var(--ink);line-height:1.85}}
.chips{{display:flex;flex-wrap:wrap;gap:6px;margin:0 0 14px}}
.chip{{font-size:12px;padding:3px 10px;border-radius:999px;background:var(--soft);
border:1px solid var(--line);color:var(--ink2)}}
.chip.miss{{background:var(--danger-bg);border-color:#efcfc7;color:var(--danger)}}
.bar{{display:inline-block;width:72px;height:6px;margin-left:8px;border-radius:999px;
background:var(--line2);vertical-align:1px;overflow:hidden}}
.bar i{{display:block;height:100%;border-radius:999px;background:var(--accent);opacity:.55}}
@media(max-width:680px){{
  .kpi{{flex-wrap:wrap}}.kpi>div{{flex:1 1 48%;border-left:none;border-top:1px solid var(--line2)}}
  .kpi>div:nth-child(-n+2){{border-top:none}}
  td.k{{width:auto}}
}}
</style></head><body><div class="wrap">
<header>
  <h1>{html.escape(src.replace('.docx', ''))}</h1>
  <p class="sub">目标期刊：<strong>{html.escape(j.get('name_zh') or j.get('name_en') or '未知期刊')}</strong>
  · 依据 {html.escape(ver.get('source_title') or ver.get('source_url') or '（未记录出处）')}</p>
</header>
<div class="verdict">
  <p class="v">{verdict}</p>
  <p class="vn">{nxt}</p>
</div>
<div class="todos-wrap no-print">
  <h2>投稿前待办（可勾选，只存在你自己的浏览器里）</h2>
  {f'<div class="todos">{todos_html}</div>' if todos else '<p class="empty">没有需要作者处理的事项。</p>'}
</div>
{kpi}

<section><h2>结构对照</h2>
<div class="chips">{''.join(f'<span class="chip miss">{html.escape(n)} · 缺</span>' for n, v, req in res["rows"] if v == "缺") or '<span class="chip">结构齐全，该刊要求的组成部分均已具备</span>'}</div>
<table>
<tr><th>期刊要求的组成部分</th><th>稿件现状</th><th>要求级别</th></tr>
{rows_html}
</table>{external_note}{detail_note}</section>

<section><h2>字数（三种口径同时给出，仅统计不修改）</h2><table>
{words_html}
<tr><td class="k">本刊采用口径</td><td>{metric_name}{'（见规则集 limits.total.metric）' if tl else '（规则集未声明，待确认）'}</td></tr>
<tr><td class="k">统计范围</td><td>{scope_cell}</td></tr>
<tr><td class="k">摘要</td><td>{limit_cell(al, ' 字') if al else '<span class="muted">该刊未声明摘要字数</span>'}</td></tr>
<tr><td class="k">关键词</td><td>{kw_cell}</td></tr>
<tr><td class="k">标题字数</td><td>{title_cell}</td></tr>
</table>
{f'''<h2 style="margin-top:22px">分节字数（定位用，不是修改建议）</h2><table>
<thead><tr><th>章节</th><th>字数</th><th>占比</th><th>表</th></tr></thead>
{sec_rows}</table>''' if res["sections"] else ''}
{appendix_html}
</section>

<section><h2>引用体系</h2><table>
<tr><td class="k">稿件现状</td><td>{html.escape(str(c['n']))} 条参考文献，
{'顺序编码制' if c['actual'] == 'numbered' else '作者年制' if c['actual'] else '未检出'}</td></tr>
<tr><td class="k">目标期刊要求</td><td>{'顺序编码制' if c['want'] == 'numbered' else '作者年制'}</td></tr>
<tr><td class="k">结论</td><td>{html.escape(cite_text)}
<span class="tag {'good' if c['ok'] else 'bad'}">{'无需处理' if c['ok'] else '需重排'}</span></td></tr>
</table></section>

{st_html}

{warn_html}

<section><h2>图表</h2><table>
<tr><td class="k">表格</td><td>{res['tables']} 个（含伪表格形式的公式 {res['equations_text']} 处已剔除）</td></tr>
<tr><td class="k">插图</td><td>{res['figures']} 个</td></tr>
<tr><td class="k">公式对象</td><td>{res['equations_omml']} 个（OMML 原生公式）</td></tr>
</table></section>

<section class="warn"><h2>需要作者处理，工具不代做</h2>
<ul>{''.join(f'<li>{html.escape(m)}</li>' for m in manual) or '<li>无</li>'}</ul>
</section>

<footer>
  本报告只读取结构，未修改稿件任何字符<br>
  字数与结构结论仅作提示，是否调整由作者决定
</footer>
<script>
/* 待办勾选只写 localStorage，报告本身是静态文件，不会回传任何数据 */
(function(){{
  const key='triage-todo:'+document.title;
  const boxes=[...document.querySelectorAll('.todo input')];
  let saved={{}};
  try{{saved=JSON.parse(localStorage.getItem(key)||'{{}}')}}catch(e){{}}
  boxes.forEach(b=>{{
    b.checked=!!saved[b.dataset.i];
    b.addEventListener('change',()=>{{
      saved[b.dataset.i]=b.checked;
      try{{localStorage.setItem(key,JSON.stringify(saved))}}catch(e){{}}
    }});
  }});
}})();
</script>
</div></body></html>"""
