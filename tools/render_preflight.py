"""输入稿版式体检报告 HTML 渲染器（将 preflight.analyze 的结果渲染为 preflight.html）。

从 tools/preflight.py 拆出，与 render_audit.py / render_spec.py /
render_compliance.py 保持一致的「检查引擎 + HTML 渲染器」职责分层。
"""

from __future__ import annotations

import html

from report_theme import BASE

FIX_AUTO = "auto"
FIX_MANUAL = "manual"
FIX_OK = "ok"
FIX_INHERITED = "inherited"


def fix_label(fix):
    return {
        FIX_AUTO: "自动修正",
        FIX_MANUAL: "需你处理",
        FIX_OK: "已合规",
        FIX_INHERITED: "随样式",
    }.get(fix, fix)


def idx_label(idx):
    if idx == -1:
        return "页面"
    if idx == -2:
        return "脚注"
    return str(idx)


def render_html(result):
    """把体检结果渲染成静态 HTML；样式与另两份报告共用 report_theme.BASE。"""
    st = result["stats"]
    cov = result["coverage"]
    auto = [it for it in result["items"] if it["fix"] == FIX_AUTO]
    manual = [it for it in result["items"] if it["fix"] == FIX_MANUAL]

    def rows(items):
        return "".join(
            f'<tr><td class="pos">{html.escape(idx_label(it["idx"]))}'
            f'<span class="blk">{html.escape(it.get("block", ""))}</span></td>'
            f'<td>{html.escape(it["property"])}</td>'
            f'<td class="exp">{html.escape(str(it["expected"]))}</td>'
            f'<td class="act">{html.escape(str(it["actual"]))}</td>'
            f'<td class="note">{html.escape(it.get("note", ""))}'
            f'<code class="ref">{html.escape(it.get("rule", ""))}</code></td></tr>'
            for it in items
        )

    dev_html = ""
    if auto:
        dev_html += (
            "<section><h2>自动修正（排版时会按本刊要求改动）</h2>"
            '<div class="table-wrap"><table><tr><th>位置</th><th>属性</th><th>本刊要求</th>'
            "<th>输入稿现状</th><th>说明</th></tr>"
            + rows(auto)
            + "</table></div></section>"
        )
    if manual:
        dev_html += (
            '<section class="warn"><h2>需你处理（本工具不修）</h2>'
            '<p class="meta">这些项渲染器没有对应分支，或规则集声明了但'
            "渲染器不消费。排版不会替你改，请按「本刊要求」手工核对。</p>"
            '<div class="table-wrap"><table><tr><th>位置</th><th>属性</th><th>本刊要求</th>'
            "<th>输入稿现状</th><th>说明</th></tr>"
            + rows(manual)
            + "</table></div></section>"
        )
    if not (auto or manual):
        dev_html = (
            '<section><h2>偏差</h2><p class="empty">'
            "没有发现需要修正的显式版式偏差。</p></section>"
        )

    nh_html = ""
    if result["not_handled"]:
        nh_html = (
            "<section><h2>本工具不处理的项（不写成「已检查」）</h2>"
            '<div class="glist">'
            + "".join(
                f'<div class="grow"><span class="gname">{html.escape(x["property"])}</span>'
                f'<span class="gnote">{html.escape(x["note"])}</span>'
                f'<code class="ref">{html.escape(x["rule"])}</code></div>'
                for x in result["not_handled"]
            )
            + "</div></section>"
        )

    uc_html = ""
    if result["unchecked"]:
        uc_html = (
            "<section><h2>未检查（说明原因，不假装看过）</h2>"
            '<div class="table-wrap"><table><tr><th>位置</th><th>块</th><th>原因</th></tr>'
            + "".join(
                f'<tr><td class="pos">{html.escape(idx_label(u.get("idx")))}</td>'
                f'<td>{html.escape(u.get("block", ""))}</td>'
                f'<td class="note">{html.escape(u.get("reason", ""))}</td></tr>'
                for u in result["unchecked"]
            )
            + "</table></div></section>"
        )

    # 合规/随样式按属性汇总，让用户看得出「哪些项真的核对过」
    agg = {}
    for it in result["items"]:
        if it["fix"] in (FIX_OK, FIX_INHERITED):
            key = (it["section"], it["property"], fix_label(it["fix"]))
            agg[key] = agg.get(key, 0) + it.get("count", 1)
    agg_html = "".join(
        f'<tr><td>{html.escape(sec)}</td><td>{html.escape(prop)}</td>'
        f'<td>{html.escape(label)}</td><td class="num">{n}</td></tr>'
        for (sec, prop, label), n in sorted(agg.items())
    )

    verdict = (
        "输入稿没有需要自动修正的显式偏差。"
        if not auto
        else f"有 {len(auto)} 项会在排版时自动修正。"
    )
    if manual:
        verdict += f"另有 {len(manual)} 项本工具不修，需手工核对。"

    return f"""<!DOCTYPE html><html lang="zh-CN"><head><meta charset="utf-8">
<meta name="viewport" content="width=device-width,initial-scale=1">
<title>版式体检 · {html.escape(result['source'])} → {html.escape(result['journal'])}</title>
<style>{BASE}
.kpi{{display:flex;margin:0 0 20px;background:var(--surface);border:1px solid var(--line);
border-radius:14px;overflow:hidden}}
.kpi>div{{flex:1;padding:15px 18px;border-left:1px solid var(--line2);min-width:0}}
.kpi>div:first-child{{border-left:none}}
.kpi b{{display:block;font-size:22px;font-weight:600;color:var(--dark);line-height:1.3;
font-variant-numeric:tabular-nums;letter-spacing:.5px}}
.kpi span{{display:block;font-size:12px;color:var(--ink3);margin-top:3px}}
.kpi .hl-auto b{{color:var(--accent)}} .kpi .hl-manual b{{color:var(--gold)}}
.kpi .hl-unchecked b{{color:var(--ink3)}}
.cov{{margin:9px 0 0;font-size:12.5px;color:var(--ink3);line-height:1.7}}
.meta{{color:var(--ink2);font-size:12.5px;margin:0 0 10px;line-height:1.8}}
.pos{{color:var(--ink3);font-variant-numeric:tabular-nums;white-space:nowrap;width:88px;
font-size:12.5px}}
.pos .blk{{display:block;font-size:10.5px;color:#8b9a94;margin-top:1px}}
.exp{{color:var(--accent);font-size:12.5px}}
.act{{color:var(--danger);font-size:12.5px}}
.note{{color:var(--ink2);font-size:12.5px;line-height:1.75}}
.ref{{display:block;margin-top:3px;font-size:11px;color:var(--ink3);letter-spacing:.2px}}
.num{{font-variant-numeric:tabular-nums;white-space:nowrap}}
.empty{{color:var(--ink3);font-size:13px;padding:4px 0}}
.glist{{font-size:13px}}
.grow{{padding:8px 0;border-top:1px solid var(--line2);line-height:1.75}}
.grow:first-child{{border-top:none}}
.gname{{font-weight:500;margin-right:9px}}
.gnote{{color:var(--ink2);font-size:12.5px}}
@media(max-width:680px){{
  body{{padding:18px 12px 44px}}
  section{{padding:16px 14px}}
  .kpi{{flex-wrap:wrap}}.kpi>div{{flex:1 1 48%;border-left:none;border-top:1px solid var(--line2)}}
  .kpi>div:nth-child(-n+2){{border-top:none}}
}}
.table-wrap{{overflow-x:auto;-webkit-overflow-scrolling:touch;max-width:100%}}
</style></head><body><div class="wrap">
<header>
  <h1>版式体检 · {html.escape(result['source'].replace('.docx', ''))}</h1>
  <p class="sub">目标期刊：<strong>{html.escape(result['journal'])}</strong>
  · 只读检查，未修改稿件任何字节</p>
  <p class="meta">{html.escape(cov['text'])}</p>
</header>
<div class="kpi">
  <div class="hl-auto"><b>{st[FIX_AUTO]}</b><span>自动修正（项）</span></div>
  <div class="hl-manual"><b>{st[FIX_MANUAL]}</b><span>需你处理（项）</span></div>
  <div><b>{st[FIX_OK]}</b><span>已合规（项）</span></div>
  <div class="hl-unchecked"><b>{st['unchecked']}</b><span>未检查（块）</span></div>
</div>
<p class="cov">{html.escape(verdict)}　随样式（未显式设置、无法凭直接格式断言）{st[FIX_INHERITED]} 项。</p>
{dev_html}
{nh_html}
{uc_html}
<section><h2>已核对且合规 / 随样式的项</h2>
<div class="table-wrap"><table><tr><th>分区</th><th>属性</th><th>结论</th><th>数量</th></tr>
{agg_html or '<tr><td colspan="4" class="empty">没有可汇总的项</td></tr>'}
</table></div></section>
<footer>
  本报告只读取版式，不修改稿件；偏差判定只针对「显式设置且与本刊要求不符」的项<br>
  未显式设置的字体字号记为「随样式」，排版时渲染器仍会按本刊要求显式写入
</footer>
</div></body></html>"""
