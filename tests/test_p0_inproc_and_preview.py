"""P0 底座升级单测：进程内引擎调度、Word/WPS COM 视觉预览回退、shell:ready 幂等绑定。"""

from __future__ import annotations

import json
import sys
import types
from pathlib import Path

import pytest
from docx import Document

ROOT = Path(__file__).resolve().parent.parent
if str(ROOT) not in sys.path:
    sys.path.insert(0, str(ROOT))
if str(ROOT / "tools") not in sys.path:
    sys.path.insert(0, str(ROOT / "tools"))

import app as app_mod  # noqa: E402
import inproc_runner  # noqa: E402
import visual_preview  # noqa: E402


def _make_sample_docx(path: Path) -> Path:
    doc = Document()
    doc.add_paragraph("数字化转型与企业创新效率研究")
    doc.add_paragraph("张三")
    doc.add_paragraph("摘要：本文基于上市公司数据检验数字化转型对创新效率的影响。")
    doc.add_paragraph("关键词：数字化转型；企业创新；全要素生产率")
    doc.add_paragraph("一、引言")
    doc.add_paragraph("近年来数字经济快速发展，深刻改变了企业的研发组织模式与资源配置效率。")
    doc.save(str(path))
    return path


def test_inproc_runner_can_run_and_force_subprocess_env(monkeypatch):
    assert inproc_runner.can_run(["tools/parse_docx.py", "a.docx"]) is True
    assert inproc_runner.can_run(["tools/render_from_ir.py", "a.ir.json"]) is True
    assert inproc_runner.can_run(["tools/build_portable.py"]) is False
    assert inproc_runner.can_run(["other/parse_docx.py"]) is False

    monkeypatch.setenv("PAPER_FORCE_SUBPROCESS", "1")
    assert inproc_runner.can_run(["tools/parse_docx.py", "a.docx"]) is False


def test_inproc_runner_parses_real_docx_without_subprocess(tmp_path):
    src = _make_sample_docx(tmp_path / "m.docx")
    out_ir = tmp_path / "m.ir.json"
    old_argv = list(sys.argv)

    rc, stdout, stderr = inproc_runner.run_inproc(["tools/parse_docx.py", src, "-o", out_ir])

    assert rc == 0, stderr
    assert out_ir.is_file()
    assert list(sys.argv) == old_argv
    ir = json.loads(out_ir.read_text(encoding="utf-8"))
    assert len(ir.get("blocks") or []) >= 4
    assert "m.docx" in stdout


def test_inproc_runner_captures_nonzero_exit_and_restores_argv(tmp_path):
    old_argv = list(sys.argv)
    rc, _stdout, stderr = inproc_runner.run_inproc(
        ["tools/parse_docx.py", tmp_path / "missing.docx", "-o", tmp_path / "x.ir.json"]
    )
    assert rc != 0
    assert stderr.strip() != ""
    assert list(sys.argv) == old_argv


def test_app_run_uses_inproc_by_default_and_respects_subprocess_monkeypatch(tmp_path, monkeypatch):
    src = _make_sample_docx(tmp_path / "m.docx")
    out_ir = tmp_path / "m.ir.json"
    monkeypatch.delenv("PAPER_FORCE_SUBPROCESS", raising=False)

    # 默认走进程内调度（通过 app.run 端到端产出 IR）
    stdout = app_mod.run(["tools/parse_docx.py", src, "-o", out_ir])
    assert out_ir.is_file()
    assert "m.docx" in stdout

    # 若测试 monkeypatch 了 app.subprocess.run，自动回退以兼容超时/异常模拟测试
    called = []

    def fake_subproc(cmd, **kw):
        called.append(cmd)
        return types.SimpleNamespace(returncode=0, stdout="subproc-ok", stderr="")

    monkeypatch.setattr(app_mod.subprocess, "run", fake_subproc)
    assert app_mod.run(["tools/parse_docx.py", src, "-o", out_ir]) == "subproc-ok"
    assert len(called) == 1


def test_visual_preview_falls_back_to_word_com_when_soffice_missing(tmp_path, monkeypatch):
    docx_path = _make_sample_docx(tmp_path / "out.docx")
    out_dir = tmp_path / "out"
    out_dir.mkdir()

    monkeypatch.setattr(visual_preview, "_find_soffice", lambda: None)

    def fake_com(src, pdf_path, timeout=45):
        pdf_path.write_bytes(b"%PDF-1.4\n%%EOF\n")
        return True, "Microsoft Word"

    def fake_render(pdf_path, dest_dir, max_pages=2, prefix="preview_p"):
        (dest_dir / f"{prefix}1.png").write_bytes(b"\x89PNG\r\n\x1a\n")
        return [f"{prefix}1.png"]

    monkeypatch.setattr(visual_preview, "_com_docx_to_pdf", fake_com)
    monkeypatch.setattr(visual_preview, "_render_pdf_pages", fake_render)

    ok, names, msg = visual_preview.render_preview(docx_path, out_dir, max_pages=2)
    assert ok is True
    assert names == ["preview_p1.png"]
    assert "Microsoft Word" in msg


def test_history_shell_ready_is_idempotent_without_duplicate_timeouts():
    base_html = (ROOT / "templates" / "base.html").read_text(encoding="utf-8")
    hist_html = (ROOT / "templates" / "history.html").read_text(encoding="utf-8")
    assert "shell:ready" in base_html
    assert "window.__shellReady = true" in base_html
    assert "shell:ready" in hist_html
    assert "dirBound" in hist_html
    assert "setTimeout(revealDesktopDir" not in hist_html
