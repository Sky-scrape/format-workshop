"""可选本机排版视觉抽检：把原稿与已交付成品的 .docx 前两页在本机转成 PNG 缩略图。

纯本地执行，不上传任何文件：优先尝试本机 LibreOffice（soffice），若未安装则在
Windows 上自动回退至本机 Microsoft Word / WPS COM（tools/docx2pdf.ps1）导出
临时 PDF，再用 pypdfium2 或 PyMuPDF (fitz) 渲染前两页为 PNG。任一依赖缺失时
平滑降级并返回可读提示，绝不影响主排版流程。
"""

from __future__ import annotations

import hashlib
import json
import os
import shutil
import subprocess
import tempfile
import threading
import uuid
from pathlib import Path

from word_com import SOFFICE

DOCX2PDF_PS1 = Path(__file__).resolve().parent / "docx2pdf.ps1"
_CACHE_FILE = ".preview_cache.json"


def _file_sha256(path: Path) -> str:
    h = hashlib.sha256()
    with path.open("rb") as f:
        for chunk in iter(lambda: f.read(65536), b""):
            h.update(chunk)
    return h.hexdigest()


def _load_cache(out_dir: Path) -> dict:
    p = out_dir / _CACHE_FILE
    if not p.is_file():
        return {}
    try:
        data = json.loads(p.read_text(encoding="utf-8"))
        return data if isinstance(data, dict) else {}
    except (OSError, ValueError):
        return {}


def _save_cache(out_dir: Path, cache: dict) -> None:
    p = out_dir / _CACHE_FILE
    tmp = out_dir / f"{_CACHE_FILE}.{os.getpid()}.{threading.get_ident()}.{uuid.uuid4().hex}.tmp"
    try:
        tmp.write_text(json.dumps(cache, ensure_ascii=False), encoding="utf-8")
        os.replace(tmp, p)
    except OSError:
        try:
            tmp.unlink(missing_ok=True)
        except OSError:
            pass


def _cache_hit(out_dir: Path, docx_path: Path, max_pages: int, prefix: str):
    if not docx_path.is_file():
        return None
    try:
        digest = _file_sha256(docx_path)
    except OSError:
        return None
    entry = _load_cache(out_dir).get(prefix)
    if not isinstance(entry, dict):
        return None
    if entry.get("sha256") != digest or entry.get("max_pages") != max_pages:
        return None
    images = entry.get("images")
    if not isinstance(images, list) or not images:
        return None
    for name in images:
        if not isinstance(name, str) or not name or Path(name).name != name or name in (".", ".."):
            return None
        img_p = out_dir / name
        if not img_p.is_file() or img_p.stat().st_size <= 0:
            return None
    return list(images), str(entry.get("message") or f"已命中缓存（前 {len(images)} 页）。")


def _cache_store(out_dir: Path, docx_path: Path, max_pages: int, prefix: str, images: list[str], message: str) -> None:
    try:
        digest = _file_sha256(docx_path)
    except OSError:
        return
    cache = _load_cache(out_dir)
    cache[prefix] = {
        "sha256": digest,
        "max_pages": max_pages,
        "images": list(images),
        "message": message,
    }
    _save_cache(out_dir, cache)


def _find_soffice():
    for cand in SOFFICE:
        p = shutil.which(cand) or (cand if Path(cand).is_file() else None)
        if p:
            return str(p)
    return None


def _soffice_convert_batch(
    soffice: str,
    docx_files: list[Path],
    out_dir: Path,
    max_pages: int | None = None,
    timeout: int = 45,
) -> bool:
    """单次启动 LibreOffice 批量转 PDF；优先限制 PageRange，失败时自动回退整本转换。"""
    if not docx_files:
        return False
    expected = [out_dir / (p.stem + ".pdf") for p in docx_files]
    filters = []
    if max_pages and max_pages > 0:
        cfg = json.dumps({"PageRange": {"type": "string", "value": f"1-{max_pages}"}}, separators=(",", ":"))
        filters.append(f"pdf:writer_pdf_Export:{cfg}")
    filters.append("pdf")
    for fmt in filters:
        try:
            r = subprocess.run(
                [soffice, "--headless", "--convert-to", fmt, "--outdir", str(out_dir), *[str(p) for p in docx_files]],
                check=False,
                capture_output=True,
                text=True,
                timeout=timeout,
            )
            if r.returncode == 0 and all(ep.is_file() for ep in expected):
                return True
        except Exception:
            continue
    return all(ep.is_file() for ep in expected)


def _com_docx_to_pdf_batch(
    pairs: list[tuple[Path, Path]],
    *,
    max_pages: int | None = None,
    timeout: int = 45,
) -> tuple[bool, str]:
    """单次启动 Word / WPS COM 实例批量将多份 .docx 导出为 PDF（优先仅导前 N 页）。"""
    if os.name != "nt" or not DOCX2PDF_PS1.is_file() or not pairs:
        return False, ""
    batch_in = "|".join(str(src.resolve()) for src, _ in pairs)
    batch_out = "|".join(str(dst.resolve()) for _, dst in pairs)
    for prog_id, label in (
        ("Word.Application", "Microsoft Word"),
        ("KWPS.Application", "WPS 文字"),
    ):
        cmd = [
            "powershell", "-NoProfile", "-NonInteractive",
            "-ExecutionPolicy", "Bypass", "-File", str(DOCX2PDF_PS1),
            "-BatchIn", batch_in,
            "-BatchOut", batch_out,
            "-ProgId", prog_id,
        ]
        if max_pages and max_pages > 0:
            cmd += ["-From", "1", "-To", str(max_pages)]
        try:
            r = subprocess.run(
                cmd,
                check=False,
                capture_output=True,
                text=True,
                encoding="utf-8",
                errors="replace",
                timeout=timeout,
            )
        except (OSError, subprocess.TimeoutExpired):
            continue
        if r.returncode == 0 and all(dst.is_file() for _, dst in pairs):
            return True, label
    return False, ""


def _com_docx_to_pdf(
    docx_path: Path,
    pdf_path: Path,
    timeout: int = 45,
    max_pages: int | None = None,
) -> tuple[bool, str]:
    """在 Windows 上依次尝试 Microsoft Word / WPS COM 将 .docx 导出为 PDF。"""
    if os.name != "nt" or not DOCX2PDF_PS1.is_file():
        return False, ""
    for prog_id, label in (
        ("Word.Application", "Microsoft Word"),
        ("KWPS.Application", "WPS 文字"),
    ):
        cmd = [
            "powershell", "-NoProfile", "-NonInteractive",
            "-ExecutionPolicy", "Bypass", "-File", str(DOCX2PDF_PS1),
            "-In", str(docx_path.resolve()),
            "-Out", str(pdf_path.resolve()),
            "-ProgId", prog_id,
        ]
        if max_pages and max_pages > 0:
            cmd += ["-From", "1", "-To", str(max_pages)]
        try:
            r = subprocess.run(
                cmd,
                check=False,
                capture_output=True,
                text=True,
                encoding="utf-8",
                errors="replace",
                timeout=timeout,
            )
        except (OSError, subprocess.TimeoutExpired):
            continue
        if r.returncode == 0 and pdf_path.is_file():
            return True, label
    return False, ""


def _render_pdf_pages(
    pdf_path: Path,
    out_dir: Path,
    max_pages: int = 2,
    prefix: str = "preview_p",
) -> list[str]:
    names = []
    try:
        import pypdfium2 as pdfium

        pdf = pdfium.PdfDocument(str(pdf_path))
        try:
            n = min(len(pdf), max_pages)
            for i in range(n):
                page = pdf[i]
                bmp = page.render(scale=1.5)
                img = bmp.to_pil()
                fname = f"{prefix}{i + 1}.png"
                img.save(out_dir / fname, format="PNG")
                names.append(fname)
        finally:
            pdf.close()
        return names
    except Exception:
        pass

    try:
        import fitz  # PyMuPDF

        doc = fitz.open(str(pdf_path))
        try:
            n = min(len(doc), max_pages)
            for i in range(n):
                pix = doc[i].get_pixmap(dpi=130)
                fname = f"{prefix}{i + 1}.png"
                pix.save(str(out_dir / fname))
                names.append(fname)
        finally:
            doc.close()
        return names
    except Exception:
        return []


def render_preview(
    docx_path: Path,
    out_dir: Path,
    max_pages: int = 2,
    prefix: str = "preview_p",
) -> tuple[bool, list[str], str]:
    """返回 (ok, [文件名列表], 提示信息)。"""
    docx_path = Path(docx_path)
    out_dir = Path(out_dir)
    if not docx_path.is_file():
        return False, [], "找不到已排版的成品文件。"

    hit = _cache_hit(out_dir, docx_path, max_pages, prefix)
    if hit is not None:
        return True, hit[0], hit[1]

    with tempfile.TemporaryDirectory() as td:
        td_path = Path(td)
        pdf_file = td_path / (docx_path.stem + ".pdf")
        engine_label = ""

        soffice = _find_soffice()
        if soffice and _soffice_convert_batch(soffice, [docx_path], td_path, max_pages=max_pages):
            engine_label = "LibreOffice"

        if not pdf_file.is_file():
            if _com_docx_to_pdf is _ORIG_COM_SINGLE:
                ok_com, com_label = _com_docx_to_pdf(docx_path, pdf_file, max_pages=max_pages)
            else:
                ok_com, com_label = _com_docx_to_pdf(docx_path, pdf_file)
            if ok_com and pdf_file.is_file():
                engine_label = com_label

        if not pdf_file.is_file():
            return (
                False,
                [],
                "本机未检测到可用的 Word / WPS 或 LibreOffice（soffice）预览引擎，无法自动生成排版截图。可直接下载成品后在 Word / WPS 中核对版式。",
            )

        if prefix == "preview_p":
            names = _render_pdf_pages(pdf_file, out_dir, max_pages=max_pages)
        else:
            names = _render_pdf_pages(pdf_file, out_dir, max_pages=max_pages, prefix=prefix)
        if not names:
            return (
                False,
                [],
                "缺少本地 PDF 渲染组件（pypdfium2 / PyMuPDF），无法生成 PNG 预览图。可直接下载成品在 Word / WPS 中核对。",
            )
        via = f"（经本机 {engine_label} 渲染）" if engine_label else ""
        msg = f"已生成前 {len(names)} 页本机排版抽检预览{via}。"
        _cache_store(out_dir, docx_path, max_pages, prefix, names, msg)
        return True, names, msg


_ORIG_COM_SINGLE = _com_docx_to_pdf
_ORIG_RENDER_PREVIEW = render_preview


def render_compare_preview(
    orig_docx: Path | None,
    out_docx: Path,
    out_dir: Path,
    max_pages: int = 2,
) -> dict:
    """同时生成成品与原稿前 N 页缩略图，供结果页并排视觉 Diff 对照（单次引擎启动 + 内容哈希缓存）。"""
    out_docx = Path(out_docx)
    out_dir = Path(out_dir)
    orig_path = Path(orig_docx) if orig_docx else None

    # 若测试替换了 render_preview，或仅需单份文件，走标准单文件入口以保持兼容。
    if render_preview is not _ORIG_RENDER_PREVIEW or not orig_path or not orig_path.is_file():
        ok, images, msg = render_preview(out_docx, out_dir, max_pages=max_pages, prefix="preview_p")
        orig_images: list[str] = []
        if ok and orig_path and orig_path.is_file():
            ok_orig, orig_names, _ = render_preview(
                orig_path, out_dir, max_pages=max_pages, prefix="orig_p"
            )
            if ok_orig:
                orig_images = orig_names
        return {"ok": ok, "images": images, "orig_images": orig_images, "message": msg}

    out_hit = _cache_hit(out_dir, out_docx, max_pages, "preview_p")
    orig_hit = _cache_hit(out_dir, orig_path, max_pages, "orig_p")
    if out_hit is not None and orig_hit is not None:
        return {"ok": True, "images": out_hit[0], "orig_images": orig_hit[0], "message": out_hit[1]}
    if out_hit is not None and orig_hit is None:
        ok_orig, orig_names, _ = render_preview(orig_path, out_dir, max_pages=max_pages, prefix="orig_p")
        return {"ok": True, "images": out_hit[0], "orig_images": orig_names if ok_orig else [], "message": out_hit[1]}
    if orig_hit is not None and out_hit is None:
        ok, images, msg = render_preview(out_docx, out_dir, max_pages=max_pages, prefix="preview_p")
        return {"ok": ok, "images": images, "orig_images": orig_hit[0] if ok else [], "message": msg}

    if not out_docx.is_file():
        return {"ok": False, "images": [], "orig_images": [], "message": "找不到已排版的成品文件。"}

    with tempfile.TemporaryDirectory() as td:
        td_path = Path(td)
        # 统一改为不同暂存名，避免原稿与成品同 stem 时批量输出互相覆盖。
        stage_out = td_path / "out_preview.docx"
        stage_orig = td_path / "orig_preview.docx"
        shutil.copy2(out_docx, stage_out)
        shutil.copy2(orig_path, stage_orig)
        pdf_out = td_path / "out_preview.pdf"
        pdf_orig = td_path / "orig_preview.pdf"
        engine_label = ""

        soffice = _find_soffice()
        if soffice and _soffice_convert_batch(soffice, [stage_out, stage_orig], td_path, max_pages=max_pages):
            engine_label = "LibreOffice"

        if not pdf_out.is_file() or not pdf_orig.is_file():
            pairs = []
            if not pdf_out.is_file():
                pairs.append((stage_out, pdf_out))
            if not pdf_orig.is_file():
                pairs.append((stage_orig, pdf_orig))
            ok_com, com_label = _com_docx_to_pdf_batch(pairs, max_pages=max_pages)
            if ok_com and not engine_label:
                engine_label = com_label

        if not pdf_out.is_file():
            return {
                "ok": False,
                "images": [],
                "orig_images": [],
                "message": "本机未检测到可用的 Word / WPS 或 LibreOffice（soffice）预览引擎，无法自动生成排版截图。可直接下载成品后在 Word / WPS 中核对版式。",
            }

        images = _render_pdf_pages(pdf_out, out_dir, max_pages=max_pages, prefix="preview_p")
        if not images:
            return {
                "ok": False,
                "images": [],
                "orig_images": [],
                "message": "缺少本地 PDF 渲染组件（pypdfium2 / PyMuPDF），无法生成 PNG 预览图。可直接下载成品在 Word / WPS 中核对。",
            }
        via = f"（经本机 {engine_label} 渲染）" if engine_label else ""
        msg = f"已生成前 {len(images)} 页本机排版抽检预览{via}。"
        _cache_store(out_dir, out_docx, max_pages, "preview_p", images, msg)

        orig_images = []
        if pdf_orig.is_file():
            orig_images = _render_pdf_pages(pdf_orig, out_dir, max_pages=max_pages, prefix="orig_p")
            if orig_images:
                _cache_store(out_dir, orig_path, max_pages, "orig_p", orig_images, msg)

        return {"ok": True, "images": images, "orig_images": orig_images, "message": msg}
