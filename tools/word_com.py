"""旧版 .doc 嗅探与本机 Office/WPS/LibreOffice 转换工具。

从 app.py 拆出，隔离 Windows COM（doc2docx.ps1）与 LibreOffice 进程调用细节，
让 Web 路由与流水线编排保持轻量。
"""

import shutil
import subprocess
from pathlib import Path

SOFFICE = [
    shutil.which("soffice"),
    r"C:\Program Files\LibreOffice\program\soffice.exe",
    r"C:\Program Files (x86)\LibreOffice\program\soffice.exe",
    "/usr/bin/soffice",
]

# .doc 转换单独设超时：起一个 COM 实例、打开、另存，正常 3–10 秒，120 秒留给大稿。
DOC_CONVERT_TIMEOUT = 120


def sniff_doc(src):
    """看文件头判断上传的「.doc」到底是什么，返回 doc / docx / rtf / unknown。

    三类公开格式头：
      - OLE2 复合文档（D0 CF 11 E0…）：Word 97-2003 真 .doc
      - ZIP（PK\\x03\\x04）：改了后缀的 .docx
      - RTF（{\\rtf）：富文本
    """
    try:
        with open(src, "rb") as f:
            head = f.read(8)
    except OSError:
        return "unknown"
    if head.startswith(b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1"):
        return "doc"
    if head.startswith(b"PK\x03\x04"):
        return "docx"
    if head.startswith(b"{\\rtf"):
        return "rtf"
    return "unknown"


def com_convert(src, out, prog_id, *, ps1_path, logger=None, timeout=DOC_CONVERT_TIMEOUT):
    """用本机 Office/WPS COM 经 PowerShell 把 .doc 另存成 .docx，返回退出码。

    0 = 成功；2 = 套件在但这份文件转不出来；3 = 套件没装。
    """
    ps1 = Path(ps1_path)
    if not ps1.is_file():
        return 3
    cmd = [
        "powershell", "-NoProfile", "-NonInteractive",
        "-ExecutionPolicy", "Bypass", "-File", str(ps1),
        "-In", str(Path(src).resolve()), "-Out", str(Path(out).resolve()),
        "-ProgId", prog_id,
    ]
    try:
        r = subprocess.run(
            cmd, check=False, capture_output=True, text=True,
            encoding="utf-8", errors="replace", timeout=timeout,
        )
    except subprocess.TimeoutExpired:
        if logger is not None:
            logger.warning("%s 转换 .doc 超时：%s", prog_id, Path(src).name)
        return 2
    except OSError:
        return 3
    if r.returncode == 0 and Path(out).exists():
        return 0
    if r.returncode == 3:
        return 3
    return 2


def doc_to_docx(
    src,
    d,
    *,
    error_cls,
    ps1_path,
    soffice_candidates=None,
    logger=None,
    timeout=DOC_CONVERT_TIMEOUT,
    com_fn=None,
):
    """按「保真度 + 可得性」把老 .doc 转为 .docx：Word COM → WPS COM → LibreOffice。"""
    src = Path(src)
    d = Path(d)
    out = d / (src.stem + ".docx")
    out.unlink(missing_ok=True)

    kind = sniff_doc(src)
    if kind == "docx":
        shutil.copy2(src, out)
        if logger is not None:
            logger.info("上传文件实为 docx（后缀写成 .doc），已直接使用：%s", src.name)
        return out
    if kind == "unknown":
        raise error_cls(
            "这个文件不是 Word 文档",
            "它的文件头既不像 .doc（Word 97-2003），也不像 .docx 或 RTF，"
            "多半是别的东西改了后缀，或者上传时文件损坏了。"
            "请回原文件确认格式后再上传。",
        )

    any_installed = False
    for prog_id in ("Word.Application", "KWPS.Application"):
        if com_fn is not None:
            code = com_fn(src, out, prog_id)
        else:
            code = com_convert(src, out, prog_id, ps1_path=ps1_path, logger=logger, timeout=timeout)
        if code == 0:
            if logger is not None:
                logger.info(".doc 经 %s 转换为 docx：%s", prog_id, src.name)
            return out
        if code == 2:
            any_installed = True

    candidates = SOFFICE if soffice_candidates is None else soffice_candidates
    exe = next((c for c in candidates if c and Path(c).exists()), None)
    if exe:
        any_installed = True
        try:
            subprocess.run(
                [exe, "--headless", "--convert-to", "docx", "--outdir", str(d), str(src)],
                check=False, capture_output=True, timeout=timeout,
            )
        except (OSError, subprocess.TimeoutExpired):
            pass
        if out.exists():
            if logger is not None:
                logger.info(".doc 经 LibreOffice 转换为 docx：%s", src.name)
            return out
        cand = [p for p in d.glob("*.docx") if p.stem != "manuscript"]
        if cand:
            if logger is not None:
                logger.info(".doc 经 LibreOffice 转换为 docx（文件名被改写）：%s", cand[0].name)
            return cand[0]

    if any_installed:
        raise error_cls(
            "这份 .doc 转不出 DOCX",
            "本机的 Word / WPS / LibreOffice 都打不开它，最可能是文件损坏、"
            "设了打开密码，或者保存时用了很老的 Word 6.0/95 格式。"
            "请在原软件里打开确认一下，能打开就「另存为 .docx」再上传。",
        )
    raise error_cls(
        "这台机器上没有能读 .doc 的软件",
        "已试过 Microsoft Word、WPS 文字和 LibreOffice，都没找到。"
        ".doc 是 Word 97-2003 的老格式，必须由其中一款软件另存为 .docx 才能读。"
        "可以在另一台装了 Word 或 WPS 的电脑上另存后拷回来再上传。"
        "请不要使用在线转换网站——那等于把未发表的稿子传到别人的服务器上。",
    )
