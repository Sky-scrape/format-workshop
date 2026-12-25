"""桌面壳进程内 WSGI 适配与启动/失败兜底页 HTML。

从 desktop.py 拆出，隔离纯 Python 的 WSGI 请求组装、响应头格式化及内联
启动页/失败页 HTML，让 desktop.py 聚焦 WebView2 生命周期、JS 桥与系统托盘。
"""

import io
import sys
from urllib.parse import unquote_to_bytes, urlsplit


def wsgi_call(engine_fn, local_host, method, uri, headers=None, body=b""):
    """把一次浏览器请求交给进程内 Flask，返回 (code, reason, headers, payload)。

    入参与返回值都是纯 Python 类型，可在任意线程调用；只有把结果交给
    WebView2 的那一步必须回 UI 线程（CoreWebView2 的 COM 约束）。
    """
    parts = urlsplit(uri)
    environ = {
        "REQUEST_METHOD": method,
        "SCRIPT_NAME": "",
        "PATH_INFO": unquote_to_bytes(parts.path).decode("latin-1"),
        "QUERY_STRING": parts.query,
        "SERVER_NAME": local_host,
        "SERVER_PORT": "80",
        "SERVER_PROTOCOL": "HTTP/1.1",
        "REMOTE_ADDR": local_host,
        "wsgi.version": (1, 0),
        "wsgi.url_scheme": "http",
        "wsgi.input": io.BytesIO(body),
        "wsgi.errors": sys.stderr or io.StringIO(),
        "wsgi.multithread": True,
        "wsgi.multiprocess": False,
        "wsgi.run_once": False,
    }
    for key, value in (headers or {}).items():
        name = key.upper().replace("-", "_")
        if name in ("CONTENT_TYPE", "CONTENT_LENGTH"):
            environ[name] = value
        elif name == "HOST":
            environ["HTTP_HOST"] = value
        else:
            environ["HTTP_" + name] = value
    environ.setdefault("HTTP_HOST", local_host)
    if "CONTENT_LENGTH" not in environ and body:
        environ["CONTENT_LENGTH"] = str(len(body))

    captured = {}

    def start_response(status, resp_headers, exc_info=None):
        captured["status"] = status
        captured["headers"] = resp_headers

    chunks = engine_fn().app(environ, start_response)
    payload = b"".join(chunks)
    if hasattr(chunks, "close"):
        chunks.close()
    status = captured.get("status", "500 Internal Server Error")
    code_text, _, reason = status.partition(" ")
    return int(code_text), reason or "OK", captured.get("headers", []), payload


def response_header_text(headers, length, method):
    """WSGI 响应头 → WebView2 的 CRLF 文本；长度按实际字节重算。

    HEAD 没有 body，但 Content-Length 必须保留 Flask 声明的真实长度，
    否则 WebView2 会按 0 处理（静态文件的 HEAD 探测会失真）。
    """
    lines, declared = [], None
    for key, value in headers:
        name = key.lower()
        if name in ("transfer-encoding", "connection"):
            continue
        if name == "content-length":
            declared = value
            continue
        lines.append(f"{key}: {value}")
    if method == "HEAD" and declared is not None:
        lines.append(f"Content-Length: {declared}")
    else:
        lines.append(f"Content-Length: {length}")
    return "\r\n".join(lines) + "\r\n"


# ---------------------------------------------------------------- 启动页
SPLASH = ("<!DOCTYPE html><html><head><meta charset='utf-8'></head>"
          "<body style='margin:0'><div style='font-family:Inter,\"PingFang SC\","
          "\"Microsoft YaHei\",sans-serif;display:grid;place-items:center;"
          "height:100vh;background:#f4f6f3'><div style='text-align:center'>"
          "<div style='width:44px;height:44px;margin:0 auto 18px;border-radius:12px;"
          "background:#143b33'></div>"
          "<div style='color:#52655f;font-size:14px'>正在启动格式工坊…</div>"
          "</div></div></body></html>")

FAIL = ("<!DOCTYPE html><html><head><meta charset='utf-8'></head>"
        "<body style='margin:0'><div style='font-family:Inter,\"PingFang SC\","
        "\"Microsoft YaHei\",sans-serif;max-width:560px;margin:84px auto;"
        "padding:0 24px'>"
        "<div style='width:44px;height:44px;margin-bottom:18px;border-radius:12px;"
        "background:#143b33'></div>"
        "<h2 style='color:#18332e;margin:0 0 10px'>软件启动失败</h2>"
        "<p style='color:#52655f;font-size:14px;line-height:1.9;margin:0 0 22px'>"
        "内置引擎没能启动。请点击重试；若反复出现，点下面第二个按钮打开 "
        "outputs 文件夹，把里面的日志发到 GitHub Issues（地址见使用说明.md）。</p>"
        "<div style='display:flex;gap:10px'>"
        "<button id='retry' style='border:0;background:#176b57;color:#fff;"
        "border-radius:9px;padding:10px 22px;font-size:14px;cursor:pointer'>重试</button>"
        "<button id='openLogs' style='border:1px solid #c9d4cd;background:#fff;"
        "color:#52655f;border-radius:9px;padding:10px 18px;font-size:14px;"
        "cursor:pointer'>打开日志文件夹</button></div>"
        "<p id='note' style='color:#9aa69f;font-size:12px;display:none;margin-top:14px'>"
        "</p></div>"
        "<script>"
        "function api(name){var a=(window.pywebview&&pywebview.api)?pywebview.api:null;"
        "if(!a)return Promise.reject(new Error('api not ready'));"
        "return Promise.resolve(a).then(function(x){return x[name]()})}"
        "var busy=false;"
        "document.getElementById('retry').addEventListener('click',function(){"
        "if(busy)return;busy=true;var b=this;b.disabled=true;b.textContent='正在重试…';"
        "api('retry').catch(function(){b.disabled=false;b.textContent='重试';busy=false;"
        "var n=document.getElementById('note');n.textContent='还没就绪，稍候片刻再点一次';"
        "n.style.display='block'})});"
        "document.getElementById('openLogs').addEventListener('click',function(){"
        "api('open_outputs').catch(function(){var n=document.getElementById('note');"
        "n.textContent='打不开文件夹：请手动到数据目录找 outputs（只读安装时在 %LocalAppData%\\\\格式工坊）';"
        "n.style.display='block'})});"
        "</script>"
        "</body></html>")
