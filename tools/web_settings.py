"""设置页路由模块：AI 接入配置、本机作者档案、桌面壳关闭行为与连通性测试。

从 app.py 拆出，通过 register(flask_app, app_mod) 以原端点名注册到 Flask 应用，
保持 templates 中的 url_for() / request.endpoint 与测试 monkeypatch 100% 兼容。
"""

from __future__ import annotations

import json

from flask import abort, jsonify, redirect, render_template, request, url_for


def _ai_form(app_mod):
    """从表单取值。api_key 留空表示沿用已保存的，避免把密钥回显到页面上。"""
    cur = app_mod.ai_assist.load_config()
    key = (request.form.get("api_key") or "").strip() or str(cur.get("api_key") or "")

    def num(name, default, lo=1, hi=None):
        try:
            v = int(request.form.get(name) or default)
        except (TypeError, ValueError):
            return default
        # 按表单声明的区间钳制（settings.html 的 min/max 只约束浏览器控件）：
        # 超大的 timeout 会让慢端点拖满解析子进程的 STEP_TIMEOUT，整轮转换
        # 失败还误报「文件体积过大」，违背「超时即放弃 AI」的页面承诺。
        v = max(lo, v)
        return min(hi, v) if hi else v

    return {
        "enabled": request.form.get("enabled") == "on",
        "base_url": (request.form.get("base_url") or "").strip(),
        "model": (request.form.get("model") or "").strip(),
        "model_fast": (request.form.get("model_fast") or "").strip(),
        "model_reasoning": (request.form.get("model_reasoning") or "").strip(),
        "model_vision": (request.form.get("model_vision") or "").strip(),
        "api_key": key,
        "send_mode": request.form.get("send_mode") or "snippet",
        "privacy_redact": request.form.get("privacy_redact") == "on",
        "cache_enabled": request.form.get("cache_enabled") == "on",
        "timeout": num("timeout", 60, lo=5, hi=300),
        "snippet_chars": num("snippet_chars", 60, lo=20, hi=400),
    }


def register(flask_app, app_mod):
    """将设置页相关路由注册到 flask_app，保持原有 endpoint 名称不变。"""

    def settings():
        error = success = None
        if request.method == "POST":
            cfg = _ai_form(app_mod)
            errs = app_mod.ai_assist.validate_config(cfg)
            if errs:
                error = "；".join(errs)
            else:
                app_mod.ai_assist.save_config(cfg)
                success = "已保存。改动下一次转换即可生效。"
        cfg = app_mod.ai_assist.load_config()
        try:
            shell_cfg = json.loads(
                (app_mod.data_root() / "config" / "close.json").read_text(encoding="utf-8")
            )
        except Exception:
            shell_cfg = {}
        prof = app_mod.author_profile.load()
        labels = getattr(app_mod.author_profile, "FIELD_LABELS", {})
        profile_fields = [
            {"key": k, "label": labels.get(k, k), "value": v}
            for k, v in prof["fields"].items()
        ]
        return render_template(
            "settings.html",
            cfg=cfg,
            error=error,
            success=success,
            key_set=bool(str(cfg.get("api_key") or "").strip()),
            config_path=str(app_mod.ai_assist.CONFIG_PATH),
            close_action=shell_cfg.get("action") or "exit",
            profile_enabled=prof["enabled"],
            profile_count=len(prof["fields"]),
            profile_fields=profile_fields,
            profile_path=str(app_mod.author_profile.PROFILE_PATH),
            profile_saved=bool(request.args.get("profile_saved")),
            shell_saved=bool(request.args.get("shell_saved")),
        )

    def settings_profile():
        """本机作者档案开关、单字段编辑与一键清除（DESIGN §10.7）。"""
        action = request.form.get("action")
        if action == "clear":
            app_mod.author_profile.clear()
        elif action == "enable":
            app_mod.author_profile.set_enabled(True)
        elif action == "disable":
            app_mod.author_profile.set_enabled(False)
        elif action == "update_field":
            key = (request.form.get("field_key") or "").strip()
            val = request.form.get("field_value") or ""
            if not app_mod.author_profile.update_field(key, val):
                abort(400)
        elif action == "delete_field":
            key = (request.form.get("field_key") or "").strip()
            if not app_mod.author_profile.delete_field(key):
                abort(400)
        else:
            abort(400)
        return redirect(url_for("settings", profile_saved=1))

    def settings_shell():
        """桌面壳偏好（关窗语义）。只在意桌面壳里可见，浏览器里提交也无害。"""
        action = request.form.get("close_action", "exit")
        # 原子写：进程被硬杀不留半截 JSON（读侧 read_json_safe 本就按半截兜底）
        app_mod.atomic_io.write_text(
            app_mod.data_root() / "config" / "close.json",
            json.dumps({"action": "tray" if action == "tray" else "exit"}),
        )
        return redirect(url_for("settings", shell_saved=1))

    def settings_test():
        """测当前表单里的配置，不必先保存——填完就能验，省一轮来回。"""
        cfg = (
            _ai_form(app_mod)
            if "base_url" in request.form
            else app_mod.ai_assist.load_config()
        )
        ok, msg = app_mod.ai_assist.test_connection(cfg, timeout=25)
        return jsonify(ok=ok, msg=msg)

    def api_ollama_models():
        """探测本机 Ollama 已拉取模型列表，便于一键填入零外发配置。"""
        base = (request.args.get("base_url") or "").strip() or "http://127.0.0.1:11434"
        ok, models, msg = app_mod.ai_assist.detect_ollama_models(base_url=base, timeout=3)
        return jsonify(ok=ok, models=models, msg=msg, base_url="http://127.0.0.1:11434/v1")

    flask_app.add_url_rule(
        "/settings", endpoint="settings", view_func=settings, methods=["GET", "POST"]
    )
    flask_app.add_url_rule(
        "/settings/profile",
        endpoint="settings_profile",
        view_func=settings_profile,
        methods=["POST"],
    )
    flask_app.add_url_rule(
        "/settings/shell",
        endpoint="settings_shell",
        view_func=settings_shell,
        methods=["POST"],
    )
    flask_app.add_url_rule(
        "/settings/test",
        endpoint="settings_test",
        view_func=settings_test,
        methods=["POST"],
    )
    flask_app.add_url_rule(
        "/api/ai/ollama-models",
        endpoint="api_ollama_models",
        view_func=api_ollama_models,
        methods=["GET"],
    )
