"""設定の画面と API。判断は presenters/settings.py。"""
from __future__ import annotations

from flask import Blueprint, jsonify, render_template, request

from format_converter import trace
from format_converter.presenters import settings as presenter

from ..shell import shell_context

bp = Blueprint("settings", __name__)


@bp.get("/settings")
def page():
    st = presenter.state()
    badges = {}
    if "status" in st["tab_badges"]:
        badges["settings"] = (st["tab_badges"]["status"]["text"], "todo")
    return render_template("settings.html", state=st, view=st, tabs=presenter.TABS,
                           default_tab=presenter.DEFAULT_TAB, tab_badges=st["tab_badges"],
                           **shell_context("settings", badges=badges))


@bp.get("/api/settings/state")
def state():
    return jsonify(presenter.state())


@bp.post("/api/settings/save")
def save():
    body = request.get_json(silent=True) or {}
    result = presenter.save(body)
    trace.event("settings.save", result.message, level="INFO" if result.ok else "WARN", data=body)
    if not result.ok:
        return jsonify({"error": {"code": result.reason, "message": result.message, "field": result.field}}), 400
    out = presenter.state()
    out["message"] = result.message
    return jsonify(out)
