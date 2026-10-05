"""書式変換の画面と API(VBA frmMode)。判断は presenters/convert.py。"""
from __future__ import annotations

from flask import Blueprint, jsonify, render_template, request

from format_converter.presenters import convert as presenter
from format_converter.presenters import fs_browse

from ..shell import shell_context

bp = Blueprint("convert", __name__)


def _reply(result: presenter.Result, status_ng: int = 400):
    if not result.ok:
        status = 409 if result.reason == presenter.REFUSE_BUSY else (404 if result.reason == presenter.REFUSE_NOT_FOUND else status_ng)
        return jsonify({"error": {"code": result.reason, "message": result.message, "field": result.field}}), status
    out = presenter.state()
    out["message"] = result.message
    if result.job:
        out["job"] = result.job
    return jsonify(out)


@bp.get("/convert")
def page():
    return render_template("convert.html", state=presenter.state(), **shell_context("convert"))


@bp.get("/api/convert/state")
def state():
    return jsonify(presenter.state())


@bp.post("/api/convert/start")
def start():
    body = request.get_json(silent=True) or {}
    return _reply(presenter.start(str(body.get("source", "")), body))


@bp.post("/api/convert/upload")
def upload():
    """旧書式ブックをファイルとして受け取って転記を始める(参照で辿れない場所にあるとき)。"""
    file = request.files.get("file")
    if file is None or not file.filename:
        return _reply(presenter.Result(False, "旧書式ブックを選んでください。", presenter.REFUSE_BAD_INPUT, "source"))
    form = request.form
    body = {k: form.get(k) == "1" for k in ("do_text", "do_photo", "do_shape")}
    body["pitch"] = form.get("pitch", "")
    path = presenter.save_upload(file.filename, file.read())
    return _reply(presenter.start(str(path), body, remember_folder=False))


@bp.post("/api/convert/cancel")
def cancel():
    """走っている転記を中断する(Excel を閉じてから止まる)。"""
    return _reply(presenter.cancel())


@bp.post("/api/convert/open")
def open_output():
    return _reply(presenter.open_output(str((request.get_json(silent=True) or {}).get("name", ""))))


@bp.post("/api/convert/open-folder")
def open_folder():
    return _reply(presenter.open_folder())


@bp.post("/api/convert/delete")
def delete():
    names = (request.get_json(silent=True) or {}).get("names") or []
    return _reply(presenter.delete_outputs([str(n) for n in names]))


@bp.post("/api/convert/manual")
def manual():
    return _reply(presenter.open_manual())


@bp.get("/api/fs/list")
def fs_list():
    """サーバ側のフォルダを一覧する(「参照…」)。kind=book なら Excel ブックだけを出す。"""
    kind = request.args.get("kind", "book")
    suffixes = presenter.SOURCE_SUFFIXES if kind == "book" else (".html", ".htm") if kind == "html" else None
    view = fs_browse.browse(request.args.get("path", ""), suffixes_only=suffixes)
    return jsonify(fs_browse.to_dict(view))
