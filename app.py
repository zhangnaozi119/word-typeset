#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""中国心理学会 自动排版 Web 工作台。

启动: python app.py  (默认 http://127.0.0.1:8080)
功能: 网页选择排版类型 -> 拖拽/点击/粘贴 Word(.docx/.doc) -> 自动排版
      -> 返回名称带时间戳的新版 .docx 供下载。
"""
import datetime
import json
import os
import tempfile
import uuid
from pathlib import Path

from flask import (Flask, Response, jsonify, render_template_string,
                   request, send_file, send_from_directory)

import typeset

HERE = Path(__file__).resolve().parent
OUT_DIR = HERE / "out"
OUT_DIR.mkdir(exist_ok=True)
META_PATH = OUT_DIR / "meta.json"  # token -> 下载用的新文件名映射


def load_meta():
    """读取 token→新文件名 映射（服务重启后仍可正确命名）。"""
    if not META_PATH.exists():
        return {}
    try:
        return json.loads(META_PATH.read_text(encoding="utf-8"))
    except Exception:
        return {}


def save_meta(meta):
    META_PATH.write_text(json.dumps(meta, ensure_ascii=False),
                         encoding="utf-8")

app = Flask(__name__, static_folder=None)
ALLOWED = {".docx", ".doc"}


def cfg():
    return typeset.load_config(typeset.DEFAULT_CONFIG)


@app.route("/")
def index():
    return send_file(HERE / "index.html")


@app.route("/api/templates")
def api_templates():
    return jsonify(typeset.list_templates(cfg()))


@app.route("/api/typeset", methods=["POST"])
def api_typeset():
    up = request.files.get("file")
    tpl = request.form.get("template") or cfg().get("default_template", "long_notice")
    if up is None or not up.filename:
        return jsonify(ok=False, error="未收到文件"), 400
    ext = Path(up.filename).suffix.lower()
    if ext not in ALLOWED:
        return jsonify(ok=False, error="仅支持 .docx / .doc 文件"), 400
    try:
        roles, rules, page = typeset.get_template(cfg(), tpl)
    except KeyError as e:
        return jsonify(ok=False, error=str(e)), 400

    # 落盘上传文件（.doc 需先转 .docx，由引擎内部处理）
    tmp_in = tempfile.mktemp(suffix=ext)
    up.save(tmp_in)
    try:
        ts = datetime.datetime.now().strftime("%Y%m%d_%H%M%S")
        stem = Path(up.filename).stem
        out_name = f"{stem}_已排版_{ts}.docx"
        token = uuid.uuid4().hex
        tmp_out = str(OUT_DIR / f"{token}.docx")
        typeset.ts_file(tmp_in, tmp_out, roles, rules, page)
    except Exception as e:  # 转换/排版失败（多为 .doc 无 WPS/Word）
        if os.path.exists(tmp_in):
            os.remove(tmp_in)
        return jsonify(ok=False, error=f"排版失败：{e}"), 500
    finally:
        if os.path.exists(tmp_in):
            os.remove(tmp_in)

    # 记录 token -> 新文件名，供下载接口返回正确文件名
    meta = load_meta()
    meta[token] = out_name
    save_meta(meta)

    return jsonify(ok=True, filename=out_name, token=token,
                   template=tpl, time=ts)


@app.route("/api/download/<token>")
def api_download(token):
    path = OUT_DIR / f"{token}.docx"
    if not path.exists():
        return jsonify(ok=False, error="文件不存在或已过期"), 404
    # 用排版时记录的新文件名作为下载名（而非 token），中文已做 RFC5987 编码
    meta = load_meta()
    out_name = meta.get(token, token + ".docx")
    meta.pop(token, None)
    save_meta(meta)
    return send_file(str(path), as_attachment=True,
                     download_name=out_name,
                     mimetype="application/vnd.openxmlformats-officedocument.wordprocessingml.document")


@app.route("/api/preview", methods=["POST"])
def api_preview():
    """仅返回段落判定，不改文件（用于前端预览角色分布）。"""
    up = request.files.get("file")
    tpl = request.form.get("template") or cfg().get("default_template", "long_notice")
    if up is None or not up.filename:
        return jsonify(ok=False, error="未收到文件"), 400
    ext = Path(up.filename).suffix.lower()
    if ext not in ALLOWED:
        return jsonify(ok=False, error="仅支持 .docx / .doc 文件"), 400
    try:
        roles, rules, page = typeset.get_template(cfg(), tpl)
    except KeyError as e:
        return jsonify(ok=False, error=str(e)), 400
    tmp_in = tempfile.mktemp(suffix=ext)
    up.save(tmp_in)
    try:
        report, total = typeset.ts_file(tmp_in, tempfile.mktemp(suffix=".docx"),
                                        roles, rules, page, show_plan=True)
    except Exception as e:
        return jsonify(ok=False, error=f"解析失败：{e}"), 500
    finally:
        if os.path.exists(tmp_in):
            os.remove(tmp_in)
    dist = {}
    for r in report:
        dist[r[0]] = dist.get(r[0], 0) + 1
    return jsonify(ok=True, total=total, distribution=dist,
                   preview=[{"role": r[0], "font": r[1], "size": r[2],
                             "bold": r[3], "align": r[4], "text": r[5]}
                            for r in report])


if __name__ == "__main__":
    print("="*60)
    print("中国心理学会 自动排版工作台")
    print("浏览器打开: http://127.0.0.1:8080")
    print("（.doc 转换需要本机已安装 WPS / Word）")
    print("="*60)
    app.run(host="127.0.0.1", port=8080, debug=False)
