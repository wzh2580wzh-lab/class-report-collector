#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
班级实验报告收集助手 —— 本地网页界面(Flask)

运行:python app.py,然后浏览器打开 http://127.0.0.1:5000
授权码只在本次请求里用,不保存、不写日志。只监听本机,不要部署到公网。
"""
import io
import tempfile
import zipfile
from pathlib import Path

from flask import Flask, request, send_file

from collector import (demo_data, fetch_from_qq_mail, load_roster,
                       match_submissions, roster_text, write_outputs)

app = Flask(__name__)

PAGE = """<!doctype html><html lang="zh"><head><meta charset="utf-8">
<title>班级实验报告收集助手</title>
<style>body{font-family:sans-serif;max-width:720px;margin:40px auto;padding:0 16px;line-height:1.7}
label{display:block;margin-top:14px;font-weight:bold}input{width:100%;padding:8px;box-sizing:border-box}
button{margin-top:20px;padding:10px 28px;font-size:16px;cursor:pointer}
pre{background:#f5f5f5;padding:16px;white-space:pre-wrap}.hint{color:#666;font-size:14px}</style>
</head><body>
<h2>班级实验报告收集助手</h2>
<form method="post" action="/collect" enctype="multipart/form-data">
<label>花名册文件(.csv / .xlsx / .xls)</label>
<input type="file" name="roster" accept=".csv,.xlsx,.xls">
<label>关键词(如:实验8)</label>
<input name="keyword" value="实验8">
<label>QQ 邮箱</label>
<input name="email" placeholder="你的QQ号@qq.com">
<label>QQ 邮箱授权码(不是 QQ 密码;只在本次使用,不保存)</label>
<input name="auth" type="password" autocomplete="off">
<button type="submit">开始收集</button>
</form>
<hr>
<form method="post" action="/demo">
<p class="hint">没有授权码?先用模拟数据演示一遍核对打包流程:</p>
<button type="submit">离线演示</button>
</form>
<!--RESULT-->
</body></html>"""


def _run(students, subs, keyword):
    result = match_submissions(students, subs)
    text = roster_text(students, result, keyword)
    with tempfile.TemporaryDirectory() as td:
        paths = write_outputs(students, result, keyword, td)
        buf = io.BytesIO()
        with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as z:
            for p in paths:
                z.write(p, Path(p).name)
        buf.seek(0)
        # 结果页 + 下载链接:把 zip 暂存内存,用一次性 token 简单处理——
        # 这里直接把名单显示在页面,下载走 /download 重新生成 demo 不现实,
        # 因此把 zip 以附件形式随页面一并提供不可行,改为单独返回文件时
        # 附带名单文本文件(已在 zip 内)。页面模式下先展示名单。
        app.config["LAST_ZIP"] = buf.getvalue()
    dup = "".join(f"<p>重复处理:{d}</p>" for d in result.duplicates)
    return PAGE.replace("<!--RESULT-->",f"<h3>结果</h3><pre>{text}</pre>{dup}"
                              '<p><a href="/download">下载全部输出(名单+时间表+打包zip)</a></p>')


@app.get("/")
def index():
    return PAGE.replace("<!--RESULT-->","")


@app.post("/demo")
def demo():
    students, subs = demo_data()
    return _run(students, subs, "实验8")


@app.post("/collect")
def collect():
    f = request.files.get("roster")
    keyword = request.form.get("keyword", "实验8").strip() or "实验8"
    email = request.form.get("email", "").strip()
    auth = request.form.get("auth", "").strip()
    if not f or not f.filename or not email or not auth:
        return PAGE.replace("<!--RESULT-->","<p>请把花名册、邮箱、授权码都填上。</p>"), 400
    suffix = Path(f.filename).suffix.lower()
    with tempfile.NamedTemporaryFile(suffix=suffix, delete=False) as tf:
        f.save(tf.name)
        students = load_roster(tf.name)
    subs = fetch_from_qq_mail(email, auth, keyword)
    return _run(students, subs, keyword)


@app.get("/download")
def download():
    data = app.config.get("LAST_ZIP")
    if not data:
        return "还没有结果,先收集一次。", 404
    return send_file(io.BytesIO(data), as_attachment=True,
                     download_name="收集结果.zip", mimetype="application/zip")


if __name__ == "__main__":
    app.run(host="127.0.0.1", port=5000)
