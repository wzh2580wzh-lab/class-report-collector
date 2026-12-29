#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
班级实验报告收集助手 —— 核心逻辑 + 命令行入口

流程:导入花名册 -> 从 QQ 邮箱(IMAP)按关键词拉附件 -> 自动匹配学号姓名
     -> 输出已交/未交名单、提交时间表、规范命名的打包 zip

凭据原则:QQ 邮箱授权码只在运行时通过参数/环境变量/交互输入传入,
绝不写入代码、配置文件或日志,程序结束即丢弃。
"""
import argparse
import csv
import getpass
import imaplib
import io
import os
import base64
import re
import socket
import ssl
import sys
from urllib.parse import urlparse
import zipfile
from dataclasses import dataclass, field
from datetime import datetime, timedelta
from email import message_from_bytes
from email.header import decode_header
from email.utils import parsedate_to_datetime
from pathlib import Path

ID_RE = re.compile(r"\d{8,}")
NAME_RE = re.compile(r"^[\u4e00-\u9fff]{2,4}$")


# ---------------------------------------------------------------- 花名册
@dataclass
class Student:
    sid: str
    name: str


def _rows_from_csv(path):
    for enc in ("utf-8-sig", "gbk", "utf-8"):
        try:
            with open(path, newline="", encoding=enc) as f:
                return [list(r) for r in csv.reader(f)]
        except (UnicodeDecodeError, LookupError):
            continue
    raise ValueError(f"无法读取 CSV 编码: {path}")


def _rows_from_xlsx(path):
    from openpyxl import load_workbook
    wb = load_workbook(path, read_only=True, data_only=True)
    rows = []
    for ws in wb.worksheets:
        for row in ws.iter_rows(values_only=True):
            rows.append(["" if c is None else str(c) for c in row])
    return rows


def _rows_from_xls(path):
    try:
        import xlrd
    except ImportError:
        raise SystemExit("读取 .xls 需要 xlrd:pip install xlrd(或把花名册另存为 .xlsx/.csv)")
    wb = xlrd.open_workbook(str(path))
    rows = []
    for sh in wb.sheets():
        for r in range(sh.nrows):
            rows.append([str(sh.cell_value(r, c)) for c in range(sh.ncols)])
    return rows


def load_roster(path):
    """导入花名册(Excel/CSV)。不依赖固定列序:扫描整表,凡是长数字串
    视为学号,在其同行相邻单元格里找 2~4 个汉字的姓名。
    兼容单栏表,也兼容左右双栏排布的花名册。"""
    path = Path(path)
    ext = path.suffix.lower()
    if ext == ".csv":
        rows = _rows_from_csv(path)
    elif ext in (".xlsx", ".xlsm"):
        rows = _rows_from_xlsx(path)
    elif ext == ".xls":
        rows = _rows_from_xls(path)
    else:
        raise ValueError(f"不支持的花名册格式: {ext}(支持 .csv/.xlsx/.xls)")

    students, seen = [], set()
    for row in rows:
        cells = [str(c).strip() for c in row]
        for i, cell in enumerate(cells):
            m = ID_RE.fullmatch(cell.replace(".0", "")) or ID_RE.search(cell)
            if not m or len(cell) > 20:
                continue
            sid = m.group(0)
            if sid in seen:
                continue
            # 在同行附近找姓名(优先右侧,其次左侧)
            name = ""
            for j in list(range(i + 1, min(i + 4, len(cells)))) + list(range(i - 1, max(i - 4, -1), -1)):
                if NAME_RE.match(cells[j]):
                    name = cells[j]
                    break
            if name:
                seen.add(sid)
                students.append(Student(sid, name))
    students.sort(key=lambda s: s.sid)
    return students


# ---------------------------------------------------------------- 邮件/附件
@dataclass
class Submission:
    filename: str
    sender: str = ""
    subject: str = ""
    date: datetime = None
    data: bytes = b""


def _decode(value):
    if not value:
        return ""
    parts = []
    for chunk, enc in decode_header(value):
        if isinstance(chunk, bytes):
            try:
                parts.append(chunk.decode(enc or "utf-8", errors="replace"))
            except (LookupError, UnicodeDecodeError):
                parts.append(chunk.decode("utf-8", errors="replace"))
        else:
            parts.append(chunk)
    return "".join(parts).strip()


def _imap_connect(host, port):
    """直连;若环境有 HTTP 代理(https_proxy),走 CONNECT 隧道。"""
    proxy = os.environ.get("https_proxy") or os.environ.get("HTTPS_PROXY")
    if not proxy:
        return imaplib.IMAP4_SSL(host, port)
    p = urlparse(proxy)
    sock = socket.create_connection((p.hostname, p.port or 3128), timeout=30)
    req = f"CONNECT {host}:{port} HTTP/1.1\r\nHost: {host}:{port}\r\n"
    if p.username:
        cred = base64.b64encode(
            f"{p.username}:{p.password or ''}".encode()).decode()
        req += f"Proxy-Authorization: Basic {cred}\r\n"
    sock.sendall((req + "\r\n").encode())
    resp = b""
    while b"\r\n\r\n" not in resp:
        chunk = sock.recv(4096)
        if not chunk:
            break
        resp += chunk
    if b" 200" not in resp.split(b"\r\n")[0]:
        raise ConnectionError("代理 CONNECT 失败")
    ctx = ssl.create_default_context()
    tls = ctx.wrap_socket(sock, server_hostname=host)

    class _ProxiedIMAP(imaplib.IMAP4):
        def open(self, host="", port=993, timeout=None):
            self.host, self.port = host, port
            self.sock = tls
            self.file = tls.makefile("rb")

    return _ProxiedIMAP(host, port)


def fetch_from_qq_mail(email_addr, auth_code, keyword, days=30, limit=800):
    """IMAP 连接 QQ 邮箱,按关键词搜附件。
    关键词命中主题或附件文件名即收;无主题邮件只要附件名命中也收。"""
    since = (datetime.now() - timedelta(days=days)).strftime("%d-%b-%Y")
    conn = _imap_connect("imap.qq.com", 993)
    try:
        conn.login(email_addr, auth_code)
        conn.select("INBOX", readonly=True)
        # QQ 邮箱 SINCE 不完全可靠:先按日期搜,结果太少则退回搜全部取最近 limit 封
        status, data = conn.search(None, f'(SINCE "{since}")')
        ids = data[0].split() if status == "OK" and data and data[0] else []
        if len(ids) < 5:
            status, data = conn.search(None, "ALL")
            ids = data[0].split() if status == "OK" and data and data[0] else []
        ids = ids[-limit:]

        subs = []
        for mid in ids:
            status, msg_data = conn.fetch(mid, "(RFC822)")
            if status != "OK" or not msg_data or not msg_data[0]:
                continue
            msg = message_from_bytes(msg_data[0][1])
            subject = _decode(msg.get("Subject", ""))
            sender = _decode(msg.get("From", ""))
            try:
                date = parsedate_to_datetime(msg.get("Date"))
                if date and date.tzinfo:
                    date = date.replace(tzinfo=None)
            except Exception:
                date = None
            for part in msg.walk():
                fname = _decode(part.get_filename() or "")
                if not fname:
                    continue
                if keyword and keyword not in subject and keyword not in fname:
                    continue
                payload = part.get_payload(decode=True) or b""
                subs.append(Submission(fname, sender, subject, date, payload))
        return subs
    finally:
        try:
            conn.logout()
        except Exception:
            pass


# ---------------------------------------------------------------- 匹配核对
@dataclass
class MatchResult:
    submitted: dict = field(default_factory=dict)   # sid -> Submission(最新一份)
    duplicates: list = field(default_factory=list)  # 被更新版本顶掉的旧提交说明
    pending: list = field(default_factory=list)     # 待人工确认 [(Submission, 原因)]
    missing: list = field(default_factory=list)     # 未交 Student 列表


def match_submissions(students, subs):
    by_id = {s.sid: s for s in students}
    by_name = {}
    for s in students:
        by_name.setdefault(s.name, []).append(s)

    result = MatchResult()
    for sub in sorted(subs, key=lambda x: x.date or datetime.min):
        haystack = f"{sub.filename} {sub.subject} {sub.sender}"
        ids_found = [i for i in ID_RE.findall(haystack)]
        names_found = [n for n in by_name if n in haystack]

        target, reason = None, ""
        roster_ids = [i for i in ids_found if i in by_id]
        if len(roster_ids) == 1:
            target = by_id[roster_ids[0]]
            if names_found and target.name not in names_found:
                target, reason = None, f"学号 {roster_ids[0]} 与姓名 {names_found} 对不上"
        elif len(roster_ids) > 1:
            reason = f"出现多个学号 {roster_ids}"
        elif ids_found and len(names_found) == 1 and len(by_name[names_found[0]]) == 1:
            # 有学号但不在花名册、姓名能对上 —— 多半学号写错
            reason = f"学号 {ids_found} 不在花名册,姓名像 {names_found[0]}({by_name[names_found[0]][0].sid}),疑似学号写错"
        elif len(names_found) == 1 and len(by_name[names_found[0]]) == 1:
            target = by_name[names_found[0]][0]
        elif len(names_found) > 1:
            reason = f"出现多个姓名 {names_found}"
        elif names_found:
            reason = f"姓名 {names_found[0]} 在花名册有重名"
        else:
            reason = "文件名/主题/发件人里找不到学号和姓名"

        if target is None:
            result.pending.append((sub, reason))
        elif target.sid in result.submitted:
            old = result.submitted[target.sid]
            result.duplicates.append(
                f"{target.sid} {target.name}:重复提交,保留最新({sub.date}),旧版({old.date})已忽略")
            result.submitted[target.sid] = sub
        else:
            result.submitted[target.sid] = sub

    result.missing = [s for s in students if s.sid not in result.submitted]
    return result


# ---------------------------------------------------------------- 输出
def roster_text(students, result, keyword):
    """纯文本已交/未交名单,方便截图转发到班级群。"""
    lines = [f"{keyword} 收集情况:已交 {len(result.submitted)}/{len(students)} 人", ""]
    lines.append("已交:")
    for s in students:
        if s.sid in result.submitted:
            lines.append(f"{s.sid} {s.name}")
    lines += ["", f"未交({len(result.missing)}人):"]
    lines += [f"{s.sid} {s.name}" for s in result.missing] or ["(无)"]
    if result.pending:
        lines += ["", f"待人工确认({len(result.pending)}份):"]
        lines += [f"{sub.filename} —— {why}" for sub, why in result.pending]
    return "\n".join(lines) + "\n"


def write_outputs(students, result, keyword, out_dir):
    out = Path(out_dir)
    out.mkdir(parents=True, exist_ok=True)
    by_id = {s.sid: s for s in students}
    safe_kw = re.sub(r'[\\/:*?"<>| ]', "_", keyword) or "report"

    # 1) 已交/未交名单(纯文本)
    txt_path = out / f"{safe_kw}-已交未交名单.txt"
    txt_path.write_text(roster_text(students, result, keyword), encoding="utf-8")

    # 2) 提交时间表 Excel(无 openpyxl 时退回 CSV)
    header = ["学号", "姓名", "状态", "提交时间", "原附件名", "邮件主题", "发件人"]
    table = []
    for s in students:
        sub = result.submitted.get(s.sid)
        if sub:
            table.append([s.sid, s.name, "已交",
                          sub.date.strftime("%Y-%m-%d %H:%M") if sub.date else "",
                          sub.filename, sub.subject, sub.sender])
        else:
            table.append([s.sid, s.name, "未交", "", "", "", ""])
    for sub, why in result.pending:
        table.append(["", "", f"待确认:{why}",
                      sub.date.strftime("%Y-%m-%d %H:%M") if sub.date else "",
                      sub.filename, sub.subject, sub.sender])
    xlsx_path = out / f"{safe_kw}-提交时间表.xlsx"
    try:
        from openpyxl import Workbook
        wb = Workbook()
        ws = wb.active
        ws.title = "提交时间表"
        ws.append(header)
        for row in table:
            ws.append(row)
        for col, w in zip("ABCDEFG", (16, 10, 28, 18, 42, 30, 30)):
            ws.column_dimensions[col].width = w
        wb.save(xlsx_path)
    except ImportError:
        xlsx_path = out / f"{safe_kw}-提交时间表.csv"
        with open(xlsx_path, "w", newline="", encoding="utf-8-sig") as f:
            csv.writer(f).writerows([header] + table)

    # 3) 规范命名打包 zip:学号-姓名-关键词.扩展名
    zip_path = out / f"{safe_kw}-已交{len(result.submitted)}人.zip"
    with zipfile.ZipFile(zip_path, "w", zipfile.ZIP_DEFLATED) as z:
        for sid, sub in sorted(result.submitted.items()):
            ext = Path(sub.filename).suffix
            z.writestr(f"{sid}-{by_id[sid].name}-{safe_kw}{ext}", sub.data)
    return txt_path, xlsx_path, zip_path


# ---------------------------------------------------------------- 离线 demo
def demo_data():
    """模拟数据:10 人花名册 + 附件,含重复提交、无主题、学号写错、未交。"""
    students = [Student(f"20240101{i:02d}", n) for i, n in enumerate(
        ["张小明", "李小红", "王小刚", "刘小梅", "陈小强",
         "杨小丽", "周小杰", "吴小敏", "郑小磊", "孙小雪"], start=1)]
    base = datetime(2026, 12, 23, 14, 0)
    def sub(fname, sender, subject, minutes):
        return Submission(fname, sender, subject,
                          base + timedelta(minutes=minutes),
                          f"这是 {fname} 的模拟报告内容。\n".encode("utf-8"))
    subs = [
        sub("2024010101-张小明-实验8.pdf", "张小明 <a@qq.com>", "实验8", 0),
        sub("实验8-李小红.docx", "李小红 <b@qq.com>", "2024010102 李小红 实验8", 5),
        sub("王小刚实验八.pdf", "王小刚 <c@qq.com>", "实验8", 9),
        sub("2024010104-刘小梅-实验8.pdf", "刘小梅 <d@qq.com>", "", 15),          # 无主题
        sub("2024010105-陈小强-实验8.pdf", "陈小强 <e@qq.com>", "实验8", 20),
        sub("2024010105-陈小强-实验8-修改版.pdf", "陈小强 <e@qq.com>", "实验8 修改", 90),  # 重复,取最新
        sub("2024010106-杨小丽-实验8.pdf", "杨小丽 <f@qq.com>", "实验8", 25),
        sub("2024010199-周小杰-实验8.pdf", "周小杰 <g@qq.com>", "实验8", 30),       # 学号写错
        sub("报告.pdf", "someone@qq.com", "实验8", 35),                            # 无法识别
    ]
    return students, subs


# ---------------------------------------------------------------- CLI
def main(argv=None):
    p = argparse.ArgumentParser(description="班级实验报告收集助手")
    p.add_argument("--demo", action="store_true", help="离线演示:用模拟数据跑通核对打包,不连邮箱")
    p.add_argument("--roster", help="花名册路径(.csv/.xlsx/.xls)")
    p.add_argument("--keyword", default="实验8", help="搜索关键词,如 实验8")
    p.add_argument("--email", help="QQ 邮箱地址")
    p.add_argument("--days", type=int, default=30, help="搜索最近多少天的邮件(默认30)")
    p.add_argument("--out", default="output", help="输出目录(默认 output)")
    args = p.parse_args(argv)

    if args.demo:
        students, subs = demo_data()
        print(f"[demo] 示例花名册 {len(students)} 人,模拟附件 {len(subs)} 份")
    else:
        if not args.roster or not args.email:
            p.error("真实收集需要 --roster 花名册 和 --email QQ邮箱(或用 --demo 先演示)")
        students = load_roster(args.roster)
        print(f"花名册导入 {len(students)} 人")
        auth = os.environ.get("QQ_MAIL_AUTH_CODE") or getpass.getpass(
            "请输入 QQ 邮箱授权码(不是 QQ 密码,输入不回显、不保存):")
        subs = fetch_from_qq_mail(args.email, auth, args.keyword, days=args.days)
        print(f"邮箱里按关键词「{args.keyword}」找到附件 {len(subs)} 份")

    result = match_submissions(students, subs)
    print()
    print(roster_text(students, result, args.keyword))
    for note in result.duplicates:
        print("重复处理:", note)
    paths = write_outputs(students, result, args.keyword, args.out)
    print("已生成:")
    for path in paths:
        print(" ", path)
    return 0


if __name__ == "__main__":
    sys.exit(main())
