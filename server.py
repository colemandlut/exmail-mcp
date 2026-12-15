#!/usr/bin/env -S uv run --script
# /// script
# requires-python = ">=3.10"
# dependencies = ["mcp>=1.2,<2", "keyring>=24; sys_platform != 'darwin'"]
# ///
"""腾讯企业邮 IMAP MCP 连接器（读取只读 + 草稿箱读写，带本地邮件头缓存）。

一键安装（DeepSeek Harness 和 Codex 都能用）：
  server.py setup --user 你的邮箱地址 [--app auto|dsh|codex|both]
会弹出窗口让本人输入「客户端专用密码」（存进系统的密码管理：macOS 钥匙串 / Windows 凭据管理器），
测试登录，把连接器写进 DeepSeek Harness 和（或）Codex 的配置，并建立最近三个月的本地缓存。可以重复运行。

凭据读取顺序：
  1. 环境变量 EXMAIL_USER / EXMAIL_PASSWORD
  2. macOS 钥匙串：service = "exmail-mcp"，account = EXMAIL_USER
     （security add-generic-password -s exmail-mcp -a 你的邮箱地址 -w）
  3. 其他系统：keyring（Windows 凭据管理器等），service / account 同上

读取类操作都是只读的：以 readonly 方式 SELECT 文件夹，用 BODY.PEEK 读取，
不会把邮件标记为已读，也不会删除或移动任何邮件。
写操作只有草稿箱：create_draft 新建草稿（可带附件、可作为回信并引用原文、自动加署名、
可替换旧草稿），delete_draft 删除草稿。写操作用单独的连接，只能 SELECT / APPEND 草稿箱，
不能发送，也碰不到草稿箱以外的邮件。草稿箱按 \\Drafts 标记或名称 Drafts 识别，可用 EXMAIL_DRAFTS_FOLDER 指定。

为什么要缓存：腾讯企业邮的 IMAP 服务器只认 SINCE/BEFORE 等日期条件，
FROM/TO/SUBJECT/TEXT 会被忽略（直接返回全部邮件），所以只能把邮件头拉到本地再筛。
缓存是 SQLite（默认 ~/.cache/exmail-mcp/<用户>.sqlite3，权限 600），
首次建库建议在终端跑：

  server.py sync                                # INBOX + Sent Messages 的邮件头
  server.py sync --since 2025-11-01 --bodies    # 同时缓存正文（可全文检索）
  server.py sync --folder "其他文件夹/銀行情報"

之后 MCP 的 search_emails 每次只增量同步新邮件，检索是毫秒级。
"""

from __future__ import annotations

import base64
import email
import email.policy
import email.utils
import imaplib
import mimetypes
import os
import json
import re
import shutil
import sqlite3
import subprocess
import sys
import time
from datetime import datetime, timedelta, timezone
from email.header import decode_header
from email.message import EmailMessage
from email.utils import parsedate_to_datetime
from html.parser import HTMLParser
from pathlib import Path

from mcp.server.fastmcp import FastMCP

HOST = os.environ.get("EXMAIL_HOST", "imap.exmail.qq.com")
PORT = int(os.environ.get("EXMAIL_PORT", "993"))
USER = os.environ.get("EXMAIL_USER", "")
KEYCHAIN_SERVICE = "exmail-mcp"
DOWNLOAD_DIR = Path(os.environ.get("EXMAIL_DOWNLOAD_DIR", "~/Downloads/exmail")).expanduser()
CACHE_DB = Path(os.environ.get(
    "EXMAIL_CACHE_DB", f"~/.cache/exmail-mcp/{USER or 'default'}.sqlite3")).expanduser()
DEFAULT_FOLDERS = ["INBOX", "Sent Messages"]
MAX_BODY_CHARS = 20000
CACHED_BODY_CHARS = 30000
HEADER_BATCH = 300
BODY_BATCH = 20
BODY_PREFIX_BYTES = 150000  # 正文只取前 150KB，避免下载大附件

mcp = FastMCP("exmail")


# ---------- 凭据与连接 ----------

def _stored_password(user: str) -> str | None:
    """从系统的密码管理里取密码；没有则返回 None。"""
    if sys.platform == "darwin":
        out = subprocess.run(["security", "find-generic-password", "-s", KEYCHAIN_SERVICE, "-a", user, "-w"],
                             capture_output=True, text=True)
        return out.stdout.strip() if out.returncode == 0 and out.stdout.strip() else None
    try:
        import keyring
        return keyring.get_password(KEYCHAIN_SERVICE, user) or None
    except Exception:
        return None


def _store_password(user: str, pw: str) -> None:
    if sys.platform == "darwin":
        subprocess.run(["security", "add-generic-password", "-U", "-s", KEYCHAIN_SERVICE, "-a", user, "-w", pw],
                       check=True, capture_output=True)
    else:
        import keyring
        keyring.set_password(KEYCHAIN_SERVICE, user, pw)


def _ask_password(user: str, note: str = "") -> str | None:
    """弹出窗口让本人输入密码（输入内容不显示，也不会出现在命令输出里）。取消则返回 None。"""
    text = (note + "\n\n" if note else "") + f"请粘贴 {user} 的「客户端专用密码」\n（在企业邮箱网页的设置里生成，不是网页登录密码）"
    if sys.platform == "darwin":
        script = ('display dialog ' + json.dumps(text, ensure_ascii=False) + ' default answer "" with hidden answer '
                  'buttons {"取消", "确定"} default button "确定" with title "exmail 连接器" giving up after 600')
        out = subprocess.run(["osascript", "-e", script, "-e", "text returned of result"], capture_output=True, text=True)
        return out.stdout.rstrip("\n") or None if out.returncode == 0 else None
    import tkinter
    from tkinter import simpledialog
    root = tkinter.Tk()
    root.withdraw()
    root.attributes("-topmost", True)
    try:
        return simpledialog.askstring("exmail 连接器", text, show="*", parent=root) or None
    finally:
        root.destroy()


def _password() -> str:
    pw = os.environ.get("EXMAIL_PASSWORD") or _stored_password(USER)
    if pw:
        return pw
    raise RuntimeError(
        f"找不到密码：请重新运行 server.py setup --user {USER}，或设置 EXMAIL_PASSWORD"
    )


class _ReadOnlyIMAP(imaplib.IMAP4_SSL):
    """在协议层拦截一切可能改变邮件状态（含已读/未读）的命令。

    只放行白名单命令；SELECT 被禁止（必须用 EXAMINE）；FETCH 只允许 PEEK 形式，
    拒绝会隐式设置 \\Seen 的 BODY[...] 与 RFC822 / RFC822.TEXT。
    """

    _ALLOWED = {"CAPABILITY", "LOGIN", "LOGOUT", "NOOP", "LIST", "EXAMINE", "SEARCH", "FETCH", "UID"}
    _ALLOWED_UID = {"SEARCH", "FETCH"}
    _SETS_SEEN = re.compile(r"(?<!\.)\bBODY\[|\bRFC822(?!\.SIZE|\.HEADER)\b", re.I)

    def _command(self, name, *args):
        name = name.upper()
        if name not in self._ALLOWED:
            raise RuntimeError(f"只读模式：拒绝 IMAP 命令 {name}")
        sub = name
        if name == "UID":
            sub = str(args[0]).upper() if args else ""
            if sub not in self._ALLOWED_UID:
                raise RuntimeError(f"只读模式：拒绝 IMAP 命令 UID {sub}")
        if sub == "FETCH":
            spec = " ".join(a if isinstance(a, str) else a.decode() for a in args)
            if self._SETS_SEEN.search(spec):
                raise RuntimeError(f"只读模式：拒绝会标记已读的 FETCH {spec}")
        return super()._command(name, *args)


class _DraftIMAP(imaplib.IMAP4_SSL):
    """草稿箱专用连接：只能对草稿箱 APPEND / SELECT，以及在选中草稿箱后标记删除、清除草稿。

    drafts 确定之前不允许任何写操作；SELECT 也只允许草稿箱，因此 STORE / EXPUNGE
    只可能作用于草稿箱里的邮件，碰不到收件箱、已发送等其他文件夹。
    """

    _ALLOWED = {"CAPABILITY", "LOGIN", "LOGOUT", "NOOP", "LIST", "APPEND", "SELECT", "UID", "EXPUNGE", "CLOSE"}
    _ALLOWED_UID = {"FETCH", "SEARCH", "STORE", "EXPUNGE"}
    drafts: str | None = None  # 草稿箱的 IMAP 原始路径（带引号），确定之后才允许 APPEND / SELECT
    selected: bool = False

    def _command(self, name, *args):
        name = name.upper()
        if name not in self._ALLOWED:
            raise RuntimeError(f"草稿模式：拒绝 IMAP 命令 {name}")
        if name in ("APPEND", "SELECT"):
            if self.drafts is None or not args or args[0] != self.drafts:
                raise RuntimeError("草稿模式：只允许操作草稿箱")
            if name == "SELECT":
                self.selected = True
        if name in ("UID", "EXPUNGE", "CLOSE"):
            if not self.selected:
                raise RuntimeError("草稿模式：必须先选中草稿箱")
            if name == "UID" and (str(args[0]).upper() if args else "") not in self._ALLOWED_UID:
                raise RuntimeError(f"草稿模式：拒绝 IMAP 命令 UID {args[0] if args else ''}")
        return super()._command(name, *args)


def _connect(cls: type[imaplib.IMAP4_SSL] = _ReadOnlyIMAP) -> imaplib.IMAP4_SSL:
    if not USER:
        raise RuntimeError("未设置 EXMAIL_USER")
    conn = cls(HOST, PORT, timeout=30)
    conn.login(USER, _password())
    return conn


# ---------- IMAP 修改版 UTF-7 文件夹名编解码 ----------

def _utf7_decode(s: str) -> str:
    def repl(m: re.Match) -> str:
        chunk = m.group(1)
        if chunk == "":
            return "&"
        b64 = chunk.replace(",", "/")
        b64 += "=" * (-len(b64) % 4)
        return base64.b64decode(b64).decode("utf-16-be")
    return re.sub(r"&([^-]*)-", repl, s)


def _utf7_encode(s: str) -> str:
    out, buf = [], []

    def flush():
        if buf:
            raw = "".join(buf).encode("utf-16-be")
            out.append("&" + base64.b64encode(raw).decode().rstrip("=").replace("/", ",") + "-")
            buf.clear()

    for ch in s:
        if 0x20 <= ord(ch) <= 0x7E:
            flush()
            out.append("&-" if ch == "&" else ch)
        else:
            buf.append(ch)
    flush()
    return "".join(out)


def _select(conn: imaplib.IMAP4_SSL, folder: str) -> int | None:
    """以只读方式打开文件夹，返回 UIDVALIDITY。"""
    typ, data = conn.select('"' + _utf7_encode(folder).replace('"', '\\"') + '"', readonly=True)
    if typ != "OK":
        raise RuntimeError(f"无法打开文件夹 {folder!r}: {data}")
    _, v = conn.response("UIDVALIDITY")
    try:
        return int(v[0]) if v and v[0] else None
    except (TypeError, ValueError):
        return None


# ---------- 邮件解析 ----------

# 声明的字符集常是实际字符集的子集：gb2312 邮件里夹 GBK 字，iso-2022-jp 邮件里夹 ㈱ 等 NEC 特殊字
_CHARSET_ALIASES = {"gb2312": "gb18030", "gbk": "gb18030", "x-gbk": "gb18030", "euc-cn": "gb18030",
                    "shift_jis": "cp932", "shift-jis": "cp932", "sjis": "cp932", "x-sjis": "cp932",
                    "euc-jp": "euc_jis_2004", "ks_c_5601-1987": "cp949", "euc-kr": "cp949"}


def _iso2022jp(data: bytes) -> str:
    """把 ISO-2022-JP 转成 CP932 再解码，这样 ㈱、①、髙 等扩展字也能还原。"""
    out, mode, i = bytearray(), "ascii", 0
    while i < len(data):
        if data[i] == 0x1B:
            seq = data[i + 1:i + 3]
            if seq in (b"$B", b"$@"):
                mode = "jis"
            elif seq == b"(I":
                mode = "kana"
            elif seq[:1] == b"(":
                mode = "ascii"
            i += 3
            continue
        b = data[i]
        if mode == "jis" and b > 0x20 and i + 1 < len(data) and data[i + 1] > 0x20:
            c1, c2 = b, data[i + 1]
            s1 = ((c1 + 1) >> 1) + (0x70 if c1 <= 0x5E else 0xB0)
            s2 = c2 + (0x1F if c1 & 1 else 0x7E)
            if c1 & 1 and s2 >= 0x7F:
                s2 += 1
            out += bytes((s1, s2))
            i += 2
            continue
        out.append(b + 0x80 if mode == "kana" and 0x21 <= b <= 0x5F else b)
        i += 1
    return out.decode("cp932", errors="replace")


def _decode_bytes(data: bytes, charset: str | None) -> str:
    cs = (charset or "").strip().strip('"').lower()
    if cs.startswith("iso-2022-jp") or (not cs and b"\x1b$B" in data):
        return _iso2022jp(data)
    for c in (_CHARSET_ALIASES.get(cs, cs or "utf-8"), "utf-8", "gb18030"):
        try:
            return data.decode(c)
        except (LookupError, UnicodeDecodeError):
            continue
    return data.decode("utf-8", errors="replace")


def _h(value) -> str:
    if value is None:
        return ""
    try:
        parts = decode_header(str(value).replace("\r\n", "").replace("\n", ""))
    except Exception:
        return str(value)
    return "".join(_decode_bytes(b, c) if isinstance(b, bytes) else b for b, c in parts).strip()


class _HTMLText(HTMLParser):
    def __init__(self):
        super().__init__()
        self.parts: list[str] = []
        self._skip = 0

    def handle_starttag(self, tag, attrs):
        if tag in ("script", "style"):
            self._skip += 1
        elif tag in ("br", "p", "div", "tr", "li", "h1", "h2", "h3"):
            self.parts.append("\n")

    def handle_endtag(self, tag):
        if tag in ("script", "style") and self._skip:
            self._skip -= 1

    def handle_data(self, data):
        if not self._skip:
            self.parts.append(data)


def _html_to_text(html: str) -> str:
    p = _HTMLText()
    p.feed(html)
    text = "".join(p.parts)
    return re.sub(r"\n\s*\n\s*\n+", "\n\n", text).strip()


def _decode_part(part) -> str:
    try:
        payload = part.get_payload(decode=True) or b""
    except Exception:
        return ""
    return _decode_bytes(payload, part.get_content_charset())


def _body_and_attachments(msg) -> tuple[str, list[dict]]:
    plain, html, atts = [], [], []
    for part in msg.walk():
        if part.is_multipart():
            continue
        disp = str(part.get("Content-Disposition") or "").lower()
        filename = part.get_filename()
        if filename or "attachment" in disp:
            payload = part.get_payload(decode=True) or b""
            atts.append({"filename": _h(filename) or "(未命名)", "type": part.get_content_type(), "size": len(payload)})
            continue
        ctype = part.get_content_type()
        if ctype == "text/plain":
            plain.append(_decode_part(part))
        elif ctype == "text/html":
            html.append(_decode_part(part))
    body = "\n".join(plain).strip() or _html_to_text("\n".join(html))
    return body, atts


def _fetch_raw(conn, uid: str, spec: str) -> bytes | None:
    typ, data = conn.uid("FETCH", uid, f"({spec})")
    if typ != "OK":
        return None
    for item in data:
        if isinstance(item, tuple):
            return item[1]
    return None


def _imap_date(d: str) -> str:
    return datetime.strptime(d, "%Y-%m-%d").strftime("%d-%b-%Y")


def _iso_date(date_header: str, internaldate: str = "") -> str:
    """返回 UTC ISO 时间串，便于排序和按日期过滤。优先用 INTERNALDATE（服务器收信时间）。"""
    if internaldate:
        try:
            return datetime.strptime(internaldate, "%d-%b-%Y %H:%M:%S %z").astimezone(timezone.utc).strftime("%Y-%m-%dT%H:%M:%S")
        except ValueError:
            pass
    try:
        dt = parsedate_to_datetime(date_header)
        if dt.tzinfo is None:
            dt = dt.replace(tzinfo=timezone.utc)
        return dt.astimezone(timezone.utc).strftime("%Y-%m-%dT%H:%M:%S")
    except Exception:
        return ""


# ---------- FETCH 响应解析 ----------

_MSG_START = re.compile(rb"^\d+ \(")
# 腾讯企业邮客户端粘贴进正文的内嵌图片，名字形如 3C1B4AAE@C333B512.9E48C86A0000
_INLINE_IMG = re.compile(r"^[0-9A-F]{8}@[0-9A-F]{8}\.[0-9A-F]+(\.\w+)?$")


def _split_fetch(data) -> list[tuple[bytes, list[tuple[bytes, bytes]]]]:
    """把 imaplib 的 FETCH 响应按邮件分组。

    返回 [(meta, [(literal 前的前缀, literal 内容), ...]), ...]。
    meta 是该邮件全部非 literal 文本拼接（含 UID、INTERNALDATE、BODYSTRUCTURE），
    BODYSTRUCTURE 里以 literal 形式出现的文件名会被还原成带引号的字符串。
    """
    out: list[list] = []
    for item in data or []:
        if isinstance(item, tuple):
            pre, lit = item[0], item[1]
            if _MSG_START.match(pre) or not out:
                out.append([b"", []])
            out[-1][1].append((pre, lit))
            out[-1][0] += pre
            if not re.search(rb"BODY\[[^\]]*\](<\d+>)? \{\d+\}$", pre):
                out[-1][0] = re.sub(rb"\{\d+\}$", b"", out[-1][0]) + b'"' + lit.replace(b'"', b"'") + b'"'
        elif isinstance(item, bytes):
            if _MSG_START.match(item):
                out.append([item, []])
            elif out:
                out[-1][0] += item
    return [(m, lits) for m, lits in out]


def _literal_for(lits, key: bytes) -> bytes:
    for pre, lit in lits:
        if key in pre.upper():
            return lit
    return b""


def _attachment_names(meta: bytes) -> list[str]:
    s = meta.decode(errors="replace")
    names = re.findall(r'"(?:NAME|FILENAME)\*?"\s+"([^"]+)"', s, re.I)
    out = []
    for n in names:
        if n.lower().startswith(("utf-8''", "gbk''", "gb2312''", "iso-2022-jp''", "shift_jis''")):
            from urllib.parse import unquote
            enc, _, val = n.partition("''")
            try:
                n = unquote(val, encoding=enc)
            except LookupError:
                n = unquote(val)
        n = _h(n)
        if n and n not in out:
            out.append(n)
    # 腾讯企业邮会截断 Content-Type 的 name 参数，Content-Disposition 的 filename 才完整；
    # 同一附件两者都在时只保留完整的那个
    return [n for n in out if not any(m != n and m.startswith(n) for m in out)]


# ---------- 本地缓存 ----------

_SCHEMA = """
CREATE TABLE IF NOT EXISTS folders (
    folder TEXT PRIMARY KEY, uidvalidity INTEGER, synced_at TEXT
);
CREATE TABLE IF NOT EXISTS headers (
    folder TEXT, uid INTEGER, date TEXT, sender TEXT, recipients TEXT, cc TEXT,
    subject TEXT, attachments TEXT, size INTEGER, message_id TEXT,
    PRIMARY KEY (folder, uid)
);
CREATE INDEX IF NOT EXISTS idx_headers_date ON headers(folder, date);
CREATE TABLE IF NOT EXISTS bodies (
    folder TEXT, uid INTEGER, body TEXT, PRIMARY KEY (folder, uid)
);
"""


def _db() -> sqlite3.Connection:
    CACHE_DB.parent.mkdir(parents=True, exist_ok=True)
    new = not CACHE_DB.exists()
    db = sqlite3.connect(CACHE_DB, timeout=30)
    if new:
        os.chmod(CACHE_DB, 0o600)
    db.execute("PRAGMA journal_mode=WAL")
    db.executescript(_SCHEMA)
    return db


class _Session:
    """带自动重连的 IMAP 会话：网络抖动或超时后重新登录并重新打开当前文件夹。"""

    def __init__(self):
        self.conn = None
        self.folder = None

    def open(self, folder: str) -> int | None:
        self.folder = folder
        if self.conn is None:
            self.conn = _connect()
        return _select(self.conn, folder)

    def uid(self, *args, retries: int = 3):
        for attempt in range(retries):
            try:
                if self.conn is None:
                    self.conn = _connect()
                    _select(self.conn, self.folder)
                return self.conn.uid(*args)
            except (imaplib.IMAP4.abort, OSError, TimeoutError):
                self.close()
                if attempt == retries - 1:
                    raise
                time.sleep(5 * (attempt + 1))

    def close(self):
        if self.conn is not None:
            try:
                self.conn.logout()
            except Exception:
                pass
            self.conn = None


def _sync_folder(db, sess: _Session, folder: str, since: str = "", bodies: bool = False,
                 deadline: float | None = None, log=None, new_only: bool = False) -> dict:
    """增量同步一个文件夹的邮件头（及可选正文）到本地缓存。超过 deadline 时提前返回。

    new_only: 只拉比缓存中最大 UID 更新的邮件（检索前的快速同步用），不回填历史。
    """
    hb, bb = (100, 10) if deadline else (HEADER_BATCH, BODY_BATCH)
    validity = sess.open(folder)
    row = db.execute("SELECT uidvalidity FROM folders WHERE folder=?", (folder,)).fetchone()
    if row and validity and row[0] != validity:
        db.execute("DELETE FROM headers WHERE folder=?", (folder,))
        db.execute("DELETE FROM bodies WHERE folder=?", (folder,))
    db.execute("INSERT OR REPLACE INTO folders VALUES (?,?,?)",
               (folder, validity, datetime.now().isoformat(timespec="seconds")))
    db.commit()

    typ, data = sess.uid("SEARCH", *(["SINCE", _imap_date(since)] if since else ["ALL"]))
    if typ != "OK":
        raise RuntimeError(f"搜索失败: {data}")
    server_uids = [int(u) for u in (data[0] or b"").split()]
    cached = {u for (u,) in db.execute("SELECT uid FROM headers WHERE folder=?", (folder,))}

    # 服务器上已不存在的邮件（被删除/移动）从缓存中去掉
    if server_uids:
        lo, present = min(server_uids), set(server_uids)
        gone = [u for u in cached if u >= lo and u not in present]
        if gone:
            db.executemany("DELETE FROM headers WHERE folder=? AND uid=?", [(folder, u) for u in gone])
            db.executemany("DELETE FROM bodies WHERE folder=? AND uid=?", [(folder, u) for u in gone])
            db.commit()

    # 新邮件优先：从大 UID 往小 UID 拉，被 deadline 打断时最新的邮件已经在缓存里
    top = max(cached) if (new_only and cached) else 0
    missing = sorted((u for u in server_uids if u not in cached and u > top), reverse=True)
    stats = {"folder": folder, "on_server": len(server_uids), "new_headers": 0,
             "remaining_headers": len(missing), "new_bodies": 0, "remaining_bodies": 0, "complete": False}

    for i in range(0, len(missing), hb):
        if deadline and time.time() > deadline:
            return stats
        chunk = missing[i:i + hb]
        typ, data = sess.uid(
            "FETCH", ",".join(map(str, chunk)),
            "(UID INTERNALDATE RFC822.SIZE BODYSTRUCTURE "
            "BODY.PEEK[HEADER.FIELDS (FROM TO CC SUBJECT DATE MESSAGE-ID)])")
        rows = []
        for meta, lits in _split_fetch(data):
            m_uid = re.search(rb"UID (\d+)", meta)
            if not m_uid:
                continue
            hdr = email.message_from_bytes(_literal_for(lits, b"HEADER.FIELDS"))
            m_int = re.search(rb'INTERNALDATE "([^"]+)"', meta)
            m_size = re.search(rb"RFC822\.SIZE (\d+)", meta)
            rows.append((
                folder, int(m_uid.group(1)),
                _iso_date(hdr.get("Date", ""), m_int.group(1).decode() if m_int else ""),
                _h(hdr.get("From")), _h(hdr.get("To")), _h(hdr.get("Cc")), _h(hdr.get("Subject")),
                "\n".join(_attachment_names(meta)),
                int(m_size.group(1)) if m_size else None,
                (hdr.get("Message-ID") or "").strip(),
            ))
        db.executemany("INSERT OR REPLACE INTO headers VALUES (?,?,?,?,?,?,?,?,?,?)", rows)
        db.commit()
        stats["new_headers"] += len(rows)
        stats["remaining_headers"] = max(0, len(missing) - i - len(chunk))
        if log:
            log(f"{folder}: 邮件头 {stats['new_headers']}/{len(missing)}")

    if bodies:
        q = "SELECT h.uid FROM headers h LEFT JOIN bodies b ON b.folder=h.folder AND b.uid=h.uid " \
            "WHERE h.folder=? AND b.uid IS NULL"
        args: list = [folder]
        if since:
            q += " AND h.date >= ?"
            args.append(since)
        todo = [u for (u,) in db.execute(q + " ORDER BY h.uid DESC", args)]
        stats["remaining_bodies"] = len(todo)
        for i in range(0, len(todo), bb):
            if deadline and time.time() > deadline:
                return stats
            chunk = todo[i:i + bb]
            typ, data = sess.uid(
                "FETCH", ",".join(map(str, chunk)),
                f"(UID BODY.PEEK[HEADER] BODY.PEEK[TEXT]<0.{BODY_PREFIX_BYTES}>)")
            rows = []
            for meta, lits in _split_fetch(data):
                m_uid = re.search(rb"UID (\d+)", meta)
                if not m_uid:
                    continue
                raw = _literal_for(lits, b"[HEADER]") + _literal_for(lits, b"[TEXT]")
                try:
                    body, _ = _body_and_attachments(email.message_from_bytes(raw, policy=email.policy.compat32))
                except Exception:
                    body = ""
                rows.append((folder, int(m_uid.group(1)), body[:CACHED_BODY_CHARS]))
            db.executemany("INSERT OR REPLACE INTO bodies VALUES (?,?,?)", rows)
            db.commit()
            stats["new_bodies"] += len(rows)
            stats["remaining_bodies"] = max(0, len(todo) - i - len(chunk))
            if log:
                log(f"{folder}: 正文 {stats['new_bodies']}/{len(todo)}")

    stats["complete"] = True
    return stats


def _sync(folders: list[str], since: str = "", bodies: bool = False,
          max_seconds: float | None = None, log=None, new_only: bool = False) -> list[dict]:
    deadline = time.time() + max_seconds if max_seconds else None
    db, sess = _db(), _Session()
    try:
        return [_sync_folder(db, sess, f, since, bodies, deadline, log, new_only) for f in folders]
    finally:
        sess.close()
        db.close()


def _list_folders(conn) -> list[str]:
    typ, data = conn.list()
    folders = []
    for line in data or []:
        s = line.decode(errors="replace")
        m = re.search(r'\) "[^"]*" (.+)$', s)
        if m:
            folders.append(_utf7_decode(m.group(1).strip().strip('"')))
    return folders


def _drafts_folder(conn) -> str:
    """找到唯一的草稿箱，返回 IMAP 原始路径（修改版 UTF-7，不带引号）。"""
    configured = os.environ.get("EXMAIL_DRAFTS_FOLDER", "")
    found, named = [], []
    for line in conn.list()[1] or []:
        m = re.search(r'^\(([^)]*)\) "[^"]*" (.+)$', line.decode(errors="replace"))
        if not m:
            continue
        flags, path = m.group(1).lower().split(), m.group(2).strip().strip('"')
        if (_utf7_decode(path) == configured) if configured else ("\\drafts" in flags):
            found.append(path)
        elif path == "Drafts":
            named.append(path)
    if not found and not configured:
        found = named  # 腾讯企业邮不返回 \\Drafts 标记，草稿箱固定叫 Drafts
    if len(found) != 1:
        raise RuntimeError("无法唯一确定草稿箱：请用 EXMAIL_DRAFTS_FOLDER 指定 list_folders 里的草稿箱名称")
    return found[0]


SIGNATURE_FILE = os.environ.get("EXMAIL_SIGNATURE_FILE", "")
SIGNATURE_DEFAULT = Path("~/.config/exmail-mcp/signature.txt").expanduser()
SIGNATURE_PY = Path(os.environ.get("EXMAIL_SIGNATURE_PY", "~/Developer/exmail-mcp/send_mail.py")).expanduser()
FROM_NAME = os.environ.get("EXMAIL_FROM_NAME", "")
MAX_ATTACH_BYTES = 40 * 1024 * 1024
JST = timezone(timedelta(hours=9))


def _signature() -> str:
    """署名：依次找 EXMAIL_SIGNATURE_FILE、~/.config/exmail-mcp/signature.txt（都是纯文本）、
    EXMAIL_SIGNATURE_PY 里的 SIG 常量；都没有就不加署名。"""
    for f in (Path(SIGNATURE_FILE).expanduser() if SIGNATURE_FILE else None, SIGNATURE_DEFAULT):
        if f and f.is_file():
            return f.read_text(encoding="utf-8")
    if SIGNATURE_FILE:
        raise RuntimeError(f"EXMAIL_SIGNATURE_FILE 指定的署名文件不存在：{SIGNATURE_FILE}")
    if SIGNATURE_PY.is_file():
        src = SIGNATURE_PY.read_text(encoding="utf-8")
        if 'SIG = """' in src:
            return src.split('SIG = """', 1)[1].split('"""', 1)[0]
    return ""


def _original(uid: str, folder: str) -> dict:
    """读取被回复的原邮件（只读连接，不标记已读）。"""
    conn = _connect()
    try:
        _select(conn, folder)
        raw = _fetch_raw(conn, uid, "BODY.PEEK[]")
    finally:
        conn.logout()
    if raw is None:
        raise RuntimeError(f"找不到被回复的邮件 {folder} uid={uid}")
    msg = email.message_from_bytes(raw, policy=email.policy.compat32)
    body, _ = _body_and_attachments(msg)
    try:
        sent = parsedate_to_datetime(msg.get("Date", "")).astimezone(JST).strftime("%Y-%m-%d %H:%M")
    except Exception:
        sent = msg.get("Date", "")
    return {"from": _h(msg.get("From")), "to": _h(msg.get("To")), "cc": _h(msg.get("Cc")),
            "subject": _h(msg.get("Subject")), "sent": sent, "body": body,
            "message_id": (msg.get("Message-ID") or "").strip(),
            "references": " ".join((msg.get("References") or "").split())}


def _quote(orig: dict, cut: str, max_chars: int) -> str:
    body = orig["body"].replace("\r\n", "\n")
    if cut and cut in body:
        body = body.split(cut, 1)[0]
    body = body.strip()
    if max_chars and len(body) > max_chars:
        body = body[:max_chars].rstrip() + "\n…（以下省略）"
    head = (f"------------------ 原始邮件 ------------------\nFrom: {orig['from']}\n"
            f"Sent: {orig['sent']}\nSubject: {orig['subject']}\n\n")
    return head + "\n".join("> " + line for line in body.splitlines())


def _build_draft(to: list[str], subject: str, body: str, cc: list[str], bcc: list[str],
                 attachments: list[str] | None = None, in_reply_to: str = "",
                 references: str = "") -> EmailMessage:
    if not to:
        raise ValueError("至少要有一个收件人")
    if any(c in v for v in [subject, *to, *cc, *bcc] for c in "\r\n"):
        raise ValueError("收件人和主题里不能有换行")
    msg = EmailMessage(policy=email.policy.SMTP)
    msg["From"] = email.utils.formataddr((FROM_NAME, USER)) if FROM_NAME else USER
    for name, addrs in (("To", to), ("Cc", cc), ("Bcc", bcc)):
        if addrs:
            msg[name] = ", ".join(addrs)
            for a in msg[name].addresses:
                if not re.fullmatch(r"[^@\s]+@[^@\s]+\.[^@\s]+", a.addr_spec):
                    raise ValueError(f"{name} 里的地址格式不对：{a.addr_spec or addrs}")
    msg["Subject"] = subject
    msg["Date"] = email.utils.localtime()
    msg["Message-ID"] = email.utils.make_msgid(domain=USER.rpartition("@")[2] or None)
    if in_reply_to:
        msg["In-Reply-To"] = in_reply_to
        msg["References"] = " ".join(x for x in (references, in_reply_to) if x)
    msg.set_content(body, charset="utf-8", cte="base64")
    total = 0
    for p in attachments or []:
        path = Path(p).expanduser()
        if not path.is_file():
            raise ValueError(f"附件不存在：{p}")
        data = path.read_bytes()
        total += len(data)
        if total > MAX_ATTACH_BYTES:
            raise ValueError(f"附件合计超过 {MAX_ATTACH_BYTES // 1024 // 1024}MB")
        ctype = mimetypes.guess_type(path.name)[0] or "application/octet-stream"
        maintype, subtype = ctype.split("/", 1)
        msg.add_attachment(data, maintype=maintype, subtype=subtype, filename=path.name)
    return msg


def _drafts_conn() -> imaplib.IMAP4_SSL:
    conn = _connect(_DraftIMAP)
    path = _drafts_folder(conn)
    conn.drafts = '"' + path.replace("\\", "\\\\").replace('"', '\\"') + '"'
    conn.drafts_name = _utf7_decode(path)
    return conn


def _draft_summary(conn, uids: list[str]) -> list[dict]:
    """草稿的 UID / 日期 / 收件人 / 主题（BODY.PEEK，不改标记）。"""
    if not uids:
        return []
    typ, data = conn.uid("FETCH", ",".join(uids),
                         "(UID BODY.PEEK[HEADER.FIELDS (DATE TO CC SUBJECT)])")
    out = []
    for item in data or []:
        if not isinstance(item, tuple):
            continue
        meta = item[0].decode(errors="replace")
        m = re.search(r"UID (\d+)", meta)
        h = email.message_from_bytes(item[1])
        out.append({"uid": m.group(1) if m else "", "date": h.get("Date", ""),
                    "to": _h(h.get("To")), "cc": _h(h.get("Cc")), "subject": _h(h.get("Subject"))})
    return out


def _delete_drafts(conn, uids: list[str]) -> list[str]:
    """把草稿箱里的指定 UID 标记删除并清除；调用前必须已 SELECT 草稿箱。返回实际删除的 UID。"""
    uids = [u for u in uids if re.fullmatch(r"\d+", u)]
    todo = [u for u in uids if u in {d["uid"] for d in _draft_summary(conn, uids)}]
    if not todo:
        return []
    uidplus = "UIDPLUS" in {c.upper() for c in conn.capabilities}
    for u in todo:  # 腾讯企业邮的 UID EXPUNGE 一次只清除列表里的第一封，所以逐封来
        conn.uid("STORE", u, "+FLAGS", r"(\Deleted)")
        if uidplus:
            conn.uid("EXPUNGE", u)
    if not uidplus:
        conn.expunge()
    left = {d["uid"] for d in _draft_summary(conn, todo)}  # 以服务器上的实际结果为准
    return [u for u in todo if u not in left]


# ---------- MCP 工具 ----------

@mcp.tool()
def list_folders() -> list[str]:
    """列出邮箱中的所有文件夹（已解码为中文名）。"""
    conn = _connect()
    try:
        return _list_folders(conn)
    finally:
        conn.logout()


@mcp.tool()
def search_emails(
    folder: str = "INBOX",
    sender: str = "",
    recipient: str = "",
    party: str = "",
    subject: str = "",
    attachment: str = "",
    body: str = "",
    has_attachment: bool = False,
    since: str = "",
    before: str = "",
    limit: int = 30,
    sync: bool = True,
) -> dict:
    """在本地缓存中搜索邮件，按时间倒序返回摘要（uid/日期/发件人/收件人/抄送/主题/附件名）。

    folder: 文件夹名，如 INBOX、"Sent Messages"；传 "*" 搜索所有已缓存的文件夹
    sender / recipient: 发件人 / 收件人(To+Cc) 关键词（名字或邮箱，子串匹配）
    party: 发件人、收件人、抄送任一包含即可（找“和某人的往来”时用）
    subject / attachment: 主题 / 附件文件名关键词
    body: 正文关键词——只对已缓存正文的邮件有效（先用 sync_cache(bodies=True) 建正文缓存）
    多个条件同时给出时取交集；同一字段内用空格分隔多个词表示“都要包含”。
    since / before: 日期 YYYY-MM-DD
    sync: 先增量同步新邮件（最多约 25 秒）；缓存没建好时返回结果会提示剩余数量
    """
    limit = max(1, min(limit, 500))
    sync_info = None
    if sync and folder != "*":
        sync_info = _sync([folder], max_seconds=20, new_only=True)[0]

    db = _db()
    try:
        q = "SELECT h.folder, h.uid, h.date, h.sender, h.recipients, h.cc, h.subject, h.attachments " \
            "FROM headers h LEFT JOIN bodies b ON b.folder=h.folder AND b.uid=h.uid WHERE 1=1"
        args: list = []
        if folder != "*":
            q += " AND h.folder=?"
            args.append(folder)

        def like(cols: list[str], value: str):
            nonlocal q
            for word in value.split():
                q += " AND (" + " OR ".join(f"instr(lower({c}), lower(?))>0" for c in cols) + ")"
                args.extend([word] * len(cols))

        like(["h.sender"], sender)
        like(["h.recipients", "h.cc"], recipient)
        like(["h.sender", "h.recipients", "h.cc"], party)
        like(["h.subject"], subject)
        like(["h.attachments"], attachment)
        like(["b.body"], body)
        if has_attachment:
            q += " AND h.attachments != ''"
        if since:
            q += " AND h.date >= ?"
            args.append(since)
        if before:
            q += " AND h.date < ?"
            args.append(before)
        q += " ORDER BY h.date DESC LIMIT ?"
        args.append(limit)
        rows = db.execute(q, args).fetchall()
        body_cached = None
        if body:
            body_cached = db.execute(
                "SELECT count(*) FROM bodies" + (" WHERE folder=?" if folder != "*" else ""),
                ([folder] if folder != "*" else [])).fetchone()[0]
    finally:
        db.close()

    results = []
    for r in rows:
        names = [a for a in (r[7] or "").split("\n") if a]
        files = [a for a in names if not _INLINE_IMG.match(a)]
        item = {"folder": r[0], "uid": str(r[1]), "date_utc": r[2], "from": r[3], "to": r[4], "cc": r[5],
                "subject": r[6], "attachments": files}
        if len(files) < len(names):
            item["inline_images"] = len(names) - len(files)
        results.append(item)
    out: dict = {"results": results}
    if sync_info and not sync_info["complete"]:
        out["warning"] = (f"新邮件尚未同步完：{folder} 还有 {sync_info['remaining_headers']} 封，"
                          "结果可能不全。请再次调用 sync_cache，或在终端运行 server.py sync。")
    db = _db()
    try:
        oldest = db.execute("SELECT min(date) FROM headers WHERE folder=?", (folder,)).fetchone()[0] \
            if folder != "*" else None
    finally:
        db.close()
    if oldest and (not since or since < oldest[:10]):
        out["cache_covers_since_utc"] = oldest
    if body_cached is not None:
        out["body_index_size"] = body_cached
    return out


@mcp.tool()
def sync_cache(folders: list[str] | None = None, since: str = "", bodies: bool = False,
               max_seconds: int = 50) -> list[dict]:
    """把邮件头（以及可选的正文前 150KB）增量同步到本地缓存，新邮件优先。

    folders: 默认 ["INBOX", "Sent Messages"]
    since: 只同步该日期(YYYY-MM-DD)之后的邮件；建正文缓存时强烈建议指定
    bodies: 同时缓存正文，之后 search_emails(body=...) 才能全文检索
    max_seconds: 单次调用的时间上限，超时后返回进度，可反复调用继续。
    大量首次同步建议在终端运行：server.py sync --since 2025-11-01 --bodies
    """
    return _sync(folders or DEFAULT_FOLDERS, since=since, bodies=bodies,
                 max_seconds=max(5, min(max_seconds, 300)))


@mcp.tool()
def cache_status() -> dict:
    """查看本地缓存状态：各文件夹已缓存的邮件头/正文数量、日期范围、上次同步时间。"""
    db = _db()
    try:
        rows = db.execute(
            "SELECT f.folder, f.synced_at, count(h.uid), min(h.date), max(h.date), "
            "(SELECT count(*) FROM bodies b WHERE b.folder=f.folder) "
            "FROM folders f LEFT JOIN headers h ON h.folder=f.folder GROUP BY f.folder").fetchall()
    finally:
        db.close()
    return {"db": str(CACHE_DB), "folders": [
        {"folder": r[0], "synced_at": r[1], "headers": r[2], "oldest_utc": r[3], "newest_utc": r[4], "bodies": r[5]}
        for r in rows]}


@mcp.tool()
def read_email(uid: str, folder: str = "INBOX", include_headers: bool = False) -> dict:
    """读取一封邮件的完整内容（正文转为纯文本，列出附件），不会标记为已读。

    include_headers: 为 true 时附带 Received / 认证结果等邮件头，用于判断来源或钓鱼。
    """
    conn = _connect()
    try:
        _select(conn, folder)
        raw = _fetch_raw(conn, uid, "BODY.PEEK[]")
        if raw is None:
            raise RuntimeError(f"找不到 uid={uid} 的邮件")
        msg = email.message_from_bytes(raw, policy=email.policy.compat32)
        body, atts = _body_and_attachments(msg)
        truncated = len(body) > MAX_BODY_CHARS
        result = {
            "uid": uid,
            "folder": folder,
            "date": msg.get("Date", ""),
            "from": _h(msg.get("From")),
            "to": _h(msg.get("To")),
            "cc": _h(msg.get("Cc")),
            "reply_to": _h(msg.get("Reply-To")),
            "subject": _h(msg.get("Subject")),
            "message_id": msg.get("Message-ID", ""),
            "body": body[:MAX_BODY_CHARS] + ("\n…（正文过长已截断）" if truncated else ""),
            "attachments": atts,
        }
        if include_headers:
            keep = ("received", "authentication-results", "received-spf", "dkim-signature",
                    "return-path", "x-originating-ip", "x-mailer")
            result["headers"] = [f"{k}: {_h(v)}" for k, v in msg.items() if k.lower() in keep]
        return result
    finally:
        conn.logout()


@mcp.tool()
def save_attachment(uid: str, filename: str, folder: str = "INBOX") -> str:
    """把指定邮件的附件保存到本地下载目录（默认 ~/Downloads/exmail），返回保存路径。"""
    conn = _connect()
    try:
        _select(conn, folder)
        raw = _fetch_raw(conn, uid, "BODY.PEEK[]")
        if raw is None:
            raise RuntimeError(f"找不到 uid={uid} 的邮件")
        msg = email.message_from_bytes(raw)
        for part in msg.walk():
            if _h(part.get_filename()) == filename:
                DOWNLOAD_DIR.mkdir(parents=True, exist_ok=True)
                safe = re.sub(r'[/\\:\0]', "_", filename)
                path = DOWNLOAD_DIR / f"{uid}_{safe}"
                path.write_bytes(part.get_payload(decode=True) or b"")
                return str(path)
        raise RuntimeError(f"邮件 {uid} 中没有名为 {filename!r} 的附件")
    finally:
        conn.logout()


@mcp.tool()
def create_draft(to: list[str], subject: str = "", body: str = "",
                 cc: list[str] | None = None, bcc: list[str] | None = None,
                 attachments: list[str] | None = None,
                 reply_to_uid: str = "", reply_folder: str = "INBOX",
                 quote_original: bool = True, quote_cut: str = "", quote_max_chars: int = 8000,
                 signature: bool = True, replace_uid: str = "") -> dict:
    """在草稿箱新建一封纯文本草稿（可带附件、可作为回信）。只保存，不发送；由用户自己检查后发送。

    to / cc / bcc: 邮箱地址列表，可写成 "名字 <a@example.com>"。
    body: 正文，写到结尾问候为止；signature=true 时自动在后面加署名
          （署名放在 ~/.config/exmail-mcp/signature.txt，或用 EXMAIL_SIGNATURE_FILE 指定；没有署名文件就不加）。
    attachments: 本地文件的绝对路径列表（图片、PDF、Excel 等都行），合计不超过 40MB。
    reply_to_uid / reply_folder: 回复某封邮件时填。会设置 In-Reply-To / References 接上原线程；
          subject 留空则用「Re: 原主题」；quote_original=true 时在署名后附上
          「------------------ 原始邮件 ------------------」和以 "> " 引用的原文。
    quote_cut: 原文里从这段文字开始的部分不引用（用来去掉更早的层层引用），
          例如 "田中 健一<tanaka@example.co.jp> に"；quote_max_chars 限制引用长度（0 为不限）。
    replace_uid: 要替换的旧草稿 UID。先确认它还在草稿箱（不在则报错、不新建，可能已被发出），
          新草稿存好后再删掉旧的。
    每次调用都会新增一封；报超时错误时先用 list_drafts 确认，不要直接重试。
    """
    orig = _original(reply_to_uid, reply_folder) if reply_to_uid else None
    if not subject:
        if not orig:
            raise ValueError("请填写主题")
        s = orig["subject"]
        subject = s if re.match(r"(?i)^(re|回复|返信)[:：]", s.strip()) else f"Re: {s}"
    text = body.rstrip("\n") + "\n"
    if signature:
        text += _signature()
    if orig and quote_original:
        text += "\n\n" + _quote(orig, quote_cut, quote_max_chars)
    msg = _build_draft(to, subject, text, cc or [], bcc or [], attachments,
                       orig["message_id"] if orig else "", orig["references"] if orig else "")
    conn = _drafts_conn()
    try:
        if replace_uid:
            conn.select(conn.drafts)
            if not _draft_summary(conn, [replace_uid]):
                raise RuntimeError(f"草稿箱里找不到 UID {replace_uid}（可能已经发出或删除），未新建草稿")
        typ, data = conn.append(conn.drafts, r"(\Draft \Seen)", None, msg.as_bytes())
        if typ != "OK":
            raise RuntimeError(f"保存草稿失败：{data}")
        m = re.search(rb"APPENDUID \d+ (\d+)", b" ".join(d for d in data if isinstance(d, bytes)))
        deleted = _delete_drafts(conn, [replace_uid]) if replace_uid else []
        return {"status": "已存入草稿箱，未发送", "folder": conn.drafts_name,
                "uid": m.group(1).decode() if m else None, "message_id": msg["Message-ID"],
                "to": msg["To"], "cc": msg["Cc"] or "", "subject": subject,
                "in_reply_to": msg["In-Reply-To"] or "",
                "attachments": [Path(p).name for p in attachments or []],
                "replaced_uid": deleted[0] if deleted else None}
    finally:
        conn.logout()


@mcp.tool()
def list_drafts(limit: int = 30) -> list[dict]:
    """列出草稿箱里的草稿（UID、日期、收件人、主题），新的在前。不会改动任何草稿。"""
    conn = _drafts_conn()
    try:
        conn.select(conn.drafts)
        typ, data = conn.uid("SEARCH", "ALL")
        uids = (data[0] or b"").decode().split() if data else []
        return list(reversed(_draft_summary(conn, uids[-limit:])))
    finally:
        conn.logout()


@mcp.tool()
def delete_draft(uids: list[str]) -> dict:
    """删除草稿箱里指定 UID 的草稿（只作用于草稿箱，不能删其他文件夹的邮件）。
    用于替换草稿后清掉旧稿，或用户明确要求删除草稿时。"""
    conn = _drafts_conn()
    try:
        conn.select(conn.drafts)
        gone = _delete_drafts(conn, [str(u) for u in uids])
        return {"deleted": gone, "not_found": [u for u in map(str, uids) if u not in gone]}
    finally:
        conn.logout()


# ---------- 命令行：首次建缓存 ----------

def _cli(argv: list[str]) -> None:
    import argparse
    ap = argparse.ArgumentParser(prog="server.py sync", description="同步邮件头/正文到本地缓存")
    ap.add_argument("--folder", action="append", help="文件夹（可多次指定；默认 INBOX 与 Sent Messages）")
    ap.add_argument("--all-folders", action="store_true", help="同步所有文件夹")
    ap.add_argument("--since", default="", help="只同步该日期之后的邮件 YYYY-MM-DD")
    ap.add_argument("--bodies", action="store_true", help="同时缓存正文（前 150KB）")
    a = ap.parse_args(argv)
    folders = a.folder or DEFAULT_FOLDERS
    if a.all_folders:
        conn = _connect()
        try:
            folders = _list_folders(conn)
        finally:
            conn.logout()
    t0 = time.time()
    log = lambda s: print(f"[{time.time() - t0:6.0f}s] {s}", flush=True)
    for st in _sync(folders, since=a.since, bodies=a.bodies, log=log):
        log(f"完成 {st}")
    print(f"缓存文件：{CACHE_DB}")


# ---------- 命令行：一键安装 ----------

READ_ONLY_TOOLS = ["list_folders", "search_emails", "read_email", "cache_status", "sync_cache", "list_drafts"]


def _write_codex_config(user: str) -> Path:
    """把连接器写进 Codex 的 config.toml（已有的 exmail 段会被替换，其余内容不动，先备份）。"""
    home = Path(os.environ.get("CODEX_HOME") or "~/.codex").expanduser()
    home.mkdir(parents=True, exist_ok=True)
    cfg = home / "config.toml"
    old = cfg.read_text(encoding="utf-8") if cfg.exists() else ""
    if old:
        shutil.copy2(cfg, cfg.with_name(f"config.toml.bak-exmail-{time.strftime('%Y%m%d-%H%M%S')}"))
    kept, skipping = [], False
    for line in old.splitlines():
        m = re.match(r"\s*\[+\s*([^\]]+?)\s*\]+", line)
        if m:
            name = m.group(1)
            skipping = name == "mcp_servers.exmail" or name.startswith("mcp_servers.exmail.")
        if not skipping:
            kept.append(line)
    uv = os.environ.get("UV") or shutil.which("uv") or "uv"
    q = lambda v: json.dumps(str(v), ensure_ascii=False)
    block = [
        "[mcp_servers.exmail]",
        f"command = {q(uv)}",
        f'args = ["run", "--quiet", "--script", {q(Path(__file__).resolve())}]',
        "startup_timeout_sec = 60",
        "",
        "[mcp_servers.exmail.env]",
        f"EXMAIL_USER = {q(user)}",
    ]
    for t in READ_ONLY_TOOLS:  # 只读工具自动放行；create_draft / save_attachment 保留确认
        block += ["", f"[mcp_servers.exmail.tools.{t}]", 'approval_mode = "approve"']
    text = "\n".join(kept).rstrip("\n")
    cfg.write_text((text + "\n\n" if text else "") + "\n".join(block) + "\n", encoding="utf-8")
    return cfg


def _dsh_home() -> Path:
    return Path(os.environ.get("DSH_HOME") or "~/.dsh").expanduser()


def _write_dsh_config(user: str) -> list[Path]:
    """把连接器写进 DeepSeek Harness 各 profile 的 cordis.patch.yml（已有的 exmail 条目会被替换，其余不动，先备份）。"""
    uv = os.environ.get("UV") or shutil.which("uv") or "uv"
    q = lambda v: json.dumps(str(v), ensure_ascii=False)  # JSON 字符串也是合法的 YAML
    block = [
        "- insert:",
        "    - id: exmail-mcp",
        '      name: "@deepseek-ai/dsh-mcp-client"',
        "      config:",
        "        serverName: exmail",
        "        transport: stdio",
        f"        command: {q(uv)}",
        "        args:",
        '          - "run"',
        '          - "--quiet"',
        '          - "--script"',
        f"          - {q(Path(__file__).resolve())}",
        "        env:",
        f"          EXMAIL_USER: {q(user)}",
    ]
    done = []
    for cfg in sorted(_dsh_home().glob("profiles/*/cordis.patch.yml")):
        old = cfg.read_text(encoding="utf-8")
        shutil.copy2(cfg, cfg.with_name(f"cordis.patch.yml.bak-exmail-{time.strftime('%Y%m%d-%H%M%S')}"))
        lines = old.splitlines()
        kept, i = [], 0
        while i < len(lines):
            # 上次写入的条目：顶层 "- insert:" 且下一行就是 exmail-mcp，整块去掉
            if lines[i].rstrip() == "- insert:" and i + 1 < len(lines) and lines[i + 1].strip() == "- id: exmail-mcp":
                i += 1
                while i < len(lines) and (lines[i].startswith(" ") or not lines[i].strip()):
                    i += 1
                continue
            if lines[i].strip() != "[]":  # 空配置写成 []，后面要接条目，得去掉
                kept.append(lines[i])
            i += 1
        text = "\n".join(kept).rstrip("\n")
        cfg.write_text((text + "\n" if text else "") + "\n".join(block) + "\n", encoding="utf-8")
        done.append(cfg)
    return done


def _try_login(user: str, pw: str) -> str | None:
    """能登录返回 None，否则返回失败原因。"""
    try:
        conn = _ReadOnlyIMAP(HOST, PORT, timeout=30)
        try:
            conn.login(user, pw)
        finally:
            try:
                conn.logout()
            except Exception:
                pass
        return None
    except imaplib.IMAP4.error as e:
        return f"登录被拒绝（{e}）。请确认用的是「客户端专用密码」，并且邮箱设置里已开启 IMAP/SMTP 服务"
    except OSError as e:
        return f"连不上 {HOST}:{PORT}（{e}）。请检查网络"


def _setup(argv: list[str]) -> int:
    import argparse
    global USER, CACHE_DB
    ap = argparse.ArgumentParser(prog="server.py setup", description="一键安装：存密码、测试登录、写 DeepSeek Harness / Codex 配置、建缓存")
    ap.add_argument("--user", required=True, help="完整的邮箱地址")
    ap.add_argument("--reset-password", action="store_true", help="即使已存过密码也重新输入")
    ap.add_argument("--no-sync", action="store_true", help="跳过建立本地缓存")
    ap.add_argument("--app", choices=["auto", "dsh", "codex", "both"], default="auto",
                    help="写哪个软件的配置：dsh = DeepSeek Harness；默认自动判断")
    a = ap.parse_args(argv)
    user = a.user.strip()
    if not re.fullmatch(r"[^@\s]+@[^@\s]+\.[^@\s]+", user):
        print(f"失败：{user} 不是完整的邮箱地址")
        return 2
    USER = user
    CACHE_DB = Path(os.environ.get("EXMAIL_CACHE_DB", f"~/.cache/exmail-mcp/{user}.sqlite3")).expanduser()

    print("[1/4] 密码")
    pw = None if a.reset_password else (os.environ.get("EXMAIL_PASSWORD") or _stored_password(user))
    err = _try_login(user, pw) if pw else "还没有保存密码"
    if err is None:
        print("      已保存的密码可以登录，不用重新输入")
    note = ""
    for _ in range(3):
        if err is None:
            break
        print("      已弹出输入窗口，请本人在窗口里粘贴客户端专用密码……", flush=True)
        pw = _ask_password(user, note)
        if not pw:
            print("失败：没有输入密码（窗口被取消或超时）。准备好客户端专用密码后重新运行即可")
            return 1
        err = _try_login(user, pw.strip())
        if err is None:
            _store_password(user, pw.strip())
            print("      登录成功，密码已存入系统的密码管理（钥匙串 / 凭据管理器）")
        else:
            note = "刚才的密码没能登录，请再试一次。"
            print(f"      {err}")
    if err is not None:
        print("失败：三次都没能登录。" + err)
        return 1

    print("[2/4] 读取邮箱")
    conn = _connect()
    try:
        n = len(_list_folders(conn))
    finally:
        conn.logout()
    print(f"      共有 {n} 个文件夹")

    has_dsh = any(_dsh_home().glob("profiles/*/cordis.patch.yml"))
    has_codex = Path(os.environ.get("CODEX_HOME") or "~/.codex").expanduser().exists()
    app = a.app
    if app == "auto":  # 电脑上装了哪个就写哪个；都没有时按 DeepSeek Harness 提示
        app = "both" if has_dsh and has_codex else "codex" if has_codex and not has_dsh else "dsh"
    print("[3/4] 写入配置")
    names = []
    if app in ("dsh", "both"):
        done = _write_dsh_config(user)
        if not done:
            print("失败：没有找到 DeepSeek Harness 的配置（" + str(_dsh_home() / "profiles") + "）。请先打开一次 DeepSeek Harness 并登录，再重新运行")
            return 1
        for cfg in done:
            print(f"      已写入 {cfg}")
        names.append("DeepSeek Harness")
    if app in ("codex", "both"):
        print(f"      已写入 {_write_codex_config(user)}")
        names.append("Codex")

    print("[4/4] 建立本地缓存（最近三个月的收件箱和已发送，最多两分钟）")
    if a.no_sync:
        print("      已跳过")
    else:
        since = (datetime.now() - timedelta(days=92)).strftime("%Y-%m-%d")
        try:
            for st in _sync(DEFAULT_FOLDERS, since=since, bodies=True, max_seconds=120):
                left = st["remaining_headers"] + st["remaining_bodies"]
                print(f"      {st['folder']}：服务器上 {st['on_server']} 封，本次缓存 {st['new_headers']} 封"
                      + ("，已完成" if st["complete"] else f"，剩余 {left} 项之后搜索时自动继续"))
        except Exception as e:  # 缓存没建完不影响使用，之后搜索时会接着同步
            print(f"      缓存没有建完（{e}），不影响使用，之后搜索时会自动继续")
    print(f"安装完成。请完全退出 {' 和 '.join(names)} 再重新打开，然后对它说：用 exmail 列出我的邮箱文件夹。")
    return 0


if __name__ == "__main__":
    for _stream in (sys.stdout, sys.stderr):
        try:
            _stream.reconfigure(encoding="utf-8", errors="replace")
        except Exception:
            pass
    if len(sys.argv) > 1 and sys.argv[1] == "setup":
        sys.exit(_setup(sys.argv[2:]))
    if len(sys.argv) > 1 and sys.argv[1] == "sync":
        _cli(sys.argv[2:])
    else:
        mcp.run()
