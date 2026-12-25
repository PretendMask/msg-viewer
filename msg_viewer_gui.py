#!/usr/bin/env python3
"""MSG/MAI/EML 邮件查看器（纯 ttk，扁平风格）。

布局：左（文件列表 Treeview）｜右上（邮件信息 Label）｜右下（正文 Text）｜底部（按钮）。
支持 .msg（OLE，extract_msg）、.mai（自定义二进制，内置解析器）与 .eml（RFC 5322，标准库 email）三种格式。
依赖：extract_msg（仅 .msg 需要）。
用法：python3 msg_viewer_gui.py [file.msg|file.mai|file.eml|目录]
"""
from __future__ import annotations

import html as _html
import json
import re
import struct
import sys
from pathlib import Path

import tkinter.font as tkfont
import email
import email.header as _eh
from email import policy
import extract_msg
import extract_msg.msg_classes.message_base as _emb
import extract_msg.utils as _emu
from tkinter import ttk, filedialog, messagebox
from tkinter import Tk, END, Frame, Label, Text, PhotoImage, StringVar


def _safe_decode_rfc2047(encoded: str) -> str:
    """decodeRfc2047 的容错版：字符集无效或字节非法时用替换字符兜底，不抛异常。

    extract_msg 原版遇到非法字节（如 gb2312 无法解码的 0xea）会抛
    UnicodeDecodeError，导致整程序崩溃。这里逐段解码，失败则用替换字符。
    """
    encoded = encoded.replace("\r\n", "")
    parts = []
    for x in _eh.decode_header(encoded):
        if isinstance(x[0], bytes):
            charset = x[1] or "raw-unicode-escape"
            try:
                parts.append(x[0].decode(charset))
            except (UnicodeDecodeError, LookupError):
                # 用 errors='ignore' 丢弃非法字节：不产生 gbk 无法编码的 替换字符，
                # 避免在下游（如收件人字段）再触发 UnicodeEncodeError。
                try:
                    parts.append(x[0].decode(charset, errors="ignore"))
                except LookupError:
                    parts.append(x[0].decode("utf-8", errors="ignore"))
        else:
            parts.append(x[0])
    return "".join(parts)


# 替换 extract_msg 内部对 decodeRfc2047 的引用（utils 源 + message_base 按名导入）
_emu.decodeRfc2047 = _safe_decode_rfc2047
_emb.decodeRfc2047 = _safe_decode_rfc2047


def _field(getter, default: str = "—") -> str:
    """安全读取字段：解码失败等异常时返回默认值，绝不让单个字段拖垮整个界面。"""
    try:
        v = getter()
        if not v:
            return default
        s = str(v).replace("\x00", "")
        return s if s.strip() else default
    except Exception:
        return default


def _clean_text(s: str) -> str:
    """清除字符串中的 NUL 字节，避免污染文本控件与剪贴板。"""
    return (s or "").replace("\x00", "")


# ---------- .mai 解析（自定义二进制格式，magic "ANLUOMAI"）----------
# 结构：magic(8) | version u16 BE | field_count u16 BE | N 条字段记录
# 每条记录：field_id u32 LE | length u16 BE | length 字节数据
# field_id = 字段序号 * 256（序号 = field_id >> 8）
# 字段序号：1=内部ID 2=发件人名 3=发件人邮箱 4=收件人 5=抄送 6=未用
#          7=主题 8=发送日期 9=接收日期 10=纯文本正文 11=HTML正文 12+=附件
MAI_MAGIC = b"ANLUOMAI"


def _decode_mai_bytes(raw: bytes) -> str:
    """尝试 utf-8 → gbk → gb18030 → latin-1，兜底替换字符，绝不抛异常。"""
    for enc in ("utf-8", "gbk", "gb18030", "latin-1"):
        try:
            return raw.decode(enc)
        except Exception:
            continue
    return raw.decode("utf-8", errors="replace")


def _strip_html(text: str) -> str:
    """去掉 HTML 标签并反转义实体；块级标签转换为换行，避免跨标签文字粘连。"""
    s = re.sub(r"(?is)<(script|style)\b.*?</\1>", "", text)
    s = re.sub(r"(?i)<br\s*/?>", "\n", s)
    s = re.sub(r"(?i)</?(p|div|tr|table|section|article|header|footer|ul|ol|blockquote|h[1-6])\b[^>]*>", "\n", s)
    s = re.sub(r"(?i)</li\s*>", "\n", s)
    s = re.sub(r"<[^>]+>", "", s)
    s = _html.unescape(s).replace("\xa0", " ")
    s = s.replace("\r\n", "\n").replace("\r", "\n")
    s = "\n".join(ln.strip() for ln in s.split("\n"))
    s = re.sub(r"\n{3,}", "\n\n", s)
    return s.strip()


_WIN_RESERVED_NAMES = {
    "CON", "PRN", "AUX", "NUL",
    *(f"COM{i}" for i in range(1, 10)),
    *(f"LPT{i}" for i in range(1, 10)),
}


def _sanitize_filename(raw_name: object, fallback: str) -> str:
    """把附件名清洗为安全的单文件名：去除路径穿越、非法/控制字符与 Windows 保留名。"""
    name = str(raw_name or "").replace("\\", "/").split("/")[-1]
    name = re.sub(r'[<>:"|?*\x00-\x1f]', "_", name).strip(" .")
    if not name or name in (".", ".."):
        name = fallback
    stem, dot, ext = name.rpartition(".")
    if stem.upper() in _WIN_RESERVED_NAMES or (not dot and name.upper() in _WIN_RESERVED_NAMES):
        name = "_" + name
        stem, dot, ext = name.rpartition(".")
    if len(name) > 160:
        ext_part = ("." + ext) if dot and len(ext) <= 12 else ""
        name = name[:160 - len(ext_part)] + ext_part
    return name


def _unique_path(out_dir: Path, filename: str) -> Path:
    """同名文件自动追加 (1)/(2) 序号，避免静默覆盖已有文件。"""
    target = out_dir / filename
    if not target.exists():
        return target
    stem, suffix = target.stem, target.suffix
    n = 1
    while True:
        candidate = out_dir / f"{stem} ({n}){suffix}"
        if not candidate.exists():
            return candidate
        n += 1


def _attachment_display_name(a, idx: int) -> str:
    """逐个附件安全取名；内嵌邮件等 long/shortFilename 为空的也能正确回退。"""
    for getter in (
        lambda: a.longFilename,
        lambda: a.shortFilename,
        lambda: getattr(a, "name", None),
    ):
        try:
            v = getter()
            if isinstance(v, str):
                cleaned = v.replace("\x00", "").strip()
                if cleaned:
                    return cleaned
        except Exception:
            continue
    return f"attachment_{idx + 1}"


class _MailAttachment:
    """与 extract_msg 附件接口对齐，便于 _export 复用（.mai/.eml 共用）。"""

    def __init__(self, name: str, data: bytes) -> None:
        self.longFilename = name
        self.shortFilename = name
        self.data = data

    def __repr__(self) -> str:
        return f"<MailAttachment {self.longFilename!r}>"


class _MailMessage:
    """与 extract_msg.Message 被本 GUI 用到的字段接口对齐（.mai/.eml 共用）。"""

    def __init__(self, subject, sender, to, cc, date, body, attachments) -> None:
        self.subject = subject
        self.sender = sender
        self.to = to
        self.cc = cc
        self.date = date
        self.body = body
        self.attachments = attachments


def parse_mai_file(path: str) -> _MailMessage:
    """解析 .mai 文件，返回与 GUI 字段结构一致的 _MailMessage。"""
    with open(path, "rb") as f:
        data = f.read()
    if data[:8] != MAI_MAGIC:
        raise ValueError("not a .mai file (bad magic)")
    _version, field_count = struct.unpack_from(">HH", data, 8)
    off = 12
    fields: dict[int, bytes] = {}
    records: list[tuple[int, bytes]] = []
    for _ in range(field_count):
        if off + 6 > len(data):
            break
        fid = struct.unpack_from("<I", data, off)[0]      # u32 LE
        ln = struct.unpack_from(">H", data, off + 4)[0]  # u16 BE
        off += 6
        raw = data[off:off + ln]
        off += ln
        idx = fid >> 8
        records.append((idx, raw))
        # 保留第一个非重复基础字段；附件改用 records 遍历，避免多个附件同 field_id 互相覆盖
        if idx not in fields:
            fields[idx] = raw

    def g(idx: int) -> str:
        return _decode_mai_bytes(fields.get(idx, b""))

    subject = g(7)
    name, email_addr = g(2), g(3)
    if name and email_addr:
        sender = f"{name} <{email_addr}>"
    else:
        sender = email_addr or name
    to = g(4).replace("\x1f", ", ")
    cc = g(5).replace("\x1f", ", ")
    date = g(8) or g(9)
    body = g(10)
    if not body.strip() and 11 in fields:
        body = _strip_html(g(11))
    body = body.replace("\r\n", "\n").replace("\r", "\n")

    attachments: list[_MailAttachment] = []
    for idx, raw in records:
        if idx < 12:
            continue
        # 附件记录格式为 文件名\x00内容；\x01/\x02/\x04 等 1 字节标志字段没有分隔符，剔除
        name_b, sep, content = raw.partition(b"\x00")
        if not sep or not name_b:
            continue
        att_name = _decode_mai_bytes(name_b).strip()
        if not att_name or any(ord(c) < 32 for c in att_name):
            continue
        attachments.append(_MailAttachment(att_name, content))
    return _MailMessage(subject, sender, to, cc, date, body, attachments)


# ---------- .eml 解析（RFC 5322，标准库 email）----------
def parse_eml_file(path: str) -> _MailMessage:
    """解析 .eml 文件，返回与 GUI 字段结构一致的 _MailMessage。

    用 email 标准库 + policy.default 自动解码 RFC 2047 头字段（主题/发件人等），
    正文优先取纯文本部分；单字段解码失败不影响其余字段。
    """
    with open(path, "rb") as f:
        raw = f.read()
    msg = email.message_from_bytes(raw, policy=policy.default)

    def hdr(name: str) -> str:
        try:
            return msg.get(name) or ""
        except Exception:
            return ""

    subject = hdr("Subject")
    sender = hdr("From")
    to = hdr("To")
    cc = hdr("Cc")
    date = hdr("Date")

    body = ""
    try:
        # 优先纯文本，无纯文本时直接取 HTML 部件并降级为纯文本
        part = msg.get_body(preferencelist=("plain", "html"))
        if part is not None:
            raw_body = part.get_content()
            if not isinstance(raw_body, str):
                raw_body = str(raw_body)
            body = _strip_html(raw_body) if part.get_content_type() == "text/html" else raw_body
        else:
            # 兜底遍历非附件文本部件（如 multipart/alternative 只有 HTML 部件等）
            html_fallback = ""
            for sub in msg.walk():
                if sub.get_content_maintype() == "multipart" or sub.get_filename():
                    continue
                ctype = sub.get_content_type()
                try:
                    content = sub.get_content()
                    if not isinstance(content, str):
                        continue
                except Exception:
                    continue
                if ctype == "text/plain":
                    body = content
                    break
                if ctype == "text/html" and not html_fallback:
                    html_fallback = _strip_html(content)
            if not body:
                body = html_fallback
    except Exception:
        body = ""
    if not body:
        # 最后兜底：按声明字符集直接解码原始 payload，非法字节用替换字符
        try:
            payload = msg.get_payload(decode=True)
            if payload:
                charset = msg.get_content_charset() or "utf-8"
                body = payload.decode(charset, errors="replace")
                if msg.get_content_type() == "text/html":
                    body = _strip_html(body)
        except Exception:
            body = ""
    body = body.replace("\r\n", "\n").replace("\r", "\n")

    attachments: list[_MailAttachment] = []
    try:
        for i, part in enumerate(msg.iter_attachments()):
            name = part.get_filename() or f"attachment_{i + 1}"
            data = part.get_payload(decode=True) or b""
            attachments.append(_MailAttachment(name, data))
    except Exception:
        pass
    return _MailMessage(subject, sender, to, cc, date, body, attachments)


FONT = ("Segoe UI", 11)
FONT_BOLD = ("Segoe UI", 11, "bold")
SEL_BG = "#E5F1FB"


def _init_fonts(win: Tk) -> None:
    """优先选用系统已安装的现代 UI 字体，避免未安装字体回退成打字机等宽字体。"""
    global FONT, FONT_BOLD
    try:
        families = set(tkfont.families(win))
    except Exception:
        families = set()
    for cand in ("Segoe UI", "Microsoft YaHei UI", "Microsoft YaHei",
                 "Noto Sans CJK SC", "Arial"):
        if cand in families:
            FONT = (cand, 10)
            FONT_BOLD = (cand, 10, "bold")
            return

# ---------- 界面多语言（默认英文）----------
TRANSLATIONS: dict[str, dict[str, str]] = {
    "en": {
        "app_title": "MSG/MAI/EML Viewer",
        "mail_list": "Messages",
        "mail_info": "Message Info",
        "body": "Body",
        "field_file": "File:",
        "field_subject": "Subject:",
        "field_sender": "From:",
        "field_to": "To:",
        "field_cc": "Cc:",
        "field_date": "Date:",
        "field_attachments": "Attachments:",
        "export_btn": "Export Attachments",
        "reload_btn": "Reload",
        "close_btn": "Close",
        "language_label": "Language:",
        "no_attachments": "(None)",
        "attachments_error": "(Failed to read)",
        "parse_error": "⚠ Unable to parse this file (corrupted or unsupported format)",
        "body_decode_error": "⚠ Failed to decode message body",
        "export_dialog_title": "Select folder to export attachments",
        "export_error_title": "Export Attachments",
        "export_done_title": "Done",
        "export_done_msg": "Exported {n} attachment(s) to\n{out}",
        "export_partial_msg": "Exported {n} attachment(s), but {m} failed:\n\n{details}\n\nFolder:\n{out}",
        "no_files": "No .msg, .mai or .eml files found",
        "no_files_folder": "Folder searched:\n{folder}",
        "open_files_btn": "Open Files…",
        "open_dir_btn": "Open Folder…",
        "open_files_title": "Select email files to open",
        "open_dir_title": "Select folder containing emails",
        "no_files_in_chosen_dir": "No .msg, .mai or .eml files found in the selected folder:\n{folder}",
        "empty_body_hint": (
            "No email is loaded yet.\n\n"
            "• Click \"Open Files…\" on the left to pick .msg / .mai / .eml files.\n"
            "• Click \"Open Folder…\" on the left to load emails from a folder (including subfolders).\n\n"
            "You can also run MSGViewer in a folder containing emails, double-click an associated "
            "email file, or pass a file/folder path as a command-line argument."
        ),
    },
    "zh": {
        "app_title": "MSG/MAI/EML 邮件查看器",
        "mail_list": "邮件列表",
        "mail_info": "邮件信息",
        "body": "正文",
        "field_file": "文件：",
        "field_subject": "主题：",
        "field_sender": "发件人：",
        "field_to": "收件人：",
        "field_cc": "抄送：",
        "field_date": "日期：",
        "field_attachments": "附件：",
        "export_btn": "导出附件",
        "reload_btn": "重新加载",
        "close_btn": "关闭",
        "language_label": "语言：",
        "no_attachments": "（无）",
        "attachments_error": "（读取失败）",
        "parse_error": "⚠ 无法解析该文件（文件损坏或格式不支持）",
        "body_decode_error": "⚠ 正文解码失败（无法安全解码该邮件正文）",
        "export_dialog_title": "选择附件导出目录",
        "export_error_title": "附件导出",
        "export_done_title": "完成",
        "export_done_msg": "已导出 {n} 个附件到\n{out}",
        "export_partial_msg": "已导出 {n} 个附件，{m} 个失败：\n\n{details}\n\n保存位置：\n{out}",
        "no_files": "没有找到 .msg、.mai 或 .eml 文件",
        "no_files_folder": "查找目录：\n{folder}",
        "open_files_btn": "打开文件…",
        "open_dir_btn": "打开目录…",
        "open_files_title": "选择要打开的邮件文件",
        "open_dir_title": "选择包含邮件的文件夹",
        "no_files_in_chosen_dir": "所选文件夹中没有找到 .msg、.mai 或 .eml 文件：\n{folder}",
        "empty_body_hint": (
            "尚未加载邮件。\n\n"
            "• 点击左上方「打开文件…」选择一个或多个 .msg / .mai / .eml 邮件。\n"
            "• 点击左上方「打开目录…」载入文件夹中的全部邮件（含子文件夹）。\n\n"
            "也可以在存有邮件的目录中双击 MSGViewer.exe，双击已关联的邮件文件，"
            "或在命令行传入文件/目录路径直接打开。"
        ),
    },
}

FIELD_KEYS = ("file", "subject", "sender", "to", "cc", "date", "attachments")
_LANG_CONFIG = Path.home() / ".msg_viewer_config.json"


def _load_lang() -> str:
    """读取上次保存的界面语言；未设置或读取失败时默认英文。"""
    try:
        lang = json.loads(_LANG_CONFIG.read_text(encoding="utf-8")).get("language")
        if lang in TRANSLATIONS:
            return lang
    except Exception:
        pass
    return "en"


def _save_lang(lang: str) -> None:
    try:
        _LANG_CONFIG.write_text(
            json.dumps({"language": lang}), encoding="utf-8")
    except Exception:
        pass


class MsgViewer:
    def __init__(self, files: list[Path], initial_index: int = 0) -> None:
        self.files = files
        self._message = None
        self._initial_index = max(0, min(initial_index, len(files) - 1)) if files else 0
        self._current_idx = self._initial_index
        self._current_path = None
        self.lang = _load_lang()

        self.win = Tk()
        self.win.title(TRANSLATIONS[self.lang]["app_title"])
        self.win.geometry(_default_geometry(self.win))
        self.win.minsize(880, 520)
        _init_fonts(self.win)
        self._suspend_select = False
        self._last_wrap = 0

        # 窗口图标：Tk 不支持直接读 ICO，用同源的 favicon.png
        try:
            icon_file = _icon_path("favicon.png")
            if icon_file.exists():
                self._icon_img = PhotoImage(file=str(icon_file))
                self.win.iconphoto(False, self._icon_img)
        except Exception:
            pass  # 图标缺失不影响主功能
        self.win.grid_columnconfigure(1, weight=1)
        self.win.grid_rowconfigure(0, weight=1)
        self.win.grid_rowconfigure(2, weight=0)

        style = ttk.Style(self.win)
        # clam 主题为扁平控件与清晰可见的滚动条滑块提供一致表现
        if "clam" in style.theme_names():
            style.theme_use("clam")
        style.configure("TScrollbar", background="#C5CCD6", troughcolor="#F3F5F8",
                        bordercolor="#F3F5F8", arrowcolor="#5A6472")
        style.map("TScrollbar",
                  background=[("pressed", "#94A0AE"), ("active", "#A8B3C2")])
        style.configure("TButton", background="#F5F7FA", bordercolor="#C9D1DB",
                        lightcolor="#F5F7FA", darkcolor="#F5F7FA",
                        padding=(10, 6), font=FONT)
        style.map("TButton",
                  background=[("active", "#E6EEF9"), ("disabled", "#F0F2F5")],
                  foreground=[("disabled", "#98A2B0")])

        # ---------- 左：文件列表（Treeview 纯文本，无图标，隐藏表头）----------
        left = Frame(self.win)
        left.grid(row=0, column=0, sticky="nsew", padx=(0, 2), pady=2)
        left.grid_rowconfigure(2, weight=1)
        left.grid_columnconfigure(0, weight=1)
        self.list_label = Label(left, font=FONT_BOLD, anchor="w")
        self.list_label.grid(
            row=0, column=0, sticky="ew", padx=10, pady=(10, 4)
        )
        # 左栏快捷打开按钮：不依赖命令行参数也能打开邮件
        open_bar = Frame(left)
        open_bar.grid(row=1, column=0, sticky="ew", padx=6, pady=(0, 6))
        open_bar.grid_columnconfigure(0, weight=1, uniform="openbtn")
        open_bar.grid_columnconfigure(1, weight=1, uniform="openbtn")
        self.btn_open_files = ttk.Button(
            open_bar, padding=(4, 4), command=self._open_files_dialog)
        self.btn_open_files.grid(row=0, column=0, sticky="ew", padx=(0, 3))
        self.btn_open_dir = ttk.Button(
            open_bar, padding=(4, 4), command=self._open_dir_dialog)
        self.btn_open_dir.grid(row=0, column=1, sticky="ew", padx=(3, 0))

        # 重置样式：白底、选中浅蓝、黑字、无 3D 边框；show="" 隐藏「文件名」表头行
        style.configure("Treeview", background="white", fieldbackground="white",
                        foreground="black", borderwidth=0, rowheight=26, font=FONT)
        style.map("Treeview",
                  background=[("selected", SEL_BG)],
                  foreground=[("selected", "black")])
        tree = ttk.Treeview(left, columns=("name",), show="", height=20)
        tree.column("name", width=220, minwidth=80, stretch=True, anchor="w")
        tree.grid(row=2, column=0, sticky="nsew", padx=6, pady=(0, 0))
        sb = ttk.Scrollbar(left, orient="vertical", command=tree.yview)
        sb.grid(row=2, column=1, sticky="ns", pady=(0, 0))
        tree.configure(yscrollcommand=sb.set)
        hsb = ttk.Scrollbar(left, orient="horizontal", command=tree.xview)
        hsb.grid(row=3, column=0, sticky="ew", padx=(6, 0), pady=(0, 6))
        tree.configure(xscrollcommand=hsb.set)
        for f in files:
            tree.insert("", "end", values=(f.name,))
        tree.bind("<<TreeviewSelect>>", lambda _e: self._on_tree(tree))
        self.tree = tree
        if files:
            self._suspend_select = True
            first = tree.get_children()[self._initial_index]
            tree.selection_set(first)
            tree.focus(first)
            self._suspend_select = False

        # ---------- 右：内容区 ----------
        right = Frame(self.win)
        right.grid(row=0, column=1, sticky="nsew", padx=(2, 0), pady=2)
        right.grid_rowconfigure(1, weight=1)
        right.grid_columnconfigure(0, weight=1)

        # 右上：邮件信息（全 ttk.Label，去掉表单感）
        style.configure("TLabelframe", bordercolor="#D5DBE3", background="#FFFFFF")
        style.configure("TLabelframe.Label", font=FONT_BOLD, background="#FFFFFF")
        self.header_frame = ttk.LabelFrame(right, padding=8)
        self.header_frame.grid(row=0, column=0, sticky="ew", padx=8, pady=(8, 4))
        self.header_frame.grid_columnconfigure(1, weight=1)
        header_bg = style.lookup("TLabelframe", "background") or "#FFFFFF"
        self._field_name_labels: dict[str, Label] = {}
        self._labels: dict[str, Label] = {}
        for key in FIELD_KEYS:
            r = len(self._labels)
            # 左标签右对齐且顶对齐，多行值与首行标签对齐
            name_lbl = Label(self.header_frame, font=FONT_BOLD, anchor="e",
                             bg=header_bg)
            name_lbl.grid(row=r, column=0, sticky="ne", padx=(0, 10), pady=3)
            self._field_name_labels[key] = name_lbl
            # 右标签横向铺满列宽、文字左对齐；所有字段按可用宽度自动换行
            lbl = Label(self.header_frame, text="", font=FONT, anchor="w", justify="left",
                        wraplength=600, bg=header_bg)
            lbl.grid(row=r, column=1, sticky="ew", padx=(0, 8), pady=3)
            self._labels[key] = lbl
        self.header_frame.bind("<Configure>", self._on_header_configure)

        # 右下：正文（tk.Text 扁平、白底、只读但可选中复制，带垂直滚动条）
        self.body_wrap = ttk.LabelFrame(right, padding=6)
        self.body_wrap.grid(row=1, column=0, sticky="nsew", padx=8, pady=4)
        self.body_wrap.grid_rowconfigure(0, weight=1)
        self.body_wrap.grid_columnconfigure(0, weight=1)
        self.body = Text(self.body_wrap, wrap="word", relief="flat", borderwidth=1,
                         bg="white", fg="black", font=FONT, cursor="arrow",
                         padx=15, pady=15, highlightthickness=0)
        self.body.grid(row=0, column=0, sticky="nsew")
        body_sb = ttk.Scrollbar(self.body_wrap, orient="vertical", command=self.body.yview)
        body_sb.grid(row=0, column=1, sticky="ns")
        self.body.configure(yscrollcommand=body_sb.set, state="disabled")

        # ---------- 底部：语言切换 + 按钮（留白 + 靠右）----------
        style.configure("TButton", padding=(10, 6))
        btns = Frame(self.win)
        btns.grid(row=2, column=0, columnspan=2, sticky="ew", padx=8, pady=10)
        btns.grid_columnconfigure(1, weight=1)
        self._lang_var = StringVar(
            value="English" if self.lang == "en" else "中文")
        lang_wrap = Frame(btns)
        lang_wrap.grid(row=0, column=0, sticky="w")
        self.lang_label = Label(lang_wrap, font=FONT, anchor="w")
        self.lang_label.pack(side="left", padx=(4, 6))
        lang_box = ttk.Combobox(
            lang_wrap, textvariable=self._lang_var, state="readonly",
            values=("English", "中文"), width=10, font=FONT)
        lang_box.pack(side="left")
        lang_box.bind("<<ComboboxSelected>>", self._on_lang_change)

        self.btn_export = ttk.Button(btns, width=20, command=self._export)
        self.btn_export.grid(row=0, column=2, padx=6)
        self.btn_reload = ttk.Button(btns, width=20, command=self._reload)
        self.btn_reload.grid(row=0, column=3, padx=6)
        self.btn_close = ttk.Button(btns, width=20, command=self._on_close)
        self.btn_close.grid(row=0, column=4, padx=6)
        self.win.protocol("WM_DELETE_WINDOW", self._on_close)

        self._apply_language()
        self.win.update_idletasks()
        self._update_wraplengths()
        if files:
            self._show(self._initial_index)
        else:
            self._show_empty_state()

    def _show_empty_state(self) -> None:
        self._close_message()
        self._current_path = None
        self._current_idx = 0
        for lbl in self._labels.values():
            lbl.configure(text="—")
        self._set_body_text(self._t("empty_body_hint"))
        self._refresh_export_button()
        self.btn_reload.configure(state="disabled")

    def _replace_files(self, files: list[Path], select_index: int = 0) -> None:
        """重建左侧文件列表并显示指定邮件。"""
        self.files = list(files)
        tree = self.tree
        tree.delete(*tree.get_children())
        for f in self.files:
            tree.insert("", "end", values=(f.name,))
        if not self.files:
            self._show_empty_state()
            return
        self._current_idx = -1  # 确保 _on_tree / 显式 _show 不跳过
        idx = max(0, min(select_index, len(self.files) - 1))
        item = tree.get_children()[idx]
        tree.selection_set(item)
        tree.focus(item)
        tree.see(item)
        self._show(idx)

    def _append_files(self, files: list[Path]) -> None:
        """追加选中的邮件到列表（按路径去重）并选中第一封新文件。"""
        existing = {p.resolve() for p in self.files}
        new_files = []
        for f in files:
            f = Path(f)
            if f.resolve() in existing:
                continue
            existing.add(f.resolve())
            new_files.append(f)
        if not new_files:
            if self.files:
                self._reload()
            return
        start_idx = len(self.files)
        for f in new_files:
            self.files.append(f)
            self.tree.insert("", "end", values=(f.name,))
        self._current_idx = -1
        item = self.tree.get_children()[start_idx]
        self.tree.selection_set(item)
        self.tree.focus(item)
        self.tree.see(item)
        self._show(start_idx)
        self.btn_reload.configure(state="normal")

    def _open_files_dialog(self) -> None:
        initialdir = str(self._current_path.parent) if self._current_path else str(_default_dir())
        chosen = filedialog.askopenfilenames(
            title=self._t("open_files_title"),
            initialdir=initialdir,
            filetypes=[
                ("Email files (*.msg;*.mai;*.eml)", "*.msg;*.mai;*.eml"),
                ("MSG (*.msg)", "*.msg"),
                ("MAI (*.mai)", "*.mai"),
                ("EML (*.eml)", "*.eml"),
            ])
        if chosen:
            self._append_files([Path(p) for p in chosen])

    def _open_dir_dialog(self) -> None:
        initialdir = str(self._current_path.parent) if self._current_path else str(_default_dir())
        folder = filedialog.askdirectory(
            title=self._t("open_dir_title"), initialdir=initialdir)
        if not folder:
            return
        found = _scan_dir(Path(folder))
        if not found:
            messagebox.showinfo(
                self._t("app_title"),
                self._t("no_files_in_chosen_dir").format(folder=folder))
            return
        self._replace_files(found, 0)

    def _close_message(self) -> None:
        """关闭当前持有的 extract_msg 句柄，释放文件锁。"""
        old = self._message
        self._message = None
        if old is not None and hasattr(old, "close"):
            try:
                old.close()
            except Exception:
                pass

    def _on_close(self) -> None:
        self._close_message()
        self.win.destroy()

    def _on_header_configure(self, _event=None) -> None:
        self._update_wraplengths()

    def _update_wraplengths(self) -> None:
        """按邮件信息框实际可用宽度动态设置换行宽度，防止长主题/附件被截断。"""
        try:
            total_w = self.header_frame.winfo_width()
        except Exception:
            return
        if total_w < 50:
            return
        col0_w = max((l.winfo_reqwidth() for l in self._field_name_labels.values()),
                     default=80)
        wrap = max(160, total_w - col0_w - 50)
        if abs(wrap - self._last_wrap) > 4:
            self._last_wrap = wrap
            for lbl in self._labels.values():
                lbl.configure(wraplength=wrap)

    def _set_body_text(self, text: str) -> None:
        self.body.configure(state="normal")
        self.body.delete("1.0", END)
        self.body.insert("1.0", text)
        self.body.configure(state="disabled")
        self.body.yview_moveto(0.0)

    def _t(self, key: str) -> str:
        return TRANSLATIONS[self.lang][key]

    def _apply_language(self) -> None:
        """刷新所有界面文案为当前语言。"""
        self.win.title(self._t("app_title"))
        self.list_label.configure(text=self._t("mail_list"))
        self.btn_open_files.configure(text=self._t("open_files_btn"))
        self.btn_open_dir.configure(text=self._t("open_dir_btn"))
        self.header_frame.configure(text=self._t("mail_info"))
        self.body_wrap.configure(text=self._t("body"))
        self.lang_label.configure(text=self._t("language_label"))
        for key, lbl in self._field_name_labels.items():
            lbl.configure(text=self._t(f"field_{key}"))
        self.btn_export.configure(text=self._t("export_btn"))
        self.btn_reload.configure(text=self._t("reload_btn"))
        self.btn_close.configure(text=self._t("close_btn"))
        self._lang_var.set("English" if self.lang == "en" else "中文")
        self._refresh_export_button()
        if not self.files:
            self._set_body_text(self._t("empty_body_hint"))
            self.btn_reload.configure(state="disabled")
        else:
            self.btn_reload.configure(state="normal")
        self.win.after_idle(self._update_wraplengths)

    def _refresh_export_button(self) -> None:
        has_atts = False
        if self._message is not None:
            try:
                has_atts = len(self._message.attachments or []) > 0
            except Exception:
                has_atts = False
        try:
            self.btn_export.configure(state="normal" if has_atts else "disabled")
        except Exception:
            pass

    def _on_lang_change(self, _event=None) -> None:
        self.lang = "zh" if self._lang_var.get() == "中文" else "en"
        _save_lang(self.lang)
        self._apply_language()
        # 重新渲染当前邮件，同步刷新「无附件」/解析失败等动态提示
        self._reload()

    # ---- 显示某封 ----
    def _show(self, idx: int) -> None:
        path = self.files[idx]
        self._current_idx = idx
        self._current_path = path
        self._close_message()
        try:
            suffix = path.suffix.lower()
            if suffix == ".mai":
                msg = parse_mai_file(str(path))
            elif suffix == ".eml":
                msg = parse_eml_file(str(path))
            else:
                msg = extract_msg.Message(str(path))
            self._message = msg
        except Exception:
            self._message = None
            self._refresh_export_button()
            for lbl in self._labels.values():
                lbl.configure(text="—")
            self._set_body_text(self._t("parse_error"))
            return
        values = {
            "file": path.name,
            "subject": _field(lambda: msg.subject),
            "sender": _field(lambda: msg.sender),
            "to": _field(lambda: msg.to),
            "cc": _field(lambda: msg.cc),
            "date": _field(lambda: str(msg.date or "")),
            "attachments": "",
        }
        try:
            atts = [_attachment_display_name(a, i)
                    for i, a in enumerate(msg.attachments or [])]
            values["attachments"] = ", ".join(atts) if atts else self._t("no_attachments")
        except Exception:
            values["attachments"] = self._t("attachments_error")
        for key, lbl in self._labels.items():
            lbl.configure(text=values[key])
        try:
            body = _clean_text(msg.body or "").replace("\r\n", "\n").replace("\r", "\n").rstrip()
        except Exception:
            body = self._t("body_decode_error")
        self._set_body_text(body)
        self._refresh_export_button()
        self.btn_reload.configure(state="normal")

    def _on_tree(self, tree) -> None:
        sel = tree.selection()
        if sel:
            idx = int(tree.index(sel[0]))
            if idx != getattr(self, "_current_idx", -1):
                self._show(idx)

    def _reload(self) -> None:
        if self.files and 0 <= getattr(self, "_current_idx", -1) < len(self.files):
            self._show(self._current_idx)

    def _export(self) -> None:
        if self._message is None or self._current_path is None:
            return
        try:
            atts_list = list(self._message.attachments or [])
        except Exception:
            atts_list = []
        if not atts_list:
            return
        path = self._current_path
        folder = filedialog.askdirectory(
            title=self._t("export_dialog_title"), initialdir=str(path.parent))
        if not folder:
            return
        out = Path(folder) / "attachments" / path.stem
        out_root = out.resolve()
        try:
            out.mkdir(parents=True, exist_ok=True)
        except Exception as exc:  # noqa: BLE001
            messagebox.showerror(
                self._t("export_error_title"), f"{out}:\n{exc}")
            return
        n, errors = 0, []
        for i, a in enumerate(atts_list):
            fallback = f"attachment_{i + 1}"
            raw_name = fallback
            try:
                raw_name = a.longFilename or a.shortFilename or getattr(a, "name", None) or fallback
                name = _sanitize_filename(raw_name, fallback)
                data = a.data
                # 内嵌 MSG 邮件是 extract_msg.Message 对象，导出为标准 .eml 便于直接打开
                if isinstance(data, extract_msg.Message) or (
                    data is not None and hasattr(data, "asEmailMessage")
                    and not isinstance(data, (bytes, bytearray, memoryview))
                ):
                    eml_obj = data.asEmailMessage()
                    payload = eml_obj.as_bytes(policy=policy.SMTP)
                    name = str(Path(name).with_suffix(".eml"))
                elif isinstance(data, (bytes, bytearray, memoryview)):
                    payload = bytes(data)
                else:
                    raise ValueError(f"unsupported attachment data: {type(data).__name__}")

                target = _unique_path(out, name)
                # 二次确认解析后的真实路径不会跳出目标目录
                target.resolve().relative_to(out_root)
                target.write_bytes(payload)
                n += 1
            except Exception as exc:  # noqa: BLE001
                errors.append(f"{raw_name}: {exc}")

        if errors:
            details = "\n".join(errors[:6])
            if len(errors) > 6:
                details += f"\n... (+{len(errors) - 6})"
            messagebox.showwarning(
                self._t("export_error_title"),
                self._t("export_partial_msg").format(
                    n=n, m=len(errors), details=details, out=out))
        else:
            messagebox.showinfo(
                self._t("export_done_title"),
                self._t("export_done_msg").format(n=n, out=out))

    def run(self) -> None:
        self.win.mainloop()


def _default_geometry(win: Tk) -> str:
    """默认窗口尺寸居中落在屏幕工作区内，避免 720p 等小屏底部栏被任务栏遮挡。"""
    w_screen, h_screen = win.winfo_screenwidth(), win.winfo_screenheight()
    left, top, right, bottom = 0, 0, w_screen, h_screen - 40
    try:
        import ctypes
        from ctypes import wintypes
        rect = wintypes.RECT()
        if ctypes.windll.user32.SystemParametersInfoW(0x0030, 0, ctypes.byref(rect), 0):
            left, top, right, bottom = rect.left, rect.top, rect.right, rect.bottom
    except Exception:
        pass
    w = max(880, min(1100, right - left - 40))
    h = max(520, min(700, bottom - top - 45))
    x = left + max(0, (right - left - w) // 2)
    y = top + max(0, (bottom - top - h - 35) // 2)
    return f"{w}x{h}+{x}+{y}"


def _default_dir() -> Path:
    """打包后默认看 exe 所在目录；源码运行时看当前目录。"""
    if getattr(sys, "frozen", False):
        return Path(sys.executable).resolve().parent
    return Path.cwd()


def _icon_path(name: str) -> Path:
    """打包后图标在 _MEIPASS；源码运行时取脚本所在目录（不依赖 cwd）。"""
    if getattr(sys, "frozen", False):
        return Path(sys._MEIPASS) / name
    return Path(__file__).resolve().parent / name


_MAIL_EXTS = (".msg", ".mai", ".eml")


def _scan_dir(base: Path) -> list[Path]:
    """递归扫描目录下所有支持格式的邮件文件（后缀大小写不敏感）。"""
    try:
        files = [f for f in base.rglob("*")
                 if f.is_file() and f.suffix.lower() in _MAIL_EXTS]
        files.sort(key=lambda x: str(x.relative_to(base)).lower())
        return files
    except Exception:
        return []


def _collect(target: str | None) -> list[Path]:
    if target:
        p = Path(target)
        if p.is_file() and p.suffix.lower() in _MAIL_EXTS:
            # 打开单个文件时把同目录邮件一并放进左侧列表，方便切换查看
            siblings = _scan_dir(p.parent)
            rp = p.resolve()
            if not any(s.resolve() == rp for s in siblings):
                siblings.insert(0, p)
            return siblings
        if p.is_dir():
            return _scan_dir(p)
    return _scan_dir(_default_dir())


def main() -> None:
    target = sys.argv[1] if len(sys.argv) > 1 else None
    # 找不到邮件也正常打开主界面，由用户在界面里点击「打开文件/打开目录」加载
    files = _collect(target)
    initial_index = 0
    if target and Path(target).is_file():
        rf = Path(target).resolve()
        for i, f in enumerate(files):
            try:
                if f.resolve() == rf:
                    initial_index = i
                    break
            except Exception:
                continue
    MsgViewer(files, initial_index=initial_index).run()


if __name__ == "__main__":
    main()
