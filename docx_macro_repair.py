#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
docx_macro_repair.py — xử lý 3 đuôi file, tất cả đều ra .docx thật:

  1. .docm  -> dựng lại thành .docx (bỏ macro), xoá file .docm gốc.
  2. .docx  bị đổi đuôi từ .docm mà chưa gỡ sạch (main part macroEnabled,
     còn word/vbaProject.bin, customUI, customXml nhúng blob, rels trỏ tới
     attachedTemplate...) -> dựng lại package thành .docx sạch, ghi đè tại chỗ.
  3. .doc
     - nếu thực chất là package OOXML (docm/docx bị đổi đuôi) -> dựng lại, ra .docx.
     - nếu là .doc nhị phân (OLE/CFB) -> convert qua Word COM với macro bị
       disable tuyệt đối (AutomationSecurity = 3).

Các đuôi khác (.rtf, .dotx, .dotm, .pdf, .xlsx...) KHÔNG đụng tới.

Giữ nguyên word/document.xml (text, bảng, style, ảnh). Chỉ bỏ phần thực thi:
vbaProject, vbaData, customUI (ribbon onLoad), customXml chứa blob base64/pcpp,
_xmlsignatures, webextensions, w:attachedTemplate và các relationship tương ứng.
word/embeddings + word/activeX được GIỮ (tham chiếu inline, xoá sẽ hỏng file)
và chỉ cảnh báo.

Đường dẫn Unicode/tiếng Việt nhiều khoảng cách, path > 260 ký tự (\\\\?\\ prefix).

CLI:
  python docx_macro_repair.py [PATH ...] [--no-backup] [--dry-run] [--no-recursive]
                             [--no-word] [--quarantine DIR] [--inspect] [--quiet] [--gui]

Không truyền PATH -> mở GUI.
"""

from __future__ import annotations

import argparse
import io
import os
import re
import shutil
import stat
import subprocess
import sys
import tempfile
import threading
import traceback
import zipfile
from dataclasses import dataclass, field
from typing import Iterable, List, Optional, Tuple
from urllib.parse import unquote
import xml.etree.ElementTree as ET

# --------------------------------------------------------------------------- #
# định danh ứng dụng (CI đọc 2 hằng số này để build + đặt tag release)
# --------------------------------------------------------------------------- #
APP_NAME = "Docx Macro Repair"
APP_VERSION = "1.2.0"

# --------------------------------------------------------------------------- #
# hằng số định dạng
# --------------------------------------------------------------------------- #
CT_DOCX = "application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"
CT_DOCM = "application/vnd.ms-word.document.macroEnabled.main+xml"
CT_DOTX = "application/vnd.openxmlformats-officedocument.wordprocessingml.template.main+xml"
CT_DOTM = "application/vnd.ms-word.template.macroEnabledTemplate.main+xml"

MACRO_MAIN_CT = {CT_DOCM, CT_DOTM, "application/vnd.ms-word.document.macroEnabledTemplate.main+xml"}
TEMPLATE_MAIN_CT = {CT_DOTX, CT_DOTM}

REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships"
CT_NS = "http://schemas.openxmlformats.org/package/2006/content-types"

# relationship type bị bỏ (so khớp chuỗi con, lowercase)
DROP_REL_TYPES = (
    "vbaproject", "vbadata", "customui", "ui/extensibility",
    "attachedtemplate",
)

DROP_PART_PREFIX = (
    "word/vbaproject", "word/vbadata", "customui/",
    "_xmlsignatures/", "word/webextensions/",
)

# part nguy hiểm nhưng KHÔNG tự ý bỏ (được tham chiếu inline -> xoá sẽ hỏng file)
WARN_PART_PREFIX = ("word/embeddings/", "word/activex/")

# CHỈ 3 đuôi này được quét:
#   .docx  -> sửa tại chỗ nếu còn sót macro
#   .docm  -> dựng lại thành .docx
#   .doc   -> package OOXML thì dựng lại; .doc nhị phân thì convert qua Word
WORD_EXT_IN = {".docx", ".docm", ".doc"}
WORD_EXT_OUT = ".docx"

QUARANTINE_NAME = "_quarantine_docx"

# base64/blob nhúng trong customXml (mẫu pcpp/BMP-shellcode)
RE_B64_BLOB = re.compile(rb"[A-Za-z0-9+/]{8192,}={0,2}")
RE_PCPP = re.compile(rb"<pcpp\b", re.I)

# field nguy hiểm (chỉ cảnh báo, không sửa nội dung)
RE_DDE_FIELD = re.compile(rb'(?:DDEAUTO|DDE|INCLUDETEXT|INCLUDEPICTURE)\s', re.I)
RE_ALTCHUNK = rb"<w:altChunk"


# --------------------------------------------------------------------------- #
# tiện ích đường dẫn Windows (Unicode, khoảng cách, >260 ký tự)
# --------------------------------------------------------------------------- #
def hp(p: os.PathLike | str) -> str:
    """Chuẩn hoá path tuyệt đối; thêm \\\\?\\ trên Windows khi dài, hỗ trợ Unicode."""
    s = os.path.abspath(os.fspath(p))
    if os.name != "nt":
        return s
    s = os.path.normpath(s)
    if s.startswith("\\\\?\\"):
        return s
    if s.startswith("\\\\"):
        return "\\\\?\\UNC\\" + s[2:]
    if len(s) >= 240:
        return "\\\\?\\" + s
    return s


def ensure_writable(path: str) -> None:
    try:
        p = hp(path)
        if os.path.exists(p) and not os.access(p, os.W_OK):
            os.chmod(p, stat.S_IWRITE | stat.S_IREAD)
    except OSError:
        pass


def unique_path(path: str) -> str:
    if not os.path.exists(hp(path)):
        return path
    base, ext = os.path.splitext(path)
    for i in range(1, 1000):
        cand = f"{base} ({i}){ext}"
        if not os.path.exists(hp(cand)):
            return cand
    raise RuntimeError(f"không tìm được tên trống cho {path}")


# --------------------------------------------------------------------------- #
# log
# --------------------------------------------------------------------------- #
class Log:
    def __init__(self, quiet: bool = False, sink=None):
        self.quiet = quiet
        self.sink = sink
        self.lines: List[str] = []
        self.lock = threading.Lock()

    def __call__(self, msg: str = "", level: str = "info") -> None:
        prefix = {"info": "", "ok": "[+] ", "warn": "[!] ", "err": "[x] ", "skip": "[-] "}.get(level, "")
        line = f"{prefix}{msg}"
        with self.lock:
            self.lines.append(line)
            if not self.quiet:
                try:
                    print(line, flush=True)
                except Exception:
                    pass
            if self.sink:
                try:
                    self.sink(line)
                except Exception:
                    pass


# --------------------------------------------------------------------------- #
# đọc / sửa package OOXML
# --------------------------------------------------------------------------- #
def _read_part(zf: zipfile.ZipFile, name: str) -> bytes:
    return zf.read(name)


def _main_part_ct(ct_xml: bytes) -> Optional[str]:
    try:
        root = ET.fromstring(ct_xml)
    except ET.ParseError:
        return None
    for el in root:
        if el.tag == f"{{{CT_NS}}}Override" and el.get("PartName", "").lstrip("/") == "word/document.xml":
            return el.get("ContentType")
    return None


def _is_ole(data: bytes) -> bool:
    return data[:8] == b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1"


def _ole_kind(data: bytes) -> str:
    if b"EncryptedPackage" in data[:0x2000] + data[-0x2000:]:
        return "encrypted"
    return "ole"


@dataclass
class Finding:
    path: str
    kind: str            # macro | template | clean | broken | stub | encrypted | legacy
    reasons: List[str] = field(default_factory=list)
    ext: str = ""


def inspect(path: str) -> Finding:
    ext = os.path.splitext(path)[1].lower()
    try:
        with open(hp(path), "rb") as f:
            head = f.read(8)
    except OSError as e:
        return Finding(path, "broken", [f"không đọc được: {e}"], ext)

    if head.startswith(b"{\\rtf"):
        return Finding(path, "legacy", ["RTF — không thuộc phạm vi (chỉ docx/docm)"], ext)

    if _is_ole(head):
        with open(hp(path), "rb") as f:
            data = f.read(0x4000)
        if _ole_kind(data) == "encrypted":
            return Finding(path, "encrypted", ["OLE/CFB mã hoá bằng mật khẩu"], ext)
        return Finding(path, "legacy",
                       [".doc nhị phân (OLE/CFB) -> convert qua Word, macro bị disable"], ext)

    if head[:4] != b"PK\x03\x04":
        return Finding(path, "broken", ["không phải ZIP/OOXML"], ext)

    try:
        with zipfile.ZipFile(hp(path)) as zf:
            names = zf.namelist()
            low = {n.lower() for n in names}
            if "word/document.xml" not in low:
                reasons = ["ZIP nhưng không có word/document.xml"]
                if any(n.lower().startswith("drs/") for n in names):
                    reasons = ["file rỗng: chỉ có part drs/ (Office down-rev drawing stub), "
                               "không có word/document.xml — nội dung không tồn tại trong file"]
                elif any(n.lower() in ("[content_types].xml", "_rels/.rels") for n in names):
                    reasons = ["package không có main document part (file bị cắt/đóng gói sai)"]
                return Finding(path, "stub", reasons, ext)
            ct = b""
            if "[Content_Types].xml" in names:
                ct = _read_part(zf, "[Content_Types].xml")
            main_ct = _main_part_ct(ct)
            reasons: List[str] = []
            kind = "clean"
            has_vba = "word/vbproject.bin" in low or "word/vbaproject.bin" in low
            if has_vba:
                reasons.append("có word/vbaProject.bin")
            if main_ct in MACRO_MAIN_CT:
                reasons.append(f"main part = {main_ct.rsplit('/', 1)[-1]} (docm)")
                kind = "macro"
            if any(n.startswith("customui/") for n in low):
                reasons.append("có customUI (ribbon callback onLoad)")
                kind = "macro"
            for n in names:
                if n.lower().startswith("customxml/") and n.lower().endswith(".xml"):
                    blob = _read_part(zf, n)
                    if RE_PCPP.search(blob) or RE_B64_BLOB.search(blob) or len(blob) > 262144:
                        reasons.append(f"customXml nhúng blob: {n} ({len(blob)} B)")
                        kind = "macro"
            if has_vba:
                kind = "macro"
            if kind == "clean" and main_ct in TEMPLATE_MAIN_CT:
                kind = "template"
                reasons.append("main part là template")
            if kind == "clean" and ext != WORD_EXT_OUT:
                kind = "template"
                reasons.append(f"đuôi {ext} -> cần .docx")
            if kind != "clean" and not reasons:
                reasons.append("cần chuẩn hoá sang docx")
            return Finding(path, kind, reasons, ext)
    except zipfile.BadZipFile as e:
        return Finding(path, "broken", [f"zip hỏng: {e}"], ext)
    except OSError as e:
        return Finding(path, "broken", [f"lỗi đọc: {e}"], ext)


@dataclass
class BuildStats:
    dropped: List[str] = field(default_factory=list)
    patched: List[str] = field(default_factory=list)
    warnings: List[str] = field(default_factory=list)


def _fix_content_types(ct_xml: bytes, dropped_low: set, stats: BuildStats,
                       existing_low: Optional[set] = None) -> bytes:
    text = ct_xml.decode("utf-8", "strict")

    def repl_override(m: re.Match) -> str:
        tag = m.group(0)
        part = (re.search(r'PartName="([^"]+)"', tag) or [None, ""])[1]
        ctype = (re.search(r'ContentType="([^"]+)"', tag) or [None, ""])[1]
        lowpart = part.lstrip("/").lower()
        if lowpart in dropped_low:
            return ""
        if ctype in MACRO_MAIN_CT or ctype == CT_DOTX:
            stats.patched.append(f"ContentType {part}: {ctype.rsplit('/', 1)[-1]} -> document.main")
            return tag.replace(ctype, CT_DOCX)
        if ctype == "application/vnd.ms-office.vbaProject" or ctype.startswith("application/vnd.ms-office.vba"):
            return ""
        # Override trỏ tới part không tồn tại (file bị gỡ dở) -> bỏ
        if existing_low is not None and lowpart and lowpart not in existing_low:
            stats.dropped.append(f"Override {part} (part không tồn tại)")
            return ""
        return tag

    text = re.sub(r"<Override\b[^>]*/>", repl_override, text)
    # bỏ Default vbaProject/bin nếu không còn part
    text = re.sub(r'<Default\b[^>]*Extension="bin"[^>]*ContentType="application/vnd\.ms-office\.vbaProject"[^>]*/>', "", text)
    if 'PartName="/word/document.xml"' in text and CT_DOCX not in text:
        stats.warnings.append("không thấy Override main part, chèn mới")
        text = text.replace(
            "</Types>",
            f'<Override PartName="/word/document.xml" ContentType="{CT_DOCX}"/></Types>',
        )
    return text.encode("utf-8")


def _rels_base_dir(rels_name: str) -> str:
    """'word/_rels/document.xml.rels' -> 'word';  '_rels/.rels' -> ''"""
    d = rels_name.replace("\\", "/")
    d = d.rsplit("/", 2)[0] if "/_rels/" in d else ""
    return d.strip("/")


def _fix_rels(rels_xml: bytes, rels_name: str, dropped_targets_low: set, stats: BuildStats,
              existing_low: Optional[set] = None) -> bytes:
    import posixpath

    ET.register_namespace("", REL_NS)
    root = ET.fromstring(rels_xml)
    base = _rels_base_dir(rels_name)
    removed = []
    dangling_dropped = 0
    for rel in list(root):
        rtype = (rel.get("Type") or "").lower()
        target = (rel.get("Target") or "").lstrip("/")
        tlow = target.lower()
        resolved = tlow
        if rel.get("TargetMode") != "External" and tlow:
            resolved = posixpath.normpath(posixpath.join(base, tlow)).lower().lstrip("/")
        bean = any(t in rtype for t in DROP_REL_TYPES)
        gone = resolved in dropped_targets_low or tlow in dropped_targets_low
        dangling = False
        if existing_low is not None and rel.get("TargetMode") != "External" and resolved:
            cands = {resolved, tlow, unquote(resolved), unquote(tlow)}
            cands = {c.lstrip("/") for c in cands if c}
            dangling = not (cands & existing_low)
        if bean or gone or dangling:
            root.remove(rel)
            kind = rel.get("Type", "").rsplit("/", 1)[-1]
            if dangling and not bean and not gone:
                stats.dropped.append(f"rel {rel.get('Id')} ({kind}) -> {target} (part không tồn tại)")
                dangling_dropped += 1
            else:
                removed.append((rel.get("Id"), kind, target))
    if not removed and not dangling_dropped:
        return rels_xml
    for rid, kind, target in removed:
        stats.dropped.append(f"rel {rid} ({kind}) -> {target}")
    body = ET.tostring(root, encoding="utf-8", xml_declaration=False)
    return b'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n' + body


def _strip_attached_template(part: str, data: bytes, stats: BuildStats) -> bytes:
    if part == "word/settings.xml":
        new = re.sub(rb"<w:attachedTemplate\b[^>]*/>", b"", data)
        if new != data:
            stats.dropped.append("settings.xml: w:attachedTemplate")
        return new
    return data


def _clean_document_markup(part: str, data: bytes, stats: BuildStats) -> bytes:
    if part in ("word/document.xml", "word/document2.xml") or re.match(r"word/(header|footer)\d*\.xml$", part):
        if RE_DDE_FIELD.search(data):
            stats.warnings.append(f"{part}: có field DDE/INCLUDETEXT (giữ nguyên nội dung, chỉ cảnh báo)")
        if RE_ALTCHUNK in data:
            stats.warnings.append(f"{part}: có w:altChunk (kiểm tra thủ công)")
    return data


def build_clean_package(src_bytes: bytes, stats: BuildStats) -> bytes:
    zin = zipfile.ZipFile(io.BytesIO(src_bytes))
    infos = zin.infolist()
    names = [i.filename for i in infos]

    # part nguy hiểm nhưng giữ lại để không phá tham chiếu inline
    for n in names:
        if n.lower().startswith(WARN_PART_PREFIX):
            stats.warnings.append(f"có part nhúng {n} (giữ nguyên, cần kiểm tra thủ công)")

    # part bị bỏ
    drop: set = set()
    for n in names:
        low = n.lower()
        if low.startswith(DROP_PART_PREFIX):
            drop.add(n)
            stats.dropped.append(f"part {n}")
    # customXml blob
    for n in names:
        if n.lower().startswith("customxml/") and n.lower().endswith(".xml") and n not in drop:
            blob = zin.read(n)
            if RE_PCPP.search(blob) or RE_B64_BLOB.search(blob) or len(blob) > 262144:
                drop.add(n)
                stats.dropped.append(f"part {n} (blob {len(blob)} B)")

    # rels tương ứng của part bị bỏ
    for n in names:
        if not n.lower().endswith(".rels"):
            continue
        low = n.lower()
        if low == "_rels/.rels":
            continue
        base = low.replace("_rels/", "").removesuffix(".rels")
        if base in {d.lower() for d in drop}:
            drop.add(n)
            stats.dropped.append(f"part {n}")

    out = io.BytesIO()
    kept_low = {n.lower() for n in names if n not in drop}
    with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED, compresslevel=6) as zout:
        for info in infos:
            name = info.filename
            if name in drop:
                continue
            data = zin.read(name)
            low = name.lower()
            if low == "[content_types].xml":
                dropped_low = {d.lstrip("/").lower() for d in drop}
                data = _fix_content_types(data, dropped_low, stats, kept_low)
            elif low.endswith(".rels"):
                dropped_low = {d.lower() for d in drop}
                data = _fix_rels(data, name, dropped_low, stats, kept_low)
            elif low == "word/settings.xml":
                data = _strip_attached_template(name, data, stats)
            data = _clean_document_markup(name, data, stats)
            zi = zipfile.ZipInfo(name, date_time=info.date_time)
            zi.compress_type = zipfile.ZIP_DEFLATED
            zi.external_attr = info.external_attr or 0o600 << 16
            zout.writestr(zi, data)
    return out.getvalue()


def validate_package(path: str) -> Tuple[bool, List[str]]:
    problems: List[str] = []
    try:
        with zipfile.ZipFile(hp(path)) as zf:
            bad = zf.testzip()
            if bad:
                problems.append(f"zip CRC lỗi: {bad}")
            names = zf.namelist()
            low = {n.lower() for n in names}
            if "word/document.xml" not in low:
                problems.append("thiếu word/document.xml")
            for n in names:
                if n.lower().endswith((".xml", ".rels")):
                    try:
                        ET.fromstring(zf.read(n))
                    except ET.ParseError as e:
                        problems.append(f"XML hỏng {n}: {e}")
            if any(n.lower().startswith(DROP_PART_PREFIX) for n in names):
                problems.append("vẫn còn part thực thi")
            if "[Content_Types].xml" in names:
                ct = _main_part_ct(zf.read("[Content_Types].xml"))
                if ct != CT_DOCX:
                    problems.append(f"main content type = {ct}")
    except (zipfile.BadZipFile, OSError) as e:
        problems.append(f"không mở lại được: {e}")
    return (not problems), problems


# --------------------------------------------------------------------------- #
# convert .doc nhị phân qua Word COM (macro bị disable tuyệt đối)
# --------------------------------------------------------------------------- #
WORD_PS = r"""
$ErrorActionPreference = 'Stop'
$src = $env:DOCR_SRC
$dst = $env:DOCR_DST
$word = New-Object -ComObject Word.Application
$word.Visible = $false
$word.DisplayAlerts = 0
$word.AutomationSecurity = 3   # msoAutomationSecurityForceDisable
try {
    $doc = $word.Documents.Open($src, $false, $true)
    $doc.SaveAs2($dst, 16)     # wdFormatXMLDocument -> .docx
    $doc.Close($false)
} finally {
    $word.Quit()
    [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($word)
}
"""


def word_convert(src: str, dst: str, timeout: int = 300) -> Tuple[bool, str]:
    if os.name != "nt":
        return False, "Word COM chỉ có trên Windows"
    import base64
    payload = base64.b64encode(WORD_PS.encode("utf-16-le")).decode("ascii")
    env = dict(os.environ)
    env["DOCR_SRC"] = hp(src)
    env["DOCR_DST"] = hp(dst)
    try:
        cp = subprocess.run(
            ["powershell", "-NoProfile", "-NonInteractive", "-ExecutionPolicy", "Bypass",
             "-EncodedCommand", payload],
            capture_output=True, timeout=timeout, env=env, text=True,
            encoding="utf-8", errors="replace",
            creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0),
        )
    except FileNotFoundError:
        return False, "không tìm thấy powershell"
    except subprocess.TimeoutExpired:
        return False, "Word quá thời gian chờ"
    if cp.returncode != 0 or not os.path.exists(hp(dst)):
        err = (cp.stderr or cp.stdout or "").strip().splitlines()
        return False, err[-1] if err else f"mã lỗi {cp.returncode}"
    return True, ""


# --------------------------------------------------------------------------- #
# xử lý 1 file
# --------------------------------------------------------------------------- #
@dataclass
class Stats:
    scanned: int = 0
    repaired: int = 0        # .docx chứa nội dung docm -> sửa tại chỗ
    renamed: int = 0         # .docm / .doc (package OOXML) -> .docx
    converted: int = 0       # .doc nhị phân -> .docx qua Word
    clean: int = 0
    failed: int = 0
    skipped: int = 0

    def line(self) -> str:
        return (f"quét {self.scanned} | sửa {self.repaired} | đổi tên {self.renamed} | "
                f"convert {self.converted} | sạch {self.clean} | lỗi {self.failed} | bỏ qua {self.skipped}")


def _write_atomic(target: str, data: bytes) -> None:
    d = os.path.dirname(hp(target)) or "."
    ensure_writable(target)
    fd, tmp = tempfile.mkstemp(prefix=".docr_", suffix=".tmp", dir=d)
    try:
        with os.fdopen(fd, "wb") as f:
            f.write(data)
            f.flush()
            os.fsync(f.fileno())
        os.replace(tmp, hp(target))
    except Exception:
        try:
            os.unlink(tmp)
        except OSError:
            pass
        raise


def _apply_mtime(src: str, dst: str) -> None:
    try:
        st = os.stat(hp(src))
        os.utime(hp(dst), (st.st_atime, st.st_mtime))
    except OSError:
        pass


def quarantine_copy(src: str, root: str, qdir: str) -> None:
    rel = os.path.relpath(src, root)
    dst = os.path.join(qdir, rel)
    os.makedirs(os.path.dirname(hp(dst)) or ".", exist_ok=True)
    if os.path.exists(hp(dst)):
        dst = unique_path(dst)
    shutil.copy2(hp(src), hp(dst))


def process_file(path: str, root: str, *, backup: bool, qdir: str,
                 allow_word: bool, log: Log, stats: Stats, dry_run: bool) -> None:
    stats.scanned += 1
    f = inspect(path)
    rel = os.path.relpath(path, root)

    if f.kind == "broken":
        stats.failed += 1
        log(f"{rel}: BỎ QUA — {', '.join(f.reasons)}", "err")
        return
    if f.kind == "stub":
        stats.skipped += 1
        log(f"{rel}: FILE RỖNG, không sửa — {', '.join(f.reasons)}", "warn")
        return
    if f.kind == "encrypted":
        stats.skipped += 1
        log(f"{rel}: file mã hoá bằng mật khẩu, không xử lý được (mở bằng Word rồi Save As .docx)", "skip")
        return

    if f.kind == "clean" and f.ext == WORD_EXT_OUT:
        stats.clean += 1
        log(f"{rel}: đã là docx sạch", "skip")
        return

    base = os.path.splitext(path)[0]
    target = base + WORD_EXT_OUT
    if os.path.normcase(target) == os.path.normcase(path) and f.kind == "clean":
        stats.clean += 1
        return
    if os.path.normcase(target) != os.path.normcase(path) and os.path.exists(hp(target)):
        target = unique_path(target)

    if dry_run:
        log(f"{rel}: [dry-run] sẽ xử lý ({f.kind}) -> {os.path.basename(target)}")
        return

    try:
        # .doc nhị phân: convert qua Word (macro disabled), rồi hậu kiểm gỡ macro sót
        if f.kind == "legacy":
            if not allow_word:
                stats.skipped += 1
                log(f"{rel}: cần Word để convert .doc -> .docx (đang tắt --no-word)", "skip")
                return
            # Word ghi ra file tạm cùng thư mục rồi mới thay vào đích
            d = os.path.dirname(hp(target)) or "."
            fd, tmp_dst = tempfile.mkstemp(prefix=".docr_w_", suffix=".docx", dir=d)
            os.close(fd)
            os.unlink(tmp_dst)
            ok, err = word_convert(path, tmp_dst)
            if not ok:
                try:
                    os.unlink(tmp_dst)
                except OSError:
                    pass
                stats.failed += 1
                log(f"{rel}: convert .doc thất bại — {err}", "err")
                return
            # Word có thể để lại macro nếu nguồn là docm-đổi-đuôi
            try:
                with open(hp(tmp_dst), "rb") as fh:
                    raw = fh.read()
                if raw[:4] == b"PK\x03\x04":
                    with zipfile.ZipFile(io.BytesIO(raw)) as zf:
                        if any(n.lower().startswith(DROP_PART_PREFIX) for n in zf.namelist()):
                            st = BuildStats()
                            _write_atomic(tmp_dst, build_clean_package(raw, st))
            except Exception as e:
                log(f"{rel}: hậu kiểm docx lỗi — {e}", "warn")
            if backup:
                quarantine_copy(path, root, qdir)
            ensure_writable(target)
            os.replace(hp(tmp_dst), hp(target))
            _apply_mtime(path, target)
            if os.path.normcase(target) != os.path.normcase(path):
                ensure_writable(path)
                os.remove(hp(path))
            stats.converted += 1
            log(f"{rel}: .doc -> {os.path.basename(target)} (Word, macro disabled)", "ok")
            okv, probs = validate_package(target)
            if not okv:
                stats.failed += 1
                log(f"    kiểm tra sau convert: {', '.join(probs)}", "warn")
            return

        # package OOXML: dựng lại thành docx sạch
        with open(hp(path), "rb") as fh:
            raw = fh.read()
        st = BuildStats()
        new = build_clean_package(raw, st)
        if backup:
            quarantine_copy(path, root, qdir)
        _write_atomic(target, new)
        _apply_mtime(path, target)
        if os.path.normcase(target) != os.path.normcase(path):
            ensure_writable(path)
            os.remove(hp(path))

        okv, probs = validate_package(target)
        if not okv:
            stats.failed += 1
            log(f"{rel}: dựng lại nhưng kiểm tra lỗi — {', '.join(probs)}", "err")
            return
        detail = f"{'; '.join(st.dropped[:4])}{'...' if len(st.dropped) > 4 else ''}"
        if f.ext != WORD_EXT_OUT:
            stats.renamed += 1
            log(f"{rel}: {f.ext} -> {os.path.basename(target)}"
                f"{f' ({detail})' if detail else ''}", "ok")
        else:
            stats.repaired += 1
            log(f"{rel}: sửa docm-đổi-đuôi tại chỗ ({detail})", "ok")
        for w in st.warnings:
            log(f"    {w}", "warn")
    except PermissionError as e:
        stats.failed += 1
        log(f"{rel}: KHÔNG GHI ĐƯỢC (file đang mở trong Word?) — {e}", "err")
    except Exception as e:
        stats.failed += 1
        log(f"{rel}: LỖI — {e}", "err")


# --------------------------------------------------------------------------- #
# quét folder
# --------------------------------------------------------------------------- #
def iter_files(root: str, recursive: bool) -> Iterable[str]:
    root = hp(root)
    if os.path.isfile(root):
        yield root
        return
    for dirpath, dirnames, filenames in os.walk(root):
        dirnames[:] = [d for d in dirnames if d.lower() != QUARANTINE_NAME]
        for fn in filenames:
            ext = os.path.splitext(fn)[1].lower()
            if ext not in WORD_EXT_IN:
                continue
            if fn.startswith("~$"):
                continue
            yield os.path.join(dirpath, fn)
        if not recursive:
            break


def scan_roots(roots: List[str], *, recursive: bool, backup: bool, qdir: Optional[str],
               allow_word: bool, dry_run: bool, log: Log) -> Stats:
    stats = Stats()
    for root in roots:
        root = hp(root)
        if not os.path.exists(root):
            log(f"không tồn tại: {root}", "err")
            stats.failed += 1
            continue
        base_dir = root if os.path.isdir(root) else os.path.dirname(root)
        q = qdir or os.path.join(base_dir, QUARANTINE_NAME)
        if backup and not dry_run:
            os.makedirs(hp(q), exist_ok=True)
        log(f"=== {base_dir}")
        files = list(iter_files(root, recursive))
        log(f"    {len(files)} file .docx/.docm/.doc")
        for p in files:
            process_file(p, base_dir, backup=backup, qdir=q, allow_word=allow_word,
                         log=log, stats=stats, dry_run=dry_run)
    log("")
    log(stats.line(), "ok")
    return stats


# --------------------------------------------------------------------------- #
# GUI
# --------------------------------------------------------------------------- #
def run_gui() -> int:
    import tkinter as tk
    from tkinter import filedialog, messagebox, ttk

    root = tk.Tk()
    root.title(f"{APP_NAME} v{APP_VERSION} — docm -> docx")
    root.geometry("900x560")
    root.minsize(760, 460)

    try:
        root.iconbitmap(default="")
    except Exception:
        pass

    frm = ttk.Frame(root, padding=8)
    frm.pack(fill="x")

    ttk.Label(frm, text="Folder:").grid(row=0, column=0, sticky="w")
    path_var = tk.StringVar(value=os.getcwd())
    ent = ttk.Entry(frm, textvariable=path_var)
    ent.grid(row=0, column=1, columnspan=3, sticky="ew", padx=6)

    def browse():
        d = filedialog.askdirectory(title="Chọn folder cần quét")
        if d:
            path_var.set(d)

    ttk.Button(frm, text="Chọn...", command=browse).grid(row=0, column=4, sticky="e")
    frm.columnconfigure(1, weight=1)

    opt = ttk.Frame(root, padding=(8, 0, 8, 8))
    opt.pack(fill="x")
    bak_var = tk.BooleanVar(value=False)
    ttk.Checkbutton(opt, text="Sao lưu bản gốc (_quarantine_docx)", variable=bak_var).pack(side="left")

    out = tk.Text(root, height=24, wrap="none", font=("Consolas", 9))
    out.pack(fill="both", expand=True, padx=8, pady=(0, 8))
    sb = ttk.Scrollbar(out, orient="vertical", command=out.yview)
    out.configure(yscrollcommand=sb.set)
    sb.place(relx=1.0, rely=0.0, relheight=1.0, anchor="ne")

    status = tk.StringVar(value="sẵn sàng")
    ttk.Label(root, textvariable=status, padding=(8, 0, 8, 8), anchor="w").pack(fill="x")

    running = {"flag": False}

    def log_sink(line: str) -> None:
        root.after(0, lambda: (out.insert("end", line + "\n"), out.see("end")))

    def worker(path: str, bak: bool) -> None:
        log = Log(quiet=True, sink=log_sink)
        try:
            st = scan_roots([path], recursive=True, backup=bak, qdir=None,
                            allow_word=True, dry_run=False, log=log)
            msg = st.line()
        except Exception:
            log_sink("LỖI: " + traceback.format_exc())
            msg = "lỗi"
        finally:
            running["flag"] = False
            root.after(0, lambda: (status.set(msg), btn.configure(state="normal")))

    def start() -> None:
        if running["flag"]:
            return
        p = path_var.get().strip()
        if not p or not os.path.exists(hp(p)):
            messagebox.showerror("Lỗi", "Folder không tồn tại")
            return
        running["flag"] = True
        btn.configure(state="disabled")
        out.delete("1.0", "end")
        status.set("đang chạy...")
        t = threading.Thread(target=worker, args=(p, bak_var.get()), daemon=True)
        t.start()

    btns = ttk.Frame(root, padding=(8, 0, 8, 8))
    btns.pack(fill="x")
    btn = ttk.Button(btns, text="Chạy", command=start)
    btn.pack(side="right")
    ttk.Button(btns, text="Thoát", command=root.destroy).pack(side="right", padx=6)

    root.mainloop()
    return 0


# --------------------------------------------------------------------------- #
# main
# --------------------------------------------------------------------------- #
def report_file(path: str, log: Log) -> None:
    """--inspect: in cấu trúc package + kết luận, không sửa gì."""
    p = hp(path)
    log(f"=== {os.path.basename(path)}  ({os.path.getsize(p)} B)" if os.path.exists(p)
        else f"=== {path}  (KHÔNG TỒN TẠI)", "info")
    if not os.path.exists(p):
        return
    f = inspect(path)
    log(f"    kết luận: {f.kind.upper()} — {'; '.join(f.reasons) if f.reasons else 'ok'}")
    try:
        with zipfile.ZipFile(p) as zf:
            names = zf.namelist()
            main = None
            if "[Content_Types].xml" in names:
                main = _main_part_ct(zf.read("[Content_Types].xml"))
            log(f"    main content-type: {main}")
            for i in zf.infolist():
                log(f"    {i.file_size:>10}  {i.filename}")
    except (zipfile.BadZipFile, OSError) as e:
        log(f"    không phải ZIP/OOXML: {e}", "warn")


def main(argv: Optional[List[str]] = None) -> int:
    for stream in (sys.stdout, sys.stderr):
        try:
            stream.reconfigure(encoding="utf-8", errors="replace")
        except Exception:
            pass

    ap = argparse.ArgumentParser(
        description="Chuyển .docm/.doc -> .docx và sửa .docx bị đổi đuôi từ .docm (bỏ macro)")
    ap.add_argument("paths", nargs="*", help="folder hoặc file (mặc định: mở GUI)")
    ap.add_argument("--version", action="version", version=f"{APP_NAME} {APP_VERSION}")
    ap.add_argument("--no-backup", action="store_true", help="không sao lưu bản gốc (mặc định)")
    ap.add_argument("--backup", action="store_true", help="sao lưu bản gốc vào _quarantine_docx")
    ap.add_argument("--quarantine", default=None, help=f"thư mục sao lưu (mặc định <folder>/{QUARANTINE_NAME})")
    ap.add_argument("--no-recursive", action="store_true", help="chỉ folder hiện tại (mặc định: đệ quy)")
    ap.add_argument("--no-word", action="store_true", help="không convert .doc nhị phân qua Word")
    ap.add_argument("--dry-run", action="store_true", help="chỉ liệt kê, không ghi")
    ap.add_argument("--inspect", action="store_true", help="chỉ in cấu trúc file (chẩn đoán), không sửa")
    ap.add_argument("--quiet", action="store_true")
    ap.add_argument("--gui", action="store_true", help="mở giao diện")
    args = ap.parse_args(argv)

    if args.inspect:
        if not args.paths:
            ap.error("--inspect cần ít nhất 1 đường dẫn file")
        log = Log(quiet=args.quiet)
        for p in args.paths:
            report_file(p, log)
        return 0

    if args.gui or not args.paths:
        return run_gui()

    log = Log(quiet=args.quiet)
    st = scan_roots(args.paths, recursive=not args.no_recursive,
                    backup=args.backup and not args.no_backup,
                    qdir=args.quarantine, allow_word=not args.no_word,
                    dry_run=args.dry_run, log=log)
    return 0 if st.failed == 0 else 1


if __name__ == "__main__":
    sys.exit(main())
