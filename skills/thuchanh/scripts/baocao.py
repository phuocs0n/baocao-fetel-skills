#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
baocao.py - Dung bao cao Word/PDF dung mau cua Khoa Dien tu - Vien thong,
Truong DH Khoa hoc Tu nhien - DHQG TP.HCM (bo mau Rules_BaoCao).

File .docx mau cua Khoa la "khuon": trang bia, style, danh so CHUONG/BAI,
so trang (bia khong so, i ii iii..., 1 2 3...) duoc giu nguyen 100%.
Noi dung viet bang Markdown (xem reference/cu-phap.md).

    python baocao.py init  --loai doan|thuchanh|baitap [--so-bai N] [-o baocao.md]
    python baocao.py build baocao.md [-o BaoCao.docx] [--pdf] [--no-word] [--no-check]
    python baocao.py check BaoCao.docx
"""
from __future__ import annotations

import argparse
import copy
import datetime as dt
import math
import re
import shutil
import subprocess
import sys
import unicodedata
from pathlib import Path
from xml.sax.saxutils import escape

for _s in (sys.stdout, sys.stderr):
    try:
        _s.reconfigure(encoding="utf-8")
    except Exception:
        pass

try:
    import docx
    from docx.oxml import parse_xml
    from docx.shared import Cm
except ImportError:
    sys.exit("Thiếu thư viện python-docx. Cài đặt: pip install python-docx latex2mathml")

SKILL_DIR = Path(__file__).resolve().parent.parent
TEMPLATES = {
    "doan": "Mau_BaoCao_DoAnMonHoc.docx",
    "thuchanh": "Mau_BaoCao_ThucHanh.docx",
    "baitap": "Mau_BaoCao_ThucHanh.docx",
}
W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
M_NS = "http://schemas.openxmlformats.org/officeDocument/2006/math"
NSDECL = f'xmlns:w="{W_NS}" xmlns:m="{M_NS}"'
TEXT_W = 9355        # be rong vung chu (twip): A4 21 cm - le trai 2,5 - le phai 2
TABLE_W = 9072       # be rong bang nhu file mau (16 cm)
IMG_MAX_CM = 15.0    # be rong hinh mac dinh toi da
IMG_MAX_H_CM = 19.0

# Cau truc bat buoc (theo Quy_dinh_trinh_bay_BaoCao, PHAN 4)
DOAN_CH1 = ["Bối cảnh", "Lý do chọn đề tài", "Mục tiêu đề tài", "Đối tượng và phạm vi thực hiện",
            "Phương pháp thực hiện", "Bố cục báo cáo"]
DOAN_CH_LAST = ["Kết luận", "Hạn chế", "Hướng phát triển"]
TH_MUC = ["Mục tiêu", "Cơ sở lý thuyết", "Thiết bị, dụng cụ và phần mềm", "Trình tự thực hiện",
          "Kết quả", "Phân tích và nhận xét", "Trả lời câu hỏi", "Kết luận"]


def q(tag: str) -> str:
    pre, name = tag.split(":")
    return "{%s}%s" % ({"w": W_NS, "m": M_NS}[pre], name)


def nfc(s: str) -> str:
    return unicodedata.normalize("NFC", s or "")


def norm(s: str) -> str:
    return re.sub(r"\s+", " ", nfc(s)).strip().upper()


def X(s: str) -> str:
    return escape(s or "", {'"': "&quot;"})


# =============================================================== DOC MARKDOWN
def parse_source(text: str):
    """Tach phan thong tin trang bia (giua hai dong ---) va phan noi dung."""
    meta, members = {}, []
    lines = nfc(text).replace("\r\n", "\n").split("\n")
    start = 0
    if lines and lines[0].strip() == "---":
        try:
            end = next(i for i in range(1, len(lines)) if lines[i].strip() == "---")
        except StopIteration:
            sys.exit("Phần thông tin đầu file (giữa hai dòng ---) chưa được đóng bằng dòng ---")
        key = None
        for ln in lines[1:end]:
            if not ln.strip() or ln.lstrip().startswith("#"):
                continue
            m = re.match(r"^\s*-\s+(.*)$", ln)
            if m and key == "thanh_vien":
                parts = [p.strip() for p in m.group(1).split("|")]
                members.append((parts + ["", "", ""])[:3])
                continue
            m = re.match(r"^([A-Za-z_]+)\s*:\s*(.*)$", ln)
            if m:
                key = m.group(1).lower()
                val = m.group(2).strip()
                if len(val) >= 2 and val[0] == val[-1] and val[0] in "\"'":
                    val = val[1:-1]
                meta[key] = val
        start = end + 1
    return meta, members, lines[start:]


H_RE = re.compile(r"^(#{1,6})\s+(.+?)\s*#*\s*$")
IMG_RE = re.compile(r"^!\[(.*)\]\((.*?)\)\s*(\{[^}]*\})?\s*$")
TCAP_RE = re.compile(r"^(?:Bảng|Table)\s*:\s*(.+?)\s*(\{[^}]*\})?\s*$", re.I)
ROW_RE = re.compile(r"^\s*\|.*\|\s*$")
SEP_RE = re.compile(r"^\s*\|?\s*:?-{2,}:?\s*(\|\s*:?-{2,}:?\s*)*\|?\s*$")
LI_RE = re.compile(r"^(\s*)([-*+]|\d{1,2}[.)]|[a-zđ]\))\s+(.*)$")
REFLINE_RE = re.compile(r"^\[(\d+)\]\s*(.*)$")
ID_RE = re.compile(r"#((?:fig|tbl|eq):[\w\-]+)")
WIDTH_RE = re.compile(r"width\s*=\s*([\d.]+)\s*(cm|%)?")


def split_row(row: str):
    s = row.strip()
    if s.startswith("|"):
        s = s[1:]
    if s.endswith("|") and not s.endswith("\\|"):
        s = s[:-1]
    cells, cur, in_math, prev = [], "", False, ""
    for ch in s:  # khong tach o tai dau | nam trong $...$ hoac duoc viet \|
        if ch == "$" and prev != "\\":
            in_math = not in_math
        if ch == "|" and not in_math and prev != "\\":
            cells.append(cur)
            cur = ""
        else:
            cur += ch
        prev = ch
    cells.append(cur)
    return [c.strip().replace("\\|", "|") for c in cells]


def parse_blocks(lines):
    blocks, para = [], []
    pending_cap = None

    def flush():
        if para:
            blocks.append({"t": "p", "text": " ".join(x.strip() for x in para)})
            para.clear()

    i, in_comment = 0, False
    while i < len(lines):
        raw = lines[i]
        if in_comment:
            if "-->" in raw:
                in_comment = False
            i += 1
            continue
        ln = re.sub(r"<!--.*?-->", "", raw)
        if "<!--" in ln:
            ln = ln.split("<!--", 1)[0]
            in_comment = True
            if not ln.strip():
                flush()
                i += 1
                continue
        s = ln.strip()

        if s.startswith("```"):
            flush()
            code = []
            i += 1
            while i < len(lines) and not lines[i].strip().startswith("```"):
                code.append(lines[i].rstrip("\n"))
                i += 1
            blocks.append({"t": "code", "text": "\n".join(code)})
            i += 1
            continue
        if s.startswith("$$"):
            flush()
            rest = s[2:]
            if "$$" in rest:
                tex, attrs = rest.split("$$", 1)
            else:
                parts = [rest]
                i += 1
                while i < len(lines) and "$$" not in lines[i]:
                    parts.append(lines[i])
                    i += 1
                last = lines[i] if i < len(lines) else "$$"
                tail, attrs = last.split("$$", 1)
                parts.append(tail)
                tex = " ".join(p.strip() for p in parts)
            m = ID_RE.search(attrs)
            blocks.append({"t": "eq", "tex": tex.strip(), "id": m.group(1) if m else None})
            i += 1
            continue
        m = H_RE.match(ln)
        if m:
            flush()
            blocks.append({"t": "h", "lvl": len(m.group(1)), "text": m.group(2).strip()})
            i += 1
            continue
        m = IMG_RE.match(s)
        if m:
            flush()
            attrs = m.group(3) or ""
            mid, mw = ID_RE.search(attrs), WIDTH_RE.search(attrs)
            blocks.append({"t": "img", "cap": m.group(1).strip(), "src": m.group(2).strip(),
                           "id": mid.group(1) if mid else None,
                           "width": (float(mw.group(1)), mw.group(2) or "cm") if mw else None})
            i += 1
            continue
        m = TCAP_RE.match(s)
        if m and i + 1 < len(lines) and ROW_RE.match(lines[i + 1]):
            flush()
            mid = ID_RE.search(m.group(2) or "")
            pending_cap = {"cap": m.group(1).strip(), "id": mid.group(1) if mid else None}
            i += 1
            continue
        if ROW_RE.match(ln):
            flush()
            rows = []
            while i < len(lines) and ROW_RE.match(lines[i]):
                rows.append(lines[i])
                i += 1
            cells, aligns = [], None
            for r in rows:
                if SEP_RE.match(r):
                    aligns = []
                    for c in split_row(r):
                        c = c.strip()
                        aligns.append("center" if c.startswith(":") and c.endswith(":") else
                                      "left" if c.startswith(":") else "right" if c.endswith(":") else None)
                    continue
                cells.append(split_row(r))
            tb = {"t": "table", "rows": cells, "aligns": aligns or [], "cap": None, "id": None}
            if pending_cap:
                tb.update(pending_cap)
                pending_cap = None
            blocks.append(tb)
            continue
        m = LI_RE.match(ln)
        if m:
            flush()
            text = m.group(3).strip()
            i += 1
            while i < len(lines) and lines[i].strip() and lines[i][:1] in " \t" \
                    and not LI_RE.match(lines[i]) and not ROW_RE.match(lines[i]):
                text += " " + lines[i].strip()
                i += 1
            blocks.append({"t": "li", "lvl": len(m.group(1).expandtabs(4)) // 2,
                           "marker": m.group(2), "text": text})
            continue
        if not s:
            flush()
            i += 1
            continue
        if REFLINE_RE.match(s):
            flush()
        para.append(s)
        i += 1
    flush()
    return blocks


SPECIAL = {
    "LỜI CẢM ƠN": "loicamon", "LỜI CÁM ƠN": "loicamon", "TÓM TẮT": "tomtat", "ABSTRACT": "abstract",
    "DANH SÁCH CHỮ VIẾT TẮT": "viettat", "TÀI LIỆU THAM KHẢO": "tltk", "PHỤ LỤC": "phuluc",
    "MỤC LỤC": "auto", "DANH SÁCH HÌNH": "auto", "DANH SÁCH BẢNG": "auto",
}


def clean_h1(t: str) -> str:
    return re.sub(r"^(CHƯƠNG|BÀI)\s*\d+\s*[.:\-–]?\s*", "", nfc(t), flags=re.I).strip()


def clean_hn(t: str) -> str:
    return re.sub(r"^\d+(\.\d+)*\.?\s+", "", nfc(t)).strip()


def group_sections(blocks, warn):
    secs, cur = [], None
    for b in blocks:
        if b["t"] == "h" and b["lvl"] == 1:
            kind = SPECIAL.get(norm(b["text"]), "chuong")
            cur = {"kind": kind, "title": clean_h1(b["text"]), "blocks": []}
            if kind == "auto":
                warn(f"Bỏ qua mục '{b['text']}': mục này do script tự sinh.")
            secs.append(cur)
        elif cur is None:
            if b["t"] != "p" or b["text"].strip():
                warn("Nội dung đứng trước tiêu đề cấp 1 (#) đầu tiên bị bỏ qua.")
        else:
            cur["blocks"].append(b)
    return [s for s in secs if s["kind"] != "auto"]


# ============================================================ XML TIEN ICH
def run_xml(text: str, fmt=frozenset(), extra_rpr: str = "") -> str:
    rpr = ""
    if "b" in fmt:
        rpr += "<w:b/>"
    if "i" in fmt:
        rpr += "<w:i/>"
    rpr += extra_rpr
    if "sup" in fmt:
        rpr += '<w:vertAlign w:val="superscript"/>'
    elif "sub" in fmt:
        rpr += '<w:vertAlign w:val="subscript"/>'
    rpr = f"<w:rPr>{rpr}</w:rPr>" if rpr else ""
    out = []
    for j, part in enumerate(text.split("\t")):
        if j:
            out.append(f"<w:r>{rpr}<w:tab/></w:r>")
        if part:
            out.append(f'<w:r>{rpr}<w:t xml:space="preserve">{X(part)}</w:t></w:r>')
    return "".join(out)


def field_xml(instr: str, result_xml: str) -> str:
    return (f'<w:r><w:fldChar w:fldCharType="begin"/></w:r>'
            f'<w:r><w:instrText xml:space="preserve"> {X(instr)} </w:instrText></w:r>'
            f'<w:r><w:fldChar w:fldCharType="separate"/></w:r>{result_xml}'
            f'<w:r><w:fldChar w:fldCharType="end"/></w:r>')


def p_xml(inner: str, style: str | None = None, ppr: str = "") -> str:
    st = f'<w:pStyle w:val="{style}"/>' if style else ""
    return f"<w:p {NSDECL}><w:pPr>{st}{ppr}</w:pPr>{inner}</w:p>"


def E(xml: str):
    return parse_xml(xml)


# ============================================================ LATEX -> OMML
MML = "{http://www.w3.org/1998/Math/MathML}"
NARY = set("∑∏∐∫∬∭∮⋃⋂⨁⨂")
FUNC_LIM = {"lim", "max", "min", "sup", "inf", "liminf", "limsup", "arg max", "arg min"}


def _mr(text: str, plain: bool = False) -> str:
    if text is None or text == "":
        return ""
    sty = '<m:rPr><m:sty m:val="p"/></m:rPr>' if plain else ""
    return (f'<m:r>{sty}<w:rPr><w:rFonts w:ascii="Cambria Math" w:hAnsi="Cambria Math"/></w:rPr>'
            f'<m:t xml:space="preserve">{X(text)}</m:t></m:r>')


def _tag(n):
    return n.tag.replace(MML, "") if isinstance(n.tag, str) else ""


def _is_fence(n):
    return _tag(n) == "mo" and n.get("fence") == "true"


def _nary_info(n):
    t, k = _tag(n), list(n)
    base = k[0] if k else n
    if t == "mo" and (n.text or "").strip() in NARY:
        return (n.text.strip(), None, None)
    if t in ("msubsup", "munderover") and _tag(base) == "mo" and (base.text or "").strip() in NARY:
        return (base.text.strip(), k[1], k[2])
    if t in ("msub", "munder") and _tag(base) == "mo" and (base.text or "").strip() in NARY:
        return (base.text.strip(), k[1], None)
    if t in ("msup", "mover") and _tag(base) == "mo" and (base.text or "").strip() in NARY:
        return (base.text.strip(), None, k[1])
    return None


def _seq(kids) -> str:
    out, i = [], 0
    while i < len(kids):
        info = _nary_info(kids[i])
        if info:
            ch, sub, sup = info
            e = _om(kids[i + 1]) if i + 1 < len(kids) else ""
            loc = "subSup" if ch in "∫∬∭∮" else "undOvr"
            pr = f'<m:chr m:val="{X(ch)}"/><m:limLoc m:val="{loc}"/>'
            if sub is None:
                pr += '<m:subHide m:val="1"/>'
            if sup is None:
                pr += '<m:supHide m:val="1"/>'
            out.append(f"<m:nary><m:naryPr>{pr}</m:naryPr><m:sub>{_om(sub) if sub is not None else ''}</m:sub>"
                       f"<m:sup>{_om(sup) if sup is not None else ''}</m:sup><m:e>{e}</m:e></m:nary>")
            i += 2
            continue
        out.append(_om(kids[i]))
        i += 1
    return "".join(out)


def _om(n) -> str:
    t, k = _tag(n), list(n)
    if t in ("math", "mrow", "mstyle", "semantics", "mpadded", "mphantom", "menclose", "mtd", "mlabeledtr"):
        if t == "mrow" and len(k) >= 2 and _is_fence(k[0]) and _is_fence(k[-1]):
            return (f'<m:d><m:dPr><m:begChr m:val="{X((k[0].text or "").strip())}"/>'
                    f'<m:endChr m:val="{X((k[-1].text or "").strip())}"/></m:dPr><m:e>{_seq(k[1:-1])}</m:e></m:d>')
        return _seq(k)
    if t == "annotation":
        return ""
    if t == "mi":
        s = n.text or ""
        return _mr(s, plain=len(s) > 1 or n.get("mathvariant") == "normal")
    if t == "mn":
        return _mr(n.text or "")
    if t == "mo":
        s = (n.text or "").strip() or (n.text or "")
        return _mr(s, plain=len(s) > 1 and s.isalpha())
    if t in ("mtext", "ms"):
        return _mr((n.text or "").replace("\u00a0", " "), plain=True)
    if t == "mspace":
        return _mr("\u2009")
    if t == "mfrac" and len(k) == 2:
        pr = '<m:fPr><m:type m:val="noBar"/></m:fPr>' if n.get("linethickness") in ("0", "0pt", "0px") else ""
        return f"<m:f>{pr}<m:num>{_om(k[0])}</m:num><m:den>{_om(k[1])}</m:den></m:f>"
    if t in ("msub", "munder") and len(k) == 2 and (k[0].text or "").strip() in FUNC_LIM:
        return f"<m:limLow><m:e>{_mr(k[0].text.strip(), True)}</m:e><m:lim>{_om(k[1])}</m:lim></m:limLow>"
    if t == "msup" and len(k) == 2:
        return f"<m:sSup><m:e>{_om(k[0])}</m:e><m:sup>{_om(k[1])}</m:sup></m:sSup>"
    if t == "msub" and len(k) == 2:
        return f"<m:sSub><m:e>{_om(k[0])}</m:e><m:sub>{_om(k[1])}</m:sub></m:sSub>"
    if t == "msubsup" and len(k) == 3:
        return f"<m:sSubSup><m:e>{_om(k[0])}</m:e><m:sub>{_om(k[1])}</m:sub><m:sup>{_om(k[2])}</m:sup></m:sSubSup>"
    if t == "msqrt":
        return f'<m:rad><m:radPr><m:degHide m:val="1"/></m:radPr><m:deg/><m:e>{_seq(k)}</m:e></m:rad>'
    if t == "mroot" and len(k) == 2:
        return f"<m:rad><m:deg>{_om(k[1])}</m:deg><m:e>{_om(k[0])}</m:e></m:rad>"
    if t == "mover" and len(k) == 2:
        acc = (k[1].text or "").strip()
        if acc in ("¯", "‾", "_", "\u0305"):
            return f'<m:bar><m:barPr><m:pos m:val="top"/></m:barPr><m:e>{_om(k[0])}</m:e></m:bar>'
        amap = {"^": "\u0302", "ˆ": "\u0302", "~": "\u0303", "˜": "\u0303", "→": "\u20d7", "⃗": "\u20d7",
                ".": "\u0307", "˙": "\u0307", "¨": "\u0308", "ˇ": "\u030c", "´": "\u0301", "`": "\u0300"}
        if acc in amap:
            return f'<m:acc><m:accPr><m:chr m:val="{amap[acc]}"/></m:accPr><m:e>{_om(k[0])}</m:e></m:acc>'
        return f"<m:limUpp><m:e>{_om(k[0])}</m:e><m:lim>{_om(k[1])}</m:lim></m:limUpp>"
    if t == "munder" and len(k) == 2:
        if (k[1].text or "").strip() in ("_", "‾", "¯"):
            return f'<m:bar><m:barPr><m:pos m:val="bot"/></m:barPr><m:e>{_om(k[0])}</m:e></m:bar>'
        return f"<m:limLow><m:e>{_om(k[0])}</m:e><m:lim>{_om(k[1])}</m:lim></m:limLow>"
    if t == "munderover" and len(k) == 3:
        return (f"<m:limUpp><m:e><m:limLow><m:e>{_om(k[0])}</m:e><m:lim>{_om(k[1])}</m:lim></m:limLow></m:e>"
                f"<m:lim>{_om(k[2])}</m:lim></m:limUpp>")
    if t == "mtable":
        rows = "".join("<m:mr>" + "".join(f"<m:e>{_om(td)}</m:e>" for td in tr) + "</m:mr>" for tr in k)
        return f"<m:m>{rows}</m:m>"
    if t == "mfenced":
        o, c = n.get("open", "("), n.get("close", ")")
        es = "".join(f"<m:e>{_om(x)}</m:e>" for x in k)
        return f'<m:d><m:dPr><m:begChr m:val="{X(o)}"/><m:endChr m:val="{X(c)}"/></m:dPr>{es}</m:d>'
    return _seq(k) + _mr((n.text or "").strip())


def latex_to_omml(tex: str, warn) -> str:
    try:
        from latex2mathml.converter import convert
        from lxml import etree
        root = etree.fromstring(convert(tex).encode("utf-8"))
        xml = _om(root)
        parse_xml(f"<m:oMath {NSDECL}>{xml}</m:oMath>")  # kiem tra hop le
        return xml
    except ImportError:
        warn("Thiếu latex2mathml (pip install latex2mathml): công thức được giữ ở dạng chữ.")
    except Exception as ex:  # noqa: BLE001
        warn(f"Không chuyển được công thức '{tex}': {ex}. Giữ ở dạng chữ, sửa lại trong Word.")
    return _mr(tex)


# ============================================================ DINH DANG DONG
ATOM_RE = re.compile(r"(?<![\\\w$])\$(?=\S)([^$\n]+?)(?<=\S)\$(?![\w$])|@((?:fig|tbl|eq):[\w\-]+)|`([^`\n]+)`")
FMT_RE = re.compile(r"\*\*(?=\S)(.+?)(?<=\S)\*\*|(?<![\w*])\*(?=\S)(.+?)(?<=\S)\*(?![\w*])"
                    r"|\^([^\s^]+)\^|(?<!~)~([^\s~]+)~(?!~)")


def _split_fmt(s, fmt):
    res, pos = [], 0
    for m in FMT_RE.finditer(s):
        if m.start() > pos:
            res.append((s[pos:m.start()], fmt))
        if m.group(1) is not None:
            res += _split_fmt(m.group(1), fmt | {"b"})
        elif m.group(2) is not None:
            res += _split_fmt(m.group(2), fmt | {"i"})
        elif m.group(3) is not None:
            res.append((m.group(3), fmt | {"sup"}))
        else:
            res.append((m.group(4), fmt | {"sub"}))
        pos = m.end()
    if pos < len(s):
        res.append((s[pos:], fmt))
    return res


class Builder:
    def __init__(self, loai: str, src_dir: Path):
        self.loai = loai
        self.src_dir = src_dir
        self.labels = {}
        self.warnings = []
        self.bm = 9000
        self.ref_bm = 100000000

    def warn(self, msg):
        if msg not in self.warnings:
            self.warnings.append(msg)

    def next_bm(self):
        self.bm += 1
        self.ref_bm += 1
        return self.bm, f"_Ref{self.ref_bm}"

    # ---- dinh dang trong dong: **dam** *nghieng* ^tren^ ~duoi~ $toan$ @fig:id `ma`
    def inline(self, text: str, base=frozenset()) -> str:
        atoms = []

        def stash(m):
            atoms.append(m)
            return f"\x00{len(atoms) - 1}\x00"

        protected = ATOM_RE.sub(stash, nfc(text))
        out = []
        for seg, fmt in _split_fmt(protected, frozenset(base)):
            for j, piece in enumerate(re.split(r"\x00(\d+)\x00", seg)):
                if j % 2 == 0:
                    if piece:
                        out.append(run_xml(piece, fmt))
                    continue
                m = atoms[int(piece)]
                if m.group(1) is not None:
                    out.append(f"<m:oMath>{latex_to_omml(m.group(1), self.warn)}</m:oMath>")
                elif m.group(2) is not None:
                    out.append(self.ref(m.group(2), fmt))
                else:
                    out.append(run_xml(m.group(3), fmt))
        return "".join(out)

    def ref(self, rid, fmt):
        if rid not in self.labels:
            self.warn(f"Tham chiếu @{rid} không tồn tại (chưa khai báo {{#{rid}}}).")
            return run_xml(f"[?? {rid}]", fmt)
        text, bm = self.labels[rid]
        return field_xml(f"REF {bm} \\h", run_xml(text, fmt))

    # ---- danh so hinh/bang/cong thuc (truoc khi dung de tham chieu toi duoc)
    def number(self, sections, chap_start):
        chap, cnt = chap_start - 1, {"img": 0, "table": 0, "eq": 0}
        for sec in sections:
            if sec["kind"] == "chuong":
                chap += 1
                cnt = {"img": 0, "table": 0, "eq": 0}
                sec["num"] = chap
            for b in sec["blocks"]:
                if b["t"] in ("img", "eq") or (b["t"] == "table" and b.get("cap")):
                    if sec["kind"] not in ("chuong", "phuluc"):
                        self.warn(f"Hình/bảng/công thức trong mục '{sec['title']}' không được đánh số đúng; "
                                  "chỉ đặt hình/bảng/công thức trong các chương/bài hoặc phụ lục.")
                    cnt[b["t"]] += 1
                    b["num"] = (max(chap, 1), cnt[b["t"]])
                    b["bm_id"], b["bm"] = self.next_bm()
                    label = {"img": "Hình", "table": "Bảng", "eq": ""}[b["t"]]
                    shown = f"({b['num'][0]}.{b['num'][1]})" if b["t"] == "eq" else f"{label} {b['num'][0]}.{b['num'][1]}"
                    b["label"] = shown
                    if b.get("id"):
                        if b["id"] in self.labels:
                            self.warn(f"Nhãn {{#{b['id']}}} bị khai báo trùng.")
                        self.labels[b["id"]] = (shown, b["bm"])
                elif b["t"] == "table" and len(b["rows"]) > 0 and sec["kind"] in ("chuong", "phuluc"):
                    self.warn(f"Có bảng chưa có chú thích trong '{sec['title']}' (thêm dòng 'Bảng: ... {{#tbl:...}}' ngay trên bảng).")

    # ---- cac khoi
    def caption(self, b, kind):
        label = "Hình" if kind == "img" else "Bảng"
        seq = label
        chap, n = b["num"]
        ppr = '<w:keepNext/><w:spacing w:before="240" w:after="120"/>' if kind == "table" else ""
        inner = (f'<w:bookmarkStart w:id="{b["bm_id"]}" w:name="{b["bm"]}"/>' + run_xml(f"{label} ")
                 + field_xml("STYLEREF 1 \\s", run_xml(str(chap))) + run_xml(".")
                 + field_xml(f"SEQ {seq} \\* ARABIC \\s 1", run_xml(str(n)))
                 + f'<w:bookmarkEnd w:id="{b["bm_id"]}"/>' + run_xml(": ") + self.inline(b["cap"]))
        return p_xml(inner, "Caption", ppr)

    def equation(self, b):
        chap, n = b["num"]
        num = (f'<w:bookmarkStart w:id="{b["bm_id"]}" w:name="{b["bm"]}"/>' + run_xml("(")
               + field_xml("STYLEREF 1 \\s", run_xml(str(chap))) + run_xml(".")
               + field_xml("SEQ CongThuc \\* ARABIC \\s 1", run_xml(str(n))) + run_xml(")")
               + f'<w:bookmarkEnd w:id="{b["bm_id"]}"/>')
        inner = run_xml("\t") + f"<m:oMath>{latex_to_omml(b['tex'], self.warn)}</m:oMath>" + run_xml("\t") + num
        return p_xml(inner, "Congthuc")

    def list_item(self, b):
        lvl = min(b["lvl"], 3)
        ordered = b["marker"] not in ("-", "*", "+")
        marker = b["marker"] if ordered else ("–" if lvl == 0 else "+" if lvl == 1 else "·")
        hang = 397 if ordered else 283
        left = 850 + 567 * lvl + (hang - 283)
        return p_xml(run_xml(marker + "\t") + self.inline(b["text"]), "Noidung",
                     f'<w:ind w:left="{left}" w:hanging="{hang}"/>')

    @staticmethod
    def _widths(rows, ncol, total=TABLE_W):
        lens = []
        for c in range(ncol):
            col = [len(re.sub(r"[*`$^~]", "", r[c])) if c < len(r) else 0 for r in rows]
            lens.append(min(max(col + [3]), 45))
        weights = [max(l, 4) ** 0.85 for l in lens]
        ws = [total * w / sum(weights) for w in weights]
        for _ in range(3):  # cot hep toi thieu 1,5 cm
            small = [i for i, w in enumerate(ws) if w < 850]
            if not small:
                break
            spare = sum(850 - ws[i] for i in small)
            big = [i for i in range(ncol) if i not in small]
            for i in small:
                ws[i] = 850
            tb = sum(ws[i] for i in big) or 1
            for i in big:
                ws[i] -= spare * ws[i] / tb
        ws = [int(w) for w in ws]
        ws[-1] += total - sum(ws)
        return ws

    def table(self, rows, aligns, header=True, widths=None):
        ncol = max(len(r) for r in rows)
        rows = [r + [""] * (ncol - len(r)) for r in rows]
        ws = widths or self._widths(rows, ncol)
        grid = "".join(f'<w:gridCol w:w="{w}"/>' for w in ws)
        trs = []
        for ri, r in enumerate(rows):
            head = header and ri == 0
            tcs = []
            for ci, cell in enumerate(r):
                al = aligns[ci] if ci < len(aligns) else None
                jc = f'<w:jc w:val="{al}"/>' if (al in ("left", "right") and not head) else ""
                shd = '<w:shd w:val="clear" w:color="auto" w:fill="D9D9D9"/>' if head else ""
                paras = "".join(p_xml(self.inline(line, {"b"} if head else frozenset()), "Bang", jc)
                                for line in (cell.split("<br>") if cell else [""]))
                tcs.append(f'<w:tc><w:tcPr><w:tcW w:w="{ws[ci]}" w:type="dxa"/>{shd}'
                           f'<w:vAlign w:val="center"/></w:tcPr>{paras}</w:tc>')
            trpr = ('<w:tblHeader/>' if head else "") + '<w:jc w:val="center"/>'
            trs.append(f"<w:tr><w:trPr>{trpr}</w:trPr>{''.join(tcs)}</w:tr>")
        return self._tbl(grid, "".join(trs))

    @staticmethod
    def _tbl(grid, trs, caption=None, border="single"):
        b = f'w:val="{border}" w:sz="4" w:space="0" w:color="000000"'
        cap = f'<w:tblCaption w:val="{caption}"/>' if caption else ""
        return (f'<w:tbl {NSDECL}><w:tblPr><w:tblW w:w="0" w:type="auto"/><w:jc w:val="center"/>'
                f"<w:tblBorders><w:top {b}/><w:left {b}/><w:bottom {b}/><w:right {b}/>"
                f"<w:insideH {b}/><w:insideV {b}/></w:tblBorders>"
                f'<w:tblLayout w:type="fixed"/><w:tblLook w:val="04A0" w:firstRow="1" w:lastRow="0" '
                f'w:firstColumn="1" w:lastColumn="0" w:noHBand="0" w:noVBand="1"/>{cap}</w:tblPr>'
                f"<w:tblGrid>{grid}</w:tblGrid>{trs}</w:tbl>")

    def code(self, text):
        lines = text.replace("\t", "    ").split("\n") or [""]
        ppr = '<w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="auto"/><w:jc w:val="left"/>'
        paras = "".join(p_xml(run_xml(ln, extra_rpr='<w:sz w:val="22"/><w:szCs w:val="22"/>') if ln else "",
                              "Bang", ppr) for ln in lines)
        tc = f'<w:tc><w:tcPr><w:tcW w:w="{TABLE_W}" w:type="dxa"/></w:tcPr>{paras}</w:tc>'
        return self._tbl(f'<w:gridCol w:w="{TABLE_W}"/>', f"<w:tr>{tc}</w:tr>", caption="code")

    def placeholder_figure(self, hint):
        txt = f"[Chèn hình tại đây: {hint}]" if hint else "[Chèn hình tại đây]"
        para = p_xml(run_xml(txt, {"i"}, '<w:color w:val="595959"/>'), "Bang")
        tc = f'<w:tc><w:tcPr><w:tcW w:w="5669" w:type="dxa"/><w:vAlign w:val="center"/></w:tcPr>{para}</w:tc>'
        tr = f'<w:tr><w:trPr><w:trHeight w:val="2835"/><w:jc w:val="center"/></w:trPr>{tc}</w:tr>'
        return self._tbl('<w:gridCol w:w="5669"/>', tr, caption="placeholder", border="dashed")


SPACER = p_xml("", "Noidung", '<w:spacing w:after="0"/>')


# ============================================================ DUNG FILE DOCX
def is_p(el):
    return el.tag == q("w:p")


def is_tbl(el):
    return el.tag == q("w:tbl")


def p_style(el):
    ps = el.find(f"{q('w:pPr')}/{q('w:pStyle')}")
    return ps.get(q("w:val")) if ps is not None else None


def p_text(el):
    return "".join(t.text or "" for t in el.iter(q("w:t")))


def has_sectpr(el):
    return is_p(el) and el.find(f"{q('w:pPr')}/{q('w:sectPr')}") is not None


def set_text(p, text):
    runs = p.findall(q("w:r"))
    if not runs:
        p.append(E(f"<w:r {NSDECL}><w:t xml:space=\"preserve\">{X(text)}</w:t></w:r>"))
        return
    first = runs[0]
    for r in runs[1:]:
        p.remove(r)
    for t in first.findall(q("w:t"))[1:]:
        first.remove(t)
    t = first.find(q("w:t"))
    if t is None:
        t = E(f'<w:t {NSDECL} xml:space="preserve"></w:t>')
        first.append(t)
    t.text = text
    t.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")


def remove(el):
    el.getparent().remove(el)


def field_block(start_p):
    """Cac doan van tu doan chua fldChar begin cua truong TOC den doan chua fldChar end tuong ung."""
    depth, started, cur, paras = 0, False, start_p, []
    while cur is not None:
        paras.append(cur)
        for fc in cur.iter(q("w:fldChar")):
            t = fc.get(q("w:fldCharType"))
            if t == "begin":
                depth += 1
                started = True
            elif t == "end":
                depth -= 1
        if started and depth == 0:
            break
        cur = cur.getnext()
    return paras


def rebuild_toc(start_p, entries):
    """Thay noi dung cache cua truong TOC (Word se cap nhat so trang)."""
    instr = "".join(t.text or "" for t in start_p.iter(q("w:instrText"))).split("PAGEREF")[0].strip()
    old = field_block(start_p)
    tab = '<w:tabs><w:tab w:val="right" w:leader="dot" w:pos="9345"/></w:tabs>'
    begin = (f'<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> {X(instr)} '
             f'</w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r>')
    new = []
    if not entries:
        new.append(p_xml(begin + '<w:r><w:fldChar w:fldCharType="end"/></w:r>', None))
    for j, (style, text) in enumerate(entries):
        new.append(p_xml((begin if j == 0 else "") + run_xml(text) + "<w:r><w:tab/></w:r>", style, tab))
    if entries:
        new.append(p_xml('<w:r><w:fldChar w:fldCharType="end"/></w:r>', None))
    for x in new:
        old[0].addprevious(E(x))
    for el in old:
        remove(el)


def fill_cover(doc, cover, meta, members, loai, b: Builder):
    mon, de_tai = meta.get("mon_hoc", ""), meta.get("de_tai", "")
    hk = re.sub(r"^HK\s*", "", meta.get("hoc_ky", ""), flags=re.I)
    nam = meta.get("nam_hoc", "")
    today = dt.date.today()
    thoi_gian = meta.get("thoi_gian") or f"{today.month:02d}/{today.year}"
    for el in cover:
        if not is_p(el):
            continue
        t = p_text(el).strip()
        if t.startswith("BÁO CÁO") and loai == "baitap":
            set_text(el, "BÁO CÁO BÀI TẬP")
        elif t.startswith("MÔN:") and mon:
            set_text(el, "MÔN: " + mon.upper())
        elif t.startswith("HK[") and (hk or nam):
            set_text(el, f"HK{hk or '[...]'} - NĂM HỌC: {nam or '[20...-20...]'}")
        elif t == "BÀI THỰC HÀNH:" and loai == "baitap":
            set_text(el, "BÀI TẬP:")
        elif (t.startswith("[TÊN ĐỀ TÀI]") or t.startswith("[SỐ BÀI")) and de_tai:
            set_text(el, de_tai.upper())
        elif t.startswith("GVHD:") and meta.get("gvhd"):
            set_text(el, "GVHD: " + meta["gvhd"])
        elif t.startswith("LỚP:") and meta.get("lop"):
            set_text(el, "LỚP: " + meta["lop"])
        elif t.startswith("Nhóm số:"):
            if meta.get("nhom"):
                set_text(el, "Nhóm số: " + meta["nhom"])
            elif len(members) <= 1:
                prev = el.getprevious()
                sp_prev = prev.find(f"{q('w:pPr')}/{q('w:spacing')}") if prev is not None and is_p(prev) else None
                if sp_prev is not None:
                    sp_prev.set(q("w:after"), "160")
                remove(el)
        elif t.startswith("TP. Hồ Chí Minh, ["):
            set_text(el, "TP. Hồ Chí Minh, " + thoi_gian)

    tbl = next((el for el in cover if is_tbl(el) and "MSSV" in p_text(el)), None)
    if tbl is not None and members:
        trs = tbl.findall(q("w:tr"))
        proto = trs[1]
        for tr in trs[1:]:
            tbl.remove(tr)
        for i, (name, mssv, task) in enumerate(members, 1):
            tr = copy.deepcopy(proto)
            for tc, val in zip(tr.findall(q("w:tc")), [str(i), name, mssv, task]):
                set_text(tc.find(q("w:p")), val)
            tbl.append(tr)
        # can khoang trong de dong "TP. Ho Chi Minh" nam cuoi trang bia (Word se tinh chinh lai)
        sp = tbl.getnext()
        spacing = sp.find(f"{q('w:pPr')}/{q('w:spacing')}") if sp is not None and is_p(sp) else None
        if spacing is not None and spacing.get(q("w:after")):
            lines = lambda s, w: max(1, math.ceil(len(s) / w))  # noqa: E731
            extra = sum(max(lines(n, 30), lines(tk, 22)) for n, _, tk in members) - 4
            extra_title = (lines(de_tai, 40) - 1) + (lines("MÔN: " + mon, 40) - 1)
            extra_gv = lines("GVHD: " + meta.get("gvhd", ""), 62) - 1
            after = 4240 - extra * 300 - extra_title * 430 - extra_gv * 300
            if not meta.get("nhom") and len(members) <= 1:
                after += 400
            spacing.set(q("w:after"), str(max(0, after)))
    core = doc.core_properties
    core.title = de_tai or core.title
    core.subject = mon or core.subject
    core.author = ", ".join(m[0] for m in members) if members else ""
    core.last_modified_by = core.author
    core.comments = ""


def set_chapter_start(doc, start):
    if start == 1:
        return
    st = doc.styles.element.find(f"{q('w:style')}[@{q('w:styleId')}='Heading1']")
    nid = st.find(f".//{q('w:numId')}").get(q("w:val"))
    numbering = doc.part.numbering_part.element
    num = numbering.find(f"{q('w:num')}[@{q('w:numId')}='{nid}']")
    aid = num.find(q("w:abstractNumId")).get(q("w:val"))
    absn = numbering.find(f"{q('w:abstractNum')}[@{q('w:abstractNumId')}='{aid}']")
    lvl0 = absn.find(f"{q('w:lvl')}[@{q('w:ilvl')}='0']")
    lvl0.find(q("w:start")).set(q("w:val"), str(start))


def build(src: Path, out: Path | None, pdf: bool, use_word: bool, run_check: bool) -> int:
    meta, members, lines = parse_source(src.read_text(encoding="utf-8"))
    loai = (meta.get("loai") or "").lower().strip()
    if loai not in TEMPLATES:
        sys.exit("Dòng 'loai:' trong phần thông tin phải là doan, thuchanh hoặc baitap.")
    tpl = SKILL_DIR / "templates" / TEMPLATES[loai]
    if not tpl.exists():
        sys.exit(f"Không tìm thấy file mẫu {tpl}. Skill này không có mẫu cho loại '{loai}'.")
    out = out or src.with_suffix(".docx")
    b = Builder(loai, src.parent)
    blocks = parse_blocks(lines)
    sections = group_sections(blocks, b.warn)
    chap_start = int(meta.get("bai_bat_dau") or 1) if loai != "doan" else 1
    order = {"loicamon": 0, "tomtat": 1, "abstract": 2, "viettat": 3, "chuong": 4, "tltk": 5, "phuluc": 6}
    sections.sort(key=lambda s: order[s["kind"]])
    if loai != "doan":
        for s in sections:
            if s["kind"] in ("loicamon", "tomtat", "abstract", "viettat"):
                b.warn(f"Mẫu báo cáo thực hành/bài tập không có mục '{s['title']}': đã bỏ qua.")
        sections = [s for s in sections if s["kind"] in ("chuong", "tltk", "phuluc")]
    b.number(sections, chap_start)
    chaps = [s for s in sections if s["kind"] == "chuong"]
    if loai != "doan" and not meta.get("de_tai") and len(chaps) == 1:
        meta["de_tai"] = f"BÀI {chap_start} – {chaps[0]['title']}"

    doc = docx.Document(str(tpl))
    body = doc.element.body
    kids = list(body.iterchildren())
    sects = [el for el in kids if has_sectpr(el)]
    i1, i2 = kids.index(sects[0]), kids.index(sects[1])
    cover, front = kids[:i1], kids[i1 + 1:i2]
    body_sect = body.find(q("w:sectPr"))

    fill_cover(doc, cover, meta, members, loai, b)
    set_chapter_start(doc, chap_start)

    def sec_of(kind):
        return next((s for s in sections if s["kind"] == kind), None)

    def find_title(text):
        return next((el for el in front if is_p(el) and p_style(el) in ("Tieudetrang", "Tieudemuc")
                     and norm(p_text(el)) == text and el.getparent() is not None), None)

    def huongdan_after(el):
        res, cur = [], el.getnext()
        while cur is not None and is_p(cur) and p_style(cur) == "Huongdan":
            res.append(cur)
            cur = cur.getnext()
        return res

    def para_blocks(sec):
        out = []
        for blk in sec["blocks"]:
            if blk["t"] == "p":
                out.append(p_xml(b.inline(blk["text"]), "Noidung"))
            elif blk["t"] == "li":
                out.append(b.list_item(blk))
            elif blk["t"] != "h":
                b.warn(f"Mục '{sec['title']}' chỉ nên có đoạn văn; đã bỏ qua {blk['t']}.")
        return out

    # ---------- phan dau (chi bao cao do an) ----------
    if loai == "doan":
        for kind, title in (("loicamon", "LỜI CẢM ƠN"), ("tomtat", "TÓM TẮT")):
            sec, t = sec_of(kind), find_title(title)
            if sec and t is not None:
                hd = huongdan_after(t)
                anchor = hd[-1].getnext() if hd else t.getnext()
                for x in para_blocks(sec):
                    anchor.addprevious(E(x))
                for h in hd:
                    remove(h)
                if kind == "tomtat" and sec_of("abstract"):
                    ab = sec_of("abstract")
                    anchor.addprevious(E(p_xml(run_xml("ABSTRACT"), "Tieudemuc")))
                    for x in para_blocks(ab):
                        anchor.addprevious(E(x))
            elif t is not None:
                b.warn(f"Thiếu mục {title}.")
        n_members = len(members)
        sign = meta.get("ky_ten") or ("Nhóm thực hiện" if n_members > 1 else "Sinh viên thực hiện")
        nk = meta.get("ngay_ky", "").strip()
        m = re.match(r"^(\d{1,2})[/.\-](\d{1,2})[/.\-](\d{4})$", nk)
        if m:
            d_, mo_, y_ = int(m.group(1)), int(m.group(2)), m.group(3)
        else:
            today = dt.date.today()
            d_, mo_, y_ = today.day, today.month, today.year
        for el in front:
            t = p_text(el)
            if t.startswith("TP. Hồ Chí Minh, ngày"):
                set_text(el, f"TP. Hồ Chí Minh, ngày {d_:02d} tháng {mo_:02d} năm {y_}")
            elif t.startswith("[Nhóm thực hiện"):
                set_text(el, sign)

        t = find_title("DANH SÁCH CHỮ VIẾT TẮT")
        vt = sec_of("viettat")
        tbl_rows = next((blk["rows"] for blk in (vt["blocks"] if vt else []) if blk["t"] == "table"), None)
        if t is not None:
            tbl = t.getnext()
            hd = huongdan_after(tbl) if tbl is not None else []
            data = [r for r in (tbl_rows or [])[1:] if any(c.strip() for c in r)]
            if data and tbl is not None and is_tbl(tbl):
                data.sort(key=lambda r: r[0].casefold())
                trs = tbl.findall(q("w:tr"))
                proto = trs[1]
                for tr in trs[1:]:
                    tbl.remove(tr)
                for r in data:
                    tr = copy.deepcopy(proto)
                    for tc, val in zip(tr.findall(q("w:tc")), (r + ["", "", ""])[:3]):
                        set_text(tc.find(q("w:p")), nfc(val))
                    tbl.append(tr)
                for h in hd:
                    remove(h)
            else:
                b.warn("Không có chữ viết tắt nào: đã bỏ mục DANH SÁCH CHỮ VIẾT TẮT.")
                for el in [t, tbl] + hd:
                    if el is not None:
                        remove(el)

    # ---------- noi dung chinh ----------
    for el in kids[i2 + 1:]:
        if el is not body_sect:
            remove(el)

    def add(xml):
        body_sect.addprevious(E(xml))

    figs, tbls, toc = [], [], []
    for sec in sections:
        kind = sec["kind"]
        if kind == "chuong":
            word = "CHƯƠNG" if loai == "doan" else "BÀI"
            title = sec["title"].upper()
            add(p_xml(run_xml(title), "Heading1"))
            toc.append(("TOC1", f"{word} {sec['num']}. {title}"))
            h2 = h3 = 0
        elif kind == "tltk":
            add(p_xml(run_xml("TÀI LIỆU THAM KHẢO"), "Tieudemuc"))
            toc.append(("TOC1", "TÀI LIỆU THAM KHẢO"))
        elif kind == "phuluc":
            add(p_xml(run_xml("PHỤ LỤC"), "Tieudemuc"))
            toc.append(("TOC1", "PHỤ LỤC"))
            pl = 0
        else:
            continue
        ref_no = 0
        for blk in sec["blocks"]:
            t = blk["t"]
            if kind == "tltk":
                if t in ("p", "li"):
                    m = REFLINE_RE.match(blk["text"])
                    ref_no = int(m.group(1)) if m else ref_no + 1
                    txt = m.group(2) if m else blk["text"]
                    add(p_xml(run_xml(f"[{ref_no}]\t") + b.inline(txt), "Tailieuthamkhao"))
                continue
            if t == "h":
                lvl = blk["lvl"]
                txt = clean_hn(blk["text"])
                if kind == "phuluc":
                    pl += 1
                    if not re.match(r"^Phụ lục\s+[A-Z]", txt, re.I):
                        txt = f"Phụ lục {chr(64 + pl)}. {txt}"
                    add(p_xml(run_xml(txt), "Heading4"))
                elif lvl == 2:
                    h2, h3 = h2 + 1, 0
                    add(p_xml(run_xml(txt), "Heading2"))
                    toc.append(("TOC2", f"{sec['num']}.{h2}. {txt}"))
                elif lvl == 3:
                    h3 += 1
                    add(p_xml(run_xml(txt), "Heading3"))
                    toc.append(("TOC3", f"{sec['num']}.{h2}.{h3}. {txt}"))
                else:
                    if lvl > 4:
                        b.warn(f"Tiêu đề '{txt}' sâu hơn 4 cấp: đã chuyển về cấp 4 (quy định tối đa 4 cấp).")
                    add(p_xml(run_xml(txt), "Heading4"))
            elif t == "p":
                add(p_xml(b.inline(blk["text"]), "Noidung"))
            elif t == "li":
                add(b.list_item(blk))
            elif t == "eq":
                add(b.equation(blk))
            elif t == "code":
                add(b.code(blk["text"]))
                add(SPACER)
            elif t == "table":
                if not blk["rows"]:
                    continue
                if blk.get("cap"):
                    add(b.caption(blk, "table"))
                    tbls.append(f"{blk['label']}: {blk['cap']}")
                add(b.table(blk["rows"], blk["aligns"]))
                add(SPACER)
                if len(blk["rows"]) < 2:
                    b.warn(f"Bảng '{blk.get('cap') or blk['rows'][0]}' chưa có dòng dữ liệu.")
            elif t == "img":
                src_path = (b.src_dir / blk["src"]) if blk["src"] not in ("", "?") else None
                if src_path is not None and src_path.suffix.lower() == ".svg":
                    b.warn(f"Word không chèn được SVG ({blk['src']}): hãy xuất ra PNG.")
                    src_path = None
                if src_path is not None and src_path.exists():
                    par = doc.add_paragraph(style=doc.styles["Bang"])
                    par.paragraph_format.keep_with_next = True
                    par.paragraph_format.space_before = Cm(0.2)
                    par.paragraph_format.space_after = Cm(0)
                    shape = par.add_run().add_picture(str(src_path))
                    ratio = shape.height / shape.width
                    if blk["width"] is None:
                        w = min(shape.width, Cm(IMG_MAX_CM))
                    elif blk["width"][1] == "%":
                        w = Cm(16.5) * min(blk["width"][0], 100) / 100
                    else:
                        w = Cm(min(blk["width"][0], 16.5))
                    if w * ratio > Cm(IMG_MAX_H_CM):
                        w = int(Cm(IMG_MAX_H_CM) / ratio)
                    shape.width, shape.height = int(w), int(w * ratio)
                    body_sect.addprevious(par._p)  # dam bao dung thu tu
                else:
                    if src_path is not None:
                        b.warn(f"Không tìm thấy ảnh '{blk['src']}': đã để khung [Chèn hình tại đây].")
                    add(b.placeholder_figure(blk["cap"]))
                add(b.caption(blk, "img"))
                figs.append(f"{blk['label']}: {blk['cap']}")

    # ---------- muc luc, danh sach hinh/bang ----------
    front_now = [el for el in body.iterchildren()]
    i2n = front_now.index(sects[1])
    front_now = front_now[front_now.index(sects[0]) + 1:i2n]
    front_toc = [("TOC1", norm(p_text(el))) for el in front_now
                 if is_p(el) and p_style(el) == "Tieudemuc"]
    toc_starts = {}
    for el in front_now:
        if not is_p(el):
            continue
        ins = "".join(x.text or "" for x in el.iter(q("w:instrText")))
        if "TOC \\o" in ins:
            toc_starts["toc"] = el
        elif '\\c "Hình"' in ins:
            toc_starts["hinh"] = el
        elif '\\c "Bảng"' in ins:
            toc_starts["bang"] = el
    for key, items, title in (("hinh", figs, "DANH SÁCH HÌNH"), ("bang", tbls, "DANH SÁCH BẢNG")):
        if not items and key in toc_starts:
            t = find_title(title)
            for el in field_block(toc_starts[key]):
                remove(el)
            if t is not None:
                remove(t)
            front_toc = [x for x in front_toc if x[1] != title]
            del toc_starts[key]
    if "hinh" in toc_starts:
        rebuild_toc(toc_starts["hinh"], [("TableofFigures", f) for f in figs])
    if "bang" in toc_starts:
        rebuild_toc(toc_starts["bang"], [("TableofFigures", f) for f in tbls])
    if "toc" in toc_starts:
        rebuild_toc(toc_starts["toc"], front_toc + toc)

    out.parent.mkdir(parents=True, exist_ok=True)
    try:
        doc.save(str(out))
    except PermissionError:
        sys.exit(f"Không ghi được {out}: file đang mở trong Word? Đóng file rồi chạy lại.")

    pdf_path = out.with_suffix(".pdf") if pdf else None
    updated = use_word and word_finalize(out, pdf_path, b.warn)
    if not updated:
        d2 = docx.Document(str(out))
        st = d2.settings.element
        if st.find(q("w:updateFields")) is None:
            after_tags = ["hdrShapeDefaults", "footnotePr", "endnotePr", "compat", "docVars", "rsids", "mathPr",
                          "attachedSchema", "themeFontLang", "clrSchemeMapping", "doNotIncludeSubdocsInStats",
                          "doNotAutoCompressPictures", "forceUpgrade", "captions", "readModeInkLockDown",
                          "smartTagType", "schemaLibrary", "shapeDefaults", "doNotEmbedSmartTags",
                          "decimalSymbol", "listSeparator"]
            el = E(f'<w:updateFields {NSDECL} w:val="true"/>')
            nxt = next((c for c in st if c.tag.split("}")[1] in after_tags), None)
            nxt.addprevious(el) if nxt is not None else st.append(el)
            d2.save(str(out))
        b.warn("Chưa cập nhật được Mục lục/Danh sách hình/bảng bằng Word: mở file .docx, chọn Yes khi Word hỏi "
               "cập nhật trường (hoặc Ctrl+A rồi F9 > Update entire table).")
        if pdf:
            if not soffice_pdf(out):
                b.warn("Không xuất được PDF (cần Microsoft Word hoặc LibreOffice). Hãy mở Word > Save As > PDF.")

    print(f"Đã tạo: {out}")
    if pdf_path and pdf_path.exists():
        print(f"Đã xuất PDF: {pdf_path}")
    if b.warnings:
        print("\nLưu ý khi dựng:")
        for w in b.warnings:
            print("  ⚠ " + w)
    return check(out) if run_check else 0


def word_finalize(docx_path: Path, pdf_path: Path | None, warn) -> bool:
    """Dung Microsoft Word (Windows) cap nhat truong, can trang bia, xuat PDF."""
    if sys.platform != "win32":
        return False
    try:
        import pythoncom
        import win32com.client
    except ImportError:
        warn("Chưa có pywin32 (pip install pywin32) nên không gọi được Word để cập nhật mục lục/xuất PDF.")
        return False
    pythoncom.CoInitialize()
    word = doc = None
    try:
        word = win32com.client.DispatchEx("Word.Application")
        word.Visible = False
        word.DisplayAlerts = 0
        doc = word.Documents.Open(str(docx_path.resolve()), False, False, False)
        doc.Repaginate()
        fit_cover(doc, warn)
        for _ in range(2):
            doc.Fields.Update()
            for i in range(1, doc.TablesOfContents.Count + 1):
                doc.TablesOfContents(i).Update()
            for i in range(1, doc.TablesOfFigures.Count + 1):
                doc.TablesOfFigures(i).Update()
            doc.Repaginate()
        doc.Save()
        if pdf_path:
            doc.ExportAsFixedFormat(str(pdf_path.resolve()), 17, False, 0, 0, 1, 1, 0, True, True, 1, True, True, False)
        return True
    except Exception as ex:  # noqa: BLE001
        warn(f"Gọi Microsoft Word thất bại ({ex}).")
        return False
    finally:
        try:
            if doc is not None:
                doc.Close(0)
        except Exception:  # noqa: BLE001
            pass
        try:
            if word is not None:
                word.Quit()
        except Exception:  # noqa: BLE001
            pass


def fit_cover(doc, warn):
    """Dua dong 'TP. Ho Chi Minh, ...' xuong cuoi trang bia ma khong tran sang trang 2."""
    rng = doc.Sections(1).Range
    paras = [rng.Paragraphs(i) for i in range(1, rng.Paragraphs.Count + 1)]
    sp = max(paras, key=lambda p: p.SpaceAfter)

    def one_page():
        return doc.Sections(1).Range.Information(3) == 1  # wdActiveEndPageNumber

    lo, hi = 0.0, 600.0
    if not one_page():
        hi = sp.SpaceAfter
    for _ in range(12):
        mid = (lo + hi) / 2
        sp.SpaceAfter = mid
        if one_page():
            lo = mid
        else:
            hi = mid
    sp.SpaceAfter = max(0.0, lo - 6)
    if not one_page():
        sp.SpaceAfter = 0
        warn("Trang bìa bị tràn sang trang 2 (tên đề tài/danh sách thành viên quá dài): hãy rút gọn.")


def soffice_pdf(path: Path) -> bool:
    exe = shutil.which("soffice") or shutil.which("libreoffice")
    for cand in (r"C:\Program Files\LibreOffice\program\soffice.exe",
                 "/Applications/LibreOffice.app/Contents/MacOS/soffice"):
        if not exe and Path(cand).exists():
            exe = cand
    if not exe:
        return False
    r = subprocess.run([exe, "--headless", "--convert-to", "pdf", "--outdir", str(path.parent), str(path)],
                       capture_output=True, timeout=300)
    return r.returncode == 0 and path.with_suffix(".pdf").exists()


# ============================================================ SOAT LOI
PH_RE = re.compile(r"(?<![\w\]])\[([^\[\]]*)\]")  # bo qua x[n], a[i][j]
CITE_RE = re.compile(r"\[(\d+(?:\s*[,–\-]\s*\d+)*)\]")
TITLE_PREFIX = ("GS.", "PGS.", "TS.", "ThS.", "KS.", "CN.", "BS.", "Th.S", "PGS.TS.", "GS.TS.")


def _ok_bracket(inner: str) -> bool:
    s = inner.strip()
    return bool(re.fullmatch(r"\d+(\s*[,–\-]\s*\d+)*", s)) or s in ("Online", "Trực tuyến") \
        or s.startswith("Truy cập") or s.startswith("Accessed")


def _expand(spec: str):
    out = []
    for part in re.split(r"\s*,\s*", spec):
        m = re.match(r"(\d+)\s*[–\-]\s*(\d+)", part)
        out += list(range(int(m.group(1)), int(m.group(2)) + 1)) if m else [int(part)]
    return out


def check(path: Path) -> int:
    d = docx.Document(str(path))
    body = d.element.body
    kids = list(body.iterchildren())
    errs, warns, oks = [], [], []
    E_ = errs.append
    W_ = warns.append
    sects = [el for el in kids if has_sectpr(el)]
    if len(sects) < 2:
        print("✗ File không theo cấu trúc mẫu (thiếu ngắt section bìa / phần đầu / phần chính).")
        return 1
    i1, i2 = kids.index(sects[0]), kids.index(sects[1])
    cover, front, main = kids[:i1], kids[i1 + 1:i2], kids[i2 + 1:-1]
    cover_text = "\n".join(p_text(p) for el in cover for p in ([el] if is_p(el) else el.iter(q("w:p"))))
    loai = "doan" if "ĐỒ ÁN" in cover_text else "baitap" if "BÀI TẬP" in cover_text else "thuchanh"
    print(f"Soát lỗi: {path.name}  (loại: {loai})")

    def in_special_tbl(p):
        tb = p.getparent()
        while tb is not None and tb.tag != q("w:tbl"):
            tb = tb.getparent()
        if tb is None:
            return None
        cap = tb.find(f"{q('w:tblPr')}/{q('w:tblCaption')}")
        return cap.get(q("w:val")) if cap is not None else "table"

    # 1. Con ky tu [ ] va doan huong dan
    seen, n_hd = set(), 0
    for p in body.iter(q("w:p")):
        st = p_style(p) or ""
        if st.startswith("TOC") or st == "TableofFigures":
            continue
        if in_special_tbl(p) == "code":
            continue
        if st == "Huongdan":
            n_hd += 1
        txt = p_text(p)
        if st == "Tailieuthamkhao":
            txt = re.sub(r"^\[\d+\]", "", txt)
        for m in PH_RE.finditer(txt):
            if not _ok_bracket(m.group(1)) and m.group(0) not in seen:
                seen.add(m.group(0))
                ctx = "" if txt.strip() == m.group(0) else f" — trong đoạn: “{txt.strip()[:70]}”"
                E_(f"Còn chỗ chưa điền: “{m.group(0)}”{ctx}")
    if n_hd:
        E_(f"Còn {n_hd} đoạn hướng dẫn chữ nghiêng màu xám (style Huong dan) của file mẫu.")

    # 2. Trang giay, le, danh so trang
    for i, s in enumerate(d.sections):
        top = 3.0 if i == 0 else 2.0
        vals = [round(x.cm, 1) if x is not None else None for x in
                (s.page_width, s.page_height, s.top_margin, s.bottom_margin, s.left_margin, s.right_margin)]
        if vals != [21.0, 29.7, top, 2.0, 2.5, 2.0]:
            E_(f"Section {i + 1}: khổ giấy/lề trang bị thay đổi ({vals}).")
    pg = [s._sectPr.find(q("w:pgNumType")) for s in d.sections]
    if len(pg) >= 3 and not (pg[1] is not None and pg[1].get(q("w:fmt")) == "lowerRoman"
                             and pg[2] is not None and pg[2].get(q("w:start")) == "1"):
        E_("Đánh số trang không đúng (phần đầu i, ii, iii...; phần chính bắt đầu lại từ 1).")

    # 3. Font, co chu, mau chu
    bad_font, small, colored = set(), 0, 0
    for r in body.iter(q("w:r")):
        p = r.getparent()
        while p is not None and p.tag != q("w:p"):
            p = p.getparent()
        st = p_style(p) if p is not None else ""
        if (st or "").startswith("TOC") or st in ("TableofFigures", "Huongdan"):
            continue
        rpr = r.find(q("w:rPr"))
        if rpr is None:
            continue
        f = rpr.find(q("w:rFonts"))
        if f is not None:
            for a in ("ascii", "hAnsi"):
                v = f.get(q(f"w:{a}"))
                if v and v != "Times New Roman":
                    bad_font.add(v)
            if f.get(q("w:asciiTheme")):
                bad_font.add(f.get(q("w:asciiTheme")))
        sz = rpr.find(q("w:sz"))
        if sz is not None and int(sz.get(q("w:val"), "26")) < 22:
            small += 1
        c = rpr.find(q("w:color"))
        rs = rpr.find(q("w:rStyle"))
        if c is not None and c.get(q("w:val")) not in ("auto", "000000") and \
                (rs is None or rs.get(q("w:val")) != "Hyperlink") and in_special_tbl(p) != "placeholder":
            colored += 1
    if bad_font:
        E_(f"Có chữ dùng phông khác Times New Roman: {', '.join(sorted(bad_font))}.")
    if small:
        E_(f"Có {small} đoạn chữ cỡ nhỏ hơn 11.")
    if colored:
        W_(f"Có {colored} đoạn chữ được tô màu (quy định: không tô màu chữ).")

    # 4. Cau truc
    def titles(region):
        return [norm(p_text(el)) for el in region if is_p(el) and p_style(el) in ("Tieudetrang", "Tieudemuc")]

    ft = titles(front)
    need = ["LỜI CẢM ƠN", "TÓM TẮT", "MỤC LỤC", "DANH SÁCH CHỮ VIẾT TẮT", "DANH SÁCH HÌNH", "DANH SÁCH BẢNG"] \
        if loai == "doan" else ["MỤC LỤC", "DANH SÁCH HÌNH", "DANH SÁCH BẢNG"]
    for t in need:
        if t not in ft:
            (E_ if t in ("LỜI CẢM ƠN", "TÓM TẮT", "MỤC LỤC") else W_)(f"Thiếu mục {t} ở phần đầu báo cáo.")
    order = [t for t in ft if t in need]
    if order != [t for t in need if t in ft]:
        E_(f"Thứ tự phần đầu sai: {' → '.join(order)}.")

    items = []  # (kind, level, text, el)
    for el in main:
        if is_p(el):
            st = p_style(el)
            lvl = {"Heading1": 1, "Heading2": 2, "Heading3": 3, "Heading4": 4, "Tieudemuc": 0}.get(st)
            if lvl is not None:
                items.append(("h", lvl, nfc(p_text(el)).strip(), el))
            elif st and st.startswith("Heading"):
                E_(f"Dùng tiêu đề cấp > 4 ({st}): “{p_text(el)[:50]}”.")
            elif p_text(el).strip() or el.find(f".//{q('w:drawing')}") is not None or el.find(f".//{q('m:oMath')}") is not None:
                items.append(("c", None, p_text(el), el))
        elif is_tbl(el):
            items.append(("c", None, "", el))
    for k, it in enumerate(items):
        if it[0] != "h":
            continue
        lvl = it[1] or 1
        has = False
        for nxt in items[k + 1:]:
            if nxt[0] == "h" and (nxt[1] or 1) <= lvl:
                break
            has = True
            break
        if not has:
            E_(f"Mục trống (chưa có nội dung): “{it[2]}”.")

    numbering = d.part.numbering_part.element
    start = 1
    try:
        st = d.styles.element.find(f"{q('w:style')}[@{q('w:styleId')}='Heading1']")
        nid = st.find(f".//{q('w:numId')}").get(q("w:val"))
        aid = numbering.find(f"{q('w:num')}[@{q('w:numId')}='{nid}']").find(q("w:abstractNumId")).get(q("w:val"))
        lvl0 = numbering.find(f"{q('w:abstractNum')}[@{q('w:abstractNumId')}='{aid}']").find(
            f"{q('w:lvl')}[@{q('w:ilvl')}='0']")
        start = int(lvl0.find(q("w:start")).get(q("w:val")))
    except Exception:  # noqa: BLE001
        pass
    chapters = []
    for it in items:
        if it[0] == "h" and it[1] == 1:
            chapters.append([it[2], []])
        elif it[0] == "h" and it[1] == 2 and chapters:
            chapters[-1][1].append(it[2])
        elif it[0] == "h" and it[1] == 0:
            chapters.append(None)
    chapters = [c for c in chapters if c]
    main_titles = [norm(it[2]) for it in items if it[0] == "h" and it[1] == 0]
    if "TÀI LIỆU THAM KHẢO" not in main_titles:
        E_("Thiếu mục TÀI LIỆU THAM KHẢO.")
    word = "CHƯƠNG" if loai == "doan" else "BÀI"

    def cmp_sections(ch_no, title, got, expect):
        g, e = [x.casefold() for x in got], [x.casefold() for x in expect]
        if g != e:
            miss = [x for x in expect if x.casefold() not in g]
            extra = [x for x in got if x.casefold() not in e]
            msg = f"{word} {ch_no} ({title}): các mục phải đúng thứ tự {', '.join(expect)}."
            if miss:
                msg += f" Thiếu: {', '.join(miss)}."
            if extra:
                msg += f" Thừa: {', '.join(extra)}."
            E_(msg)

    if loai == "doan":
        if len(chapters) < 4:
            E_(f"Báo cáo đồ án cần 5 chương (tối thiểu 4 nếu gộp chương), hiện có {len(chapters)}.")
        if chapters:
            if norm(chapters[0][0]) != "GIỚI THIỆU ĐỀ TÀI":
                E_("Chương 1 phải là GIỚI THIỆU ĐỀ TÀI.")
            else:
                cmp_sections(1, chapters[0][0], chapters[0][1], DOAN_CH1)
            if norm(chapters[-1][0]) != "KẾT LUẬN VÀ HƯỚNG PHÁT TRIỂN":
                E_("Chương cuối phải là KẾT LUẬN VÀ HƯỚNG PHÁT TRIỂN.")
            else:
                cmp_sections(len(chapters), chapters[-1][0], chapters[-1][1], DOAN_CH_LAST)
            mids = " | ".join(norm(c[0]) for c in chapters[1:-1])
            for kw, what in ((("LÝ THUYẾT",), "cơ sở lý thuyết"),
                             (("THIẾT KẾ", "THỰC HIỆN", "PHƯƠNG PHÁP", "XÂY DỰNG"), "thiết kế/phương pháp thực hiện"),
                             (("KẾT QUẢ",), "kết quả và thảo luận")):
                if not any(k in mids for k in kw):
                    E_(f"Phần nội dung (chương 2–4) thiếu chương về {what}.")
            members_tbl = next((el for el in cover if is_tbl(el) and "MSSV" in p_text(el)), None)
            if members_tbl is not None and len(members_tbl.findall(q("w:tr"))) > 2:
                if not any("phân công" in s.casefold() for c in chapters for s in c[1]):
                    W_("Báo cáo nhóm nên có mục “Phân công công việc” (Chương 3).")
    else:
        if not chapters:
            E_("Chưa có BÀI nào.")
        for k, (title, subs) in enumerate(chapters):
            cmp_sections(start + k, title, subs, TH_MUC)

    # 5. Hinh, bang, cong thuc
    all_instr = " ".join(x.text or "" for x in body.iter(q("w:instrText")))

    def region_paras(region):
        for el in region:
            if is_p(el):
                yield el
            elif is_tbl(el):
                cap = el.find(f"{q('w:tblPr')}/{q('w:tblCaption')}")
                if cap is None:
                    yield from el.iter(q("w:p"))
    skip = ("Heading", "Tieude", "Tailieu", "Caption", "TOC", "TableofFigures")
    body_text = "\n".join(p_text(p) for p in region_paras(main) if not (p_style(p) or "").startswith(skip))
    n_fig = n_tbl = n_eq = 0
    for k, el in enumerate(main):
        if not is_p(el):
            continue
        st = p_style(el)
        if st == "Caption":
            txt = p_text(el).strip()
            m = re.match(r"^(Hình|Bảng)\s+(\d+\.\d+)", txt)
            if not m:
                W_(f"Chú thích không đúng dạng “Hình x.y: ...”/“Bảng x.y: ...”: “{txt[:60]}”.")
                continue
            label = f"{m.group(1)} {m.group(2)}"
            if m.group(1) == "Hình":
                n_fig += 1
                prev = main[k - 1] if k else None
                if prev is None or not (prev.find(f".//{q('w:drawing')}") is not None or is_tbl(prev)):
                    W_(f"{label}: chú thích hình phải đặt ngay DƯỚI hình.")
            else:
                n_tbl += 1
                nxt = main[k + 1] if k + 1 < len(main) else None
                if nxt is None or not is_tbl(nxt):
                    W_(f"{label}: chú thích bảng phải đặt ngay TRÊN bảng.")
            bms = [b.get(q("w:name")) for b in el.iter(q("w:bookmarkStart"))]
            referenced = any(bm and f"REF {bm} " in all_instr for bm in bms) or \
                re.search(re.escape(label) + r"(?![\d.]\d)", body_text) is not None
            if not referenced:
                W_(f"{label} chưa được nhắc đến trong nội dung (ví dụ: “... như Hình 2.1”).")
        elif st == "Congthuc":
            n_eq += 1
            nxt = next((x for x in main[k + 1:] if is_p(x) and p_text(x).strip()), None)
            if nxt is None or not re.match(r"^\s*(trong đó|với|ở đây|where)\b", p_text(nxt), re.I):
                W_(f"Công thức thứ {n_eq} chưa có đoạn giải thích ký hiệu ngay sau (bắt đầu bằng “trong đó: ...”).")
    for el in main:
        if is_tbl(el):
            cap = el.find(f"{q('w:tblPr')}/{q('w:tblCaption')}")
            if cap is None and len(el.findall(q("w:tr"))) < 2:
                E_("Có bảng chưa có dòng dữ liệu.")
    for ext in body.iter("{http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing}extent"):
        if int(ext.get("cx", "0")) > TEXT_W * 635 + 1000:
            E_("Có hình rộng vượt quá lề trang.")
            break

    # 6. Tai lieu tham khao (IEEE)
    refs, ref_txt = [], {}
    for el in main:
        if is_p(el) and p_style(el) == "Tailieuthamkhao":
            m = re.match(r"^\[(\d+)\]\s*(.*)$", p_text(el).strip())
            if m:
                refs.append(int(m.group(1)))
                ref_txt[int(m.group(1))] = m.group(2)
            else:
                E_(f"Tài liệu tham khảo không bắt đầu bằng [n]: “{p_text(el)[:60]}”.")
    cited = []
    for el in list(region_paras(front)) + list(region_paras(main)):
        if (p_style(el) or "").startswith(("Tailieu", "TOC", "TableofFigures")):
            continue
        for m in CITE_RE.finditer(p_text(el)):
            for n in _expand(m.group(1)):
                if n not in cited:
                    cited.append(n)
    if refs != list(range(1, len(refs) + 1)):
        E_(f"Danh mục tài liệu tham khảo phải đánh số liên tục [1], [2], ... (hiện: {refs}).")
    miss = [n for n in cited if n not in refs]
    if miss:
        E_(f"Trích dẫn tới tài liệu không có trong danh mục: {', '.join(f'[{n}]' for n in miss)}.")
    unc = [n for n in refs if n not in cited]
    if unc:
        E_(f"Tài liệu chưa được trích dẫn trong nội dung: {', '.join(f'[{n}]' for n in unc)}.")
    if cited and [n for n in cited if n in refs] != sorted(n for n in cited if n in refs):
        W_("Số trích dẫn nên tăng dần theo thứ tự xuất hiện lần đầu ([1] trước [2]...).")
    if not refs:
        E_("Danh mục tài liệu tham khảo đang trống.")
    for n, t in ref_txt.items():
        if "http" in t and not ("[Online]" in t and "Available:" in t and ("Truy cập" in t or "Accessed" in t)):
            W_(f"[{n}] là trang web: cần dạng “...[Online]. Available: URL. [Truy cập: ngày/tháng/năm].”")
        if not re.search(r"(19|20)\d{2}", t):
            W_(f"[{n}] thiếu năm xuất bản.")

    # 7. Phan dau do an: do dai, chu viet tat
    if loai == "doan":
        def words_after(title):
            t = next((el for el in front if is_p(el) and norm(p_text(el)) == title), None)
            n, cur = 0, (t.getnext() if t is not None else None)
            while cur is not None and not (is_p(cur) and p_style(cur) in ("Tieudetrang", "Tieudemuc")):
                if is_p(cur) and p_style(cur) == "Noidung":
                    n += len(p_text(cur).split())
                cur = cur.getnext()
            return n if t is not None else None
        for title in ("LỜI CẢM ƠN", "TÓM TẮT"):
            n = words_after(title)
            if n is not None and n and not 90 <= n <= 450:
                W_(f"{title} dài {n} từ; quy định khoảng ½ trang (≈150–300 từ).")
        t = next((el for el in front if is_p(el) and norm(p_text(el)) == "DANH SÁCH CHỮ VIẾT TẮT"), None)
        abbr = []
        if t is not None and t.getnext() is not None and is_tbl(t.getnext()):
            for tr in t.getnext().findall(q("w:tr"))[1:]:
                abbr.append(p_text(tr.find(q("w:tc"))).strip())
        if abbr and abbr != sorted(abbr, key=str.casefold):
            W_("Danh sách chữ viết tắt chưa sắp xếp theo thứ tự chữ cái.")
        for a in abbr:
            if a and not re.search(rf"(?<![\w]){re.escape(a)}(?![\w])", body_text):
                W_(f"Chữ viết tắt “{a}” có trong danh sách nhưng không dùng trong nội dung.")
        found = sorted(t for t in set(re.findall(r"(?<![\w])([A-Z]{2,8}s?)(?![\w])", body_text))
                       if t not in abbr and t.rstrip("s") not in abbr
                       and t not in {"II", "III", "IV", "VI", "VII", "VIII", "IX", "OK", "STT", "TP"})
        if found:
            W_(f"Có thể là chữ viết tắt chưa khai báo: {', '.join(found[:15])}.")

    # 8. Trang bia
    members_tbl = next((el for el in cover if is_tbl(el) and "MSSV" in p_text(el)), None)
    if members_tbl is not None:
        rows = members_tbl.findall(q("w:tr"))[1:]
        if len(rows) > 1 and "Trưởng nhóm" not in p_text(members_tbl):
            W_("Bảng thành viên: ghi “(Trưởng nhóm)” sau họ tên trưởng nhóm.")
    gv = next((p_text(el) for el in cover if is_p(el) and p_text(el).startswith("GVHD:")), "")
    for name in [x.strip() for x in gv.replace("GVHD:", "").split(",") if x.strip()]:
        if not name.startswith("[") and not name.startswith(TITLE_PREFIX):
            W_(f"GVHD “{name}”: cần ghi học hàm, học vị viết tắt (GS., PGS., TS., ThS., KS., CN.).")

    # 9. Muc luc da cap nhat?
    toc_paras = [p for p in body.iter(q("w:p")) if (p_style(p) or "") == "TOC1"]
    if toc_paras and not any("PAGEREF" in "".join(x.text or "" for x in p.iter(q("w:instrText"))) for p in toc_paras):
        W_("Mục lục chưa có số trang: mở Word, Ctrl+A rồi F9 > Update entire table, lưu lại rồi xuất PDF.")

    print(f"  Thống kê: {len(chapters)} {word.lower()}, {n_fig} hình, {n_tbl} bảng, {n_eq} công thức, "
          f"{len(refs)} tài liệu tham khảo.")
    for e in errs:
        print("  ✗ LỖI: " + e)
    for w in warns:
        print("  ⚠ CẢNH BÁO: " + w)
    if not errs and not warns:
        print("  ✓ Không phát hiện lỗi trình bày.")
    print(f"\nKết quả: {len(errs)} lỗi, {len(warns)} cảnh báo.")
    print("Việc người viết tự kiểm tra thêm: chính tả; nội dung/số liệu đúng thực tế; mở file PDF xem phông chữ, hình ảnh.")
    return 1 if errs else 0


# ============================================================ KHUNG NOI DUNG
HEAD_COMMON = """---
# THÔNG TIN TRANG BÌA (dòng bắt đầu bằng # là ghi chú). Thay hết dấu [ ] bằng thông tin thật.
loai: {loai}
mon_hoc: [Tên môn học]
hoc_ky: [1]
nam_hoc: [2025-2026]
de_tai: [{de_tai_hint}]
gvhd: [TS. Họ và tên, ThS. Họ và tên]
lop: [Mã lớp]
# nhom: để trống nếu làm cá nhân (dòng "Nhóm số" sẽ bị xóa)
nhom: [Số nhóm]
# thoi_gian: tháng/năm in cuối trang bìa; bỏ trống = tháng hiện tại
thoi_gian:
{extra}thanh_vien:
# Mỗi dòng: Họ và tên | MSSV | Nhiệm vụ. Trưởng nhóm ghi thêm (Trưởng nhóm) sau họ tên.
- [Họ và tên] (Trưởng nhóm) | [MSSV] | [Nhiệm vụ]
- [Họ và tên] | [MSSV] | [Nhiệm vụ]
---
"""

DOAN_BODY = """
# LỜI CẢM ƠN
<!-- Khoảng ½ trang (150–250 từ): cảm ơn GVHD (ghi đúng học hàm, học vị), Khoa Điện tử - Viễn thông,
     cá nhân/đơn vị đã hỗ trợ. Ngày ký lấy từ dòng ngay_ky (mặc định hôm nay). -->

# TÓM TẮT
<!-- Khoảng ½ trang: đề tài giải quyết vấn đề gì, phương pháp thực hiện, kết quả chính (có số liệu).
     Không trích dẫn, không hình/bảng. Nếu GV yêu cầu thêm tiếng Anh: thêm mục "# ABSTRACT" ngay sau. -->

# DANH SÁCH CHỮ VIẾT TẮT
<!-- Chỉ liệt kê chữ viết tắt THỰC SỰ dùng trong báo cáo; script tự sắp xếp A→Z. -->
| Chữ viết tắt | Tiếng Anh | Tiếng Việt |
|---|---|---|
| [ABC] | [Tên đầy đủ tiếng Anh] | [Nghĩa tiếng Việt] |

# GIỚI THIỆU ĐỀ TÀI
## Bối cảnh
<!-- Bối cảnh thực tế/kỹ thuật dẫn đến vấn đề cần giải quyết; có trích dẫn [n]. -->
## Lý do chọn đề tài
<!-- Tính cấp thiết, ý nghĩa khoa học và thực tiễn. -->
## Mục tiêu đề tài
<!-- Các mục tiêu cụ thể, đo lường được (gạch đầu dòng "- "). -->
## Đối tượng và phạm vi thực hiện
<!-- Đề tài làm gì và KHÔNG làm gì. -->
## Phương pháp thực hiện
<!-- Tìm hiểu tài liệu, mô phỏng, thiết kế – thi công, lập trình, thực nghiệm... -->
## Bố cục báo cáo
<!-- Mỗi chương 1–2 câu: Chương 1 ..., Chương 2 ..., ... Chương 5 ... -->

# CƠ SỞ LÝ THUYẾT
<!-- Chỉ lý thuyết liên quan TRỰC TIẾP đến phần thực hiện; ngắn gọn; có trích dẫn [n]. -->
## [Tên nội dung lý thuyết 1]
### [Tên tiểu mục]
## [Tên nội dung lý thuyết 2]

# THIẾT KẾ VÀ THỰC HIỆN
## Yêu cầu hệ thống
<!-- Hoặc "Yêu cầu bài toán": yêu cầu chức năng, yêu cầu kỹ thuật, thông số mục tiêu. -->
## Sơ đồ khối tổng quát
<!-- Nhắc hình trước khi đặt hình: "Sơ đồ khối tổng quát được trình bày ở @fig:sodokhoi." -->
![Sơ đồ khối tổng quát của hệ thống](?){#fig:sodokhoi}
## Thiết kế chi tiết
### [Phần cứng / Thuật toán / Phần mềm]
<!-- Sơ đồ nguyên lý, lưu đồ giải thuật, lựa chọn linh kiện, tính toán thiết kế ($$...$$ {#eq:...}). -->
## Phân công công việc
<!-- Bắt buộc với báo cáo nhóm. Nhắc @tbl:phancong trong đoạn văn. -->
Bảng: Phân công công việc trong nhóm {#tbl:phancong}
| STT | Họ và tên | Công việc phụ trách | Mức độ hoàn thành |
|---|---|:---|---|
| 1 | [Họ và tên] | [Công việc] | [100%] |

# KẾT QUẢ VÀ THẢO LUẬN
## Kết quả thực hiện
<!-- Hình sản phẩm, kết quả mô phỏng/đo đạc, giao diện... Số liệu THẬT. -->
## Đánh giá kết quả
<!-- So sánh với mục tiêu ở Chương 1 (@tbl:sosanh); phân tích nguyên nhân sai số/hạn chế. -->
Bảng: So sánh kết quả với mục tiêu đề ra {#tbl:sosanh}
| STT | Tiêu chí | Mục tiêu | Kết quả đạt được |
|---|---|---|---|
| 1 | [Tiêu chí] | [Mục tiêu] | [Kết quả] |

# KẾT LUẬN VÀ HƯỚNG PHÁT TRIỂN
## Kết luận
<!-- Tóm tắt kết quả đã đạt được, phạm vi ứng dụng. -->
## Hạn chế
## Hướng phát triển

# TÀI LIỆU THAM KHẢO
<!-- Chuẩn IEEE, đánh số theo thứ tự trích dẫn lần đầu. Mỗi tài liệu một dòng bắt đầu bằng [n]:
[1] A. Author, B. Author, “Tên bài báo,” *Tên tạp chí*, vol. x, no. y, pp. 1–10, 2023.
[2] A. Author, *Tên sách*, 3rd ed. Nơi XB: Nhà XB, 2020, pp. 68–73.
[3] Tên tổ chức, “Tên trang,” Tên website. [Online]. Available: https://... [Truy cập: 05/12/2026].
[4] Tên hãng, “Tên datasheet,” Mã tài liệu, 2021. -->

# PHỤ LỤC
<!-- Nếu có: mã nguồn, sơ đồ nguyên lý chi tiết, bảng số liệu đầy đủ... Mỗi phụ lục: "## Phụ lục A. Tên".
     Không có phụ lục thì xóa cả mục này. -->
"""

TH_BAI = """
# [Tên bài {n}]
## Mục tiêu
<!-- Sau bài {loai_txt}, sinh viên có thể: ... (gạch đầu dòng). -->
## Cơ sở lý thuyết
<!-- Tóm tắt ngắn gọn lý thuyết cần dùng, công thức tính toán ($$ ... $$ {{#eq:...}} + "trong đó: ..."). -->
## Thiết bị, dụng cụ và phần mềm
<!-- Nhắc @tbl:thietbi{n} trong đoạn văn. -->
Bảng: Danh sách thiết bị, dụng cụ và phần mềm {{#tbl:thietbi{n}}}
| STT | Tên thiết bị / phần mềm | Số lượng / Phiên bản | Ghi chú |
|---|---|---|---|
| 1 | [Tên] | [Số lượng / phiên bản] | [Ghi chú] |
## Trình tự thực hiện
<!-- Các bước theo thứ tự (1. 2. 3.); sơ đồ kết nối/mạch đo/lưu đồ (@fig:sodo{n}). -->
![Sơ đồ kết nối / sơ đồ mạch thực hành](?){{#fig:sodo{n}}}
## Kết quả
<!-- Số liệu đo THẬT, ảnh chụp màn hình, dạng sóng, kết quả mô phỏng; có đơn vị. -->
Bảng: Kết quả đo {{#tbl:ketqua{n}}}
| Lần đo | [Đại lượng 1 (đơn vị)] | [Đại lượng 2 (đơn vị)] | Sai số (%) |
|---|---|---|---|
| 1 | [...] | [...] | [...] |
## Phân tích và nhận xét
<!-- So sánh với lý thuyết, giải thích nguyên nhân sai số, nhận xét. -->
## Trả lời câu hỏi
<!-- Câu 1, Câu 2, ... trả lời đúng, đủ. Không có câu hỏi: ghi rõ "Bài {loai_txt} không có câu hỏi." -->
## Kết luận
<!-- Những gì đạt được và rút ra sau bài. -->
"""

TH_TAIL = """
# TÀI LIỆU THAM KHẢO
<!-- Chuẩn IEEE, mỗi dòng bắt đầu bằng [n]; tài liệu nào cũng phải được trích dẫn trong nội dung. -->

# PHỤ LỤC
<!-- Nếu có (mã nguồn, số liệu đầy đủ...): "## Phụ lục A. Tên". Không có thì xóa cả mục này. -->
"""


def init(loai: str, so_bai: int, out: Path) -> int:
    if out.exists():
        sys.exit(f"{out} đã tồn tại, không ghi đè. Chọn tên khác bằng -o.")
    if loai == "doan":
        text = HEAD_COMMON.format(loai=loai, de_tai_hint="Tên đề tài", extra="# ngay_ky: dd/mm/yyyy cuối Lời cảm ơn; bỏ trống = hôm nay\nngay_ky:\n") + DOAN_BODY
    else:
        loai_txt = "thực hành" if loai == "thuchanh" else "tập"
        hint = "BÀI 1 – Tên bài thực hành" if loai == "thuchanh" else "BÀI 1 – Tên bài tập"
        extra = "# bai_bat_dau: số của BÀI đầu tiên (VD báo cáo riêng bài 3 thì ghi 3)\nbai_bat_dau: 1\n"
        text = HEAD_COMMON.format(loai=loai, de_tai_hint=hint, extra=extra)
        text += "".join(TH_BAI.format(n=n, loai_txt=loai_txt) for n in range(1, so_bai + 1)) + TH_TAIL
    out.parent.mkdir(parents=True, exist_ok=True)
    out.write_text(text, encoding="utf-8")
    print(f"Đã tạo khung nội dung: {out}")
    return 0


def main():
    ap = argparse.ArgumentParser(description="Dựng báo cáo đúng mẫu Khoa ĐT-VT, ĐH KHTN – ĐHQG TP.HCM")
    sub = ap.add_subparsers(dest="cmd", required=True)
    a = sub.add_parser("init", help="tạo file Markdown khung theo đúng bố cục mẫu")
    a.add_argument("--loai", required=True, choices=list(TEMPLATES))
    a.add_argument("--so-bai", type=int, default=1)
    a.add_argument("-o", "--out", type=Path, default=Path("baocao.md"))
    b = sub.add_parser("build", help="dựng file .docx (và PDF) từ file Markdown")
    b.add_argument("src", type=Path)
    b.add_argument("-o", "--out", type=Path)
    b.add_argument("--pdf", action="store_true", help="xuất thêm PDF")
    b.add_argument("--no-word", action="store_true", help="không gọi Microsoft Word")
    b.add_argument("--no-check", action="store_true")
    c = sub.add_parser("check", help="soát lỗi trình bày file .docx theo quy định")
    c.add_argument("docx", type=Path)
    args = ap.parse_args()
    if args.cmd == "init":
        return init(args.loai, max(1, args.so_bai), args.out)
    if args.cmd == "build":
        return build(args.src, args.out, args.pdf, not args.no_word, not args.no_check)
    return check(args.docx)


if __name__ == "__main__":
    sys.exit(main())
