from __future__ import annotations

import argparse
import re
import sys
from io import BytesIO

try:
    from docx import Document
    from docx.opc.constants import RELATIONSHIP_TYPE as RT
    from docx.oxml import parse_xml
    from docx.oxml.ns import qn
    from docx.shared import Emu
except ImportError:
    sys.exit("خطا: کتابخانه python-docx نصب نیست.  اجرا:  pip install python-docx")

class Spec:
    # ---------- صفحه و بخش (sectPr) ----------
    PAGE_W          = 11906     # عرض A4 عمودی (توییپ)
    PAGE_H          = 16838     # ارتفاع A4
    MARGIN          = 1418      # حاشیه بالا/پایین/چپ/راست = ۲٫۵ سانتی‌متر
    HDR_FTR_DIST    = 708       # فاصله سربرگ/پاورقی از لبه = ۱٫۲۵ سانتی‌متر
    DOC_GRID_LINE   = 360       # docGrid linePitch

    # ---------- فونت‌ها و اندازه‌ها ----------
    FA_FONT         = "B Nazanin"           # فونت پیش‌فرض سند (هر چهار اسلات)
    EN_FONT         = "Times New Roman"     # فونت واژه‌های لاتین
    TEXT_COLOR      = "000000"              # رنگ متن: مشکی خالص
    BODY_SZCS       = 28       # متن فارسی بدنه = ۱۴ پوینت (szCs)
    EN_SZ           = 24       # لاتین داخل جمله = ۱۲ پوینت (sz) + ایتالیک
    CAPTION_SZCS    = 24       # فارسی کپشن شکل = ۱۲ پوینت (استایل ImageText)
    CAPTION_EN_SZ   = 20       # لاتین کپشن = ۱۰ پوینت ایتالیک (از استایل)
    TBLTITLE_SZ     = 24       # عنوان جدول = ۱۲ پوینت
    TBLHDR_SZCS     = 28       # فارسی سرستون جدول = ۱۴ پوینت (ارثی از پیش‌فرض)
    TBLDATA_SZ      = 20       # لاتینِ دادهٔ جدول = ۱۰ پوینت ایتالیک
    TBLDATA_SZCS    = 24       # فارسیِ دادهٔ جدول = ۱۲ پوینت (از استایل TableContent)
    FTR_SZ          = 24       # شماره صفحه پاورقی = ۱۲ پوینت TNR
    LANG_VAL        = "en-US"  # زبان لاتین
    LANG_BIDI       = "fa-IR"  # زبان فارسی

    # ---------- پاراگراف بدنه ----------
    BODY_AFTER      = 120      # فاصله بعد از پاراگراف = ۶ پوینت
    BODY_LINE       = 360      # فاصله سطر ۱٫۵ برابر (lineRule=auto)
    BODY_FIRSTLINE  = 283      # تورفتگی سطر اول = ۰٫۵ سانتی‌متر
    BODY_JC         = "both"   # تراز دوطرفه + bidi (راست‌به‌چپ)

    # ---------- تیترها (بولد از استایل؛ هم‌اندازه بدنه) ----------
    H1_BEFORE, H1_AFTER, H1_LINE = 240, 160, 360   # ۱۲/۸ پوینت، خط ۱٫۵
    H2_BEFORE, H2_AFTER, H2_LINE = 240, 120, 360   # ۱۲/۶ پوینت
    H3_BEFORE, H3_AFTER, H3_LINE = 200, 100, 360   # ۱۰/۵ پوینت
    H4_COLOR   = "2E74B5"     # تعریف اما بلااستفاده
    H5_COLOR   = "2E74B5"
    H6_COLOR   = "1F4D78"

    # ---------- تصویر و کپشن ----------
    IMG_BEFORE, IMG_AFTER = 160, 40    # فاصله قبل/بعد پاراگراف تصویر (۸/۲ پوینت)
    CAPTION_AFTER        = 240         # از استایل ImageText: بعد = ۱۲ پوینت
    IMG_MAX_W_EMU        = 9070 * 635  # حداکثر عرض تصویر = عرض ناحیه متن

    # ---------- جدول‌ها ----------
    TBL_TOTAL_W     = 9070      # عرض کل همه جدول‌ها (۱۶ سانتی‌متر)
    TBL_BORDER      = ('<w:top w:val="single" w:sz="4" w:space="0" w:color="auto"/>'
                      '<w:left w:val="single" w:sz="4" w:space="0" w:color="auto"/>'
                      '<w:bottom w:val="single" w:sz="4" w:space="0" w:color="auto"/>'
                      '<w:right w:val="single" w:sz="4" w:space="0" w:color="auto"/>'
                      '<w:insideH w:val="single" w:sz="4" w:space="0" w:color="auto"/>'
                      '<w:insideV w:val="single" w:sz="4" w:space="0" w:color="auto"/>')
    CELL_BORDER     = ('<w:top w:val="single" w:sz="4" w:space="0" w:color="808080"/>'
                       '<w:left w:val="single" w:sz="4" w:space="0" w:color="808080"/>'
                       '<w:bottom w:val="single" w:sz="4" w:space="0" w:color="808080"/>'
                       '<w:right w:val="single" w:sz="4" w:space="0" w:color="808080"/>')
    HDR_SHD         = '<w:shd w:val="clear" w:color="auto" w:fill="E7E6E6"/>'  # سرستون
    CELL_MAR        = ('<w:tcMar><w:top w:w="60" w:type="dxa"/><w:left w:w="100" w:type="dxa"/>'
                       '<w:bottom w:w="60" w:type="dxa"/><w:right w:w="100" w:type="dxa"/></w:tcMar>')
    TBL_MARGIN_LR   = ('<w:tblCellMar><w:left w:w="10" w:type="dxa"/>'
                       '<w:right w:w="10" w:type="dxa"/></w:tblCellMar>')
    TBLTITLE_BEFORE, TBLTITLE_AFTER = 120, 80   # ۶/۴ پوینت؛ +KeepNext

    # ---------- بلوک کد ----------
    CODE_PBDR   = ('<w:pBdr><w:top w:val="none" w:sz="0" w:space="2" w:color="FFFFFF"/>'
                   '<w:left w:val="single" w:sz="12" w:space="6" w:color="808080"/>'
                   '<w:bottom w:val="none" w:sz="0" w:space="2" w:color="FFFFFF"/>'
                   '<w:right w:val="none" w:sz="0" w:space="2" w:color="FFFFFF"/></w:pBdr>')  # خط چپ ۱٫۵ پوینت
    CODE_SHD    = '<w:shd w:val="clear" w:color="auto" w:fill="F2F2F2"/>'
    CODE_LINE   = 276          # فاصله سطر ≈ ۱٫۱۵ برابر
    CODE_IND_R  = 360          # تورفتگی راست ۰٫۶۳ سانتی‌متر (پاراگراف چپ‌به‌راست)

    # ---------- لیست‌ها ----------
    LIST_AFTER  = 80           # فاصله بعد آیتم = ۴ پوینت
    LIST_LINE   = 360
    NUM_IND     = '<w:ind w:left="720" w:hanging="360"/>'   # تورفتگی شماره‌گذاری
    NUM_FONT    = '<w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman"/><w:sz w:val="24"/>'

    # ---------- فهرست مطالب ----------
    TOC_TAB     = '<w:tab w:val="right" w:leader="dot" w:pos="9060"/>'  # نقطه‌چین تا شماره صفحه
    TOC_LINE    = 216         # فاصله سطر سطرهای فهرست (override روی ۳۲۰)
    TOC1_BEFORE = 40
    TOC2_INDENT = 360         # تورفتگی سطرهای سطح ۲
    LINK_COLOR  = "0563C1"    # رنگ هایپرلینک (استایل Hyperlink)

    @staticmethod
    def fa_digits(s: str) -> str:
        return s.translate(str.maketrans("0123456789", "۰۱۲۳۴۵۶۷۸۹"))

W_NS   = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'
W_R_NS = W_NS + ' xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"'

from xml.sax.saxutils import escape as _esc

def esc(t: str) -> str:
    return _esc(t, {'"': "&quot;"})

def _fix_ezafe(t: str) -> str:
    t = t.replace("\u06c0", "ه\u200cی")
    t = t.replace("ه\u0654", "ه\u200cی")
    return t.replace("\u0654", "").replace("\u0655", "")

def txt(t: str) -> str:
    return f'<w:t xml:space="preserve">{esc(_fix_ezafe(t))}</w:t>'

def P(x: str):
    return parse_xml(f'<w:p {W_R_NS}>{x}</w:p>')

def E(x: str, root: str):
    return parse_xml(f'<{root} {W_R_NS}>{x}</{root}>')

def append_to_body(doc, element) -> None:
    doc.element.body.insert_element_before(element, "w:sectPr")

FA_ALL = (f'<w:rFonts w:ascii="{Spec.FA_FONT}" w:eastAsia="{Spec.FA_FONT}" '
          f'w:hAnsi="{Spec.FA_FONT}" w:cs="{Spec.FA_FONT}"/>')
EN_ALL = (f'<w:rFonts w:ascii="{Spec.EN_FONT}" w:eastAsia="{Spec.EN_FONT}" '
          f'w:hAnsi="{Spec.EN_FONT}" w:cs="{Spec.EN_FONT}"/>')
EN_3   = (f'<w:rFonts w:ascii="{Spec.EN_FONT}" w:eastAsia="{Spec.EN_FONT}" '
          f'w:hAnsi="{Spec.EN_FONT}"/>')
EN_AH  = f'<w:rFonts w:ascii="{Spec.EN_FONT}" w:hAnsi="{Spec.EN_FONT}"/>'
FA_BN  = f'<w:rFonts w:ascii="{Spec.FA_FONT}" w:hAnsi="{Spec.FA_FONT}"/>'

def _style(pid: str, name: str, stype: str, rpr: str = "", ppr: str = "",
           based: str = "", default: bool = False) -> str:
    d = ' w:default="1"' if default else ""
    b = f'<w:basedOn w:val="{based}"/>' if based else ""
    n = f'<w:next w:val="{based}"/>' if based else ""
    return (f'<w:style w:type="{stype}"{d} w:styleId="{pid}"><w:name w:val="{name}"/>{b}{n}'
            f"{rpr}{ppr}</w:style>")

def _heading_style(pid: str, name: str, lvl: int, before: int, after: int) -> str:
    return _style(pid, name, "paragraph",
                  rpr="<w:rPr><w:b/><w:bCs/></w:rPr>",
                  ppr=(f"<w:pPr><w:keepNext/><w:keepLines/>"
                       f'<w:spacing w:before="{before}" w:after="{after}" '
                       f'w:line="360" w:lineRule="auto"/>'
                       f'<w:jc w:val="both"/><w:outlineLvl w:val="{lvl}"/></w:pPr>'))

def install_styles(doc) -> None:
    S = Spec
    doc_defaults = (
        "<w:docDefaults><w:rPrDefault><w:rPr>"
        f"{FA_ALL}<w:color w:val=\"{S.TEXT_COLOR}\"/>"
        f"<w:sz w:val=\"{S.BODY_SZCS}\"/><w:szCs w:val=\"{S.BODY_SZCS}\"/>"
        f"<w:lang w:val=\"{S.LANG_VAL}\" w:eastAsia=\"{S.LANG_VAL}\" w:bidi=\"{S.LANG_BIDI}\"/>"
        "</w:rPr></w:rPrDefault><w:pPrDefault/></w:docDefaults>"
    )
    styles_xml = (
        f'<w:styles {W_NS}>'
        + doc_defaults
        + _style("Normal", "Normal", "paragraph", default=True)
        + _heading_style("Heading1", "heading 1", 0, S.H1_BEFORE, S.H1_AFTER)
        + _heading_style("Heading2", "heading 2", 1, S.H2_BEFORE, S.H2_AFTER)
        + _heading_style("Heading3", "heading 3", 2, S.H3_BEFORE, S.H3_AFTER)
        + _style("Heading4", "heading 4", "paragraph",
                 rpr=f"<w:rPr><w:i/><w:iCs/><w:color w:val=\"{S.H4_COLOR}\"/></w:rPr>",
                 ppr="<w:pPr><w:outlineLvl w:val=\"3\"/></w:pPr>")
        + _style("Heading5", "heading 5", "paragraph",
                 rpr=f"<w:rPr><w:color w:val=\"{S.H5_COLOR}\"/></w:rPr>",
                 ppr="<w:pPr><w:outlineLvl w:val=\"4\"/></w:pPr>")
        + _style("Heading6", "heading 6", "paragraph",
                 rpr=f"<w:rPr><w:color w:val=\"{S.H6_COLOR}\"/></w:rPr>",
                 ppr="<w:pPr><w:outlineLvl w:val=\"5\"/></w:pPr>")
        + _style("ListParagraph", "List Paragraph", "paragraph",
                 rpr=f"<w:rPr>{EN_AH}<w:sz w:val=\"24\"/></w:rPr>", based="Normal")
        + _style("ImageText", "Image Text", "paragraph",
                 rpr=f"<w:rPr>{EN_3}<w:i/><w:sz w:val=\"{S.CAPTION_EN_SZ}\"/>"
                     f"<w:szCs w:val=\"{S.CAPTION_SZCS}\"/></w:rPr>",
                 ppr=('<w:pPr><w:bidi/><w:spacing w:after="240"/><w:jc w:val="center"/></w:pPr>'),
                 based="Normal")
        + _style("TableHeader", "Table Header", "paragraph",
                 rpr=f"<w:rPr>{EN_AH}<w:sz w:val=\"24\"/></w:rPr>",
                 ppr='<w:pPr><w:bidi/><w:jc w:val="center"/></w:pPr>', based="Normal")
        + _style("TableContent", "Table Content", "paragraph",
                 rpr=f"<w:rPr>{EN_AH}<w:i/><w:sz w:val=\"{S.TBLDATA_SZ}\"/>"
                     f"<w:szCs w:val=\"24\"/></w:rPr>",
                 ppr='<w:pPr><w:jc w:val="right"/></w:pPr>', based="Normal")
        + _style("TOC1", "toc 1", "paragraph", based="Normal",
                 ppr=('<w:pPr><w:spacing w:before="40" w:line="320" w:lineRule="exact"/>'
                      '<w:jc w:val="both"/></w:pPr>'))
        + _style("TOC2", "toc 2", "paragraph", based="Normal",
                 ppr=('<w:pPr><w:spacing w:line="320" w:lineRule="exact"/>'
                       '<w:ind w:left="360"/><w:jc w:val="both"/></w:pPr>'))
        + _style("Hyperlink", "Hyperlink", "character",
                 rpr=f"<w:rPr><w:color w:val=\"{S.LINK_COLOR}\"/><w:u w:val=\"single\"/></w:rPr>")
        + _style("Title", "Title", "paragraph",
                 rpr='<w:rPr><w:sz w:val="56"/><w:szCs w:val="56"/></w:rPr>')
        + "</w:styles>"
    )
    new_root = parse_xml(styles_xml)
    old = doc.styles.element
    for child in list(old):
        old.remove(child)
    for child in list(new_root):
        old.append(child)

def _num_el(num_id: int, abs_id: int, restart: bool = False):
    body = f'<w:abstractNumId w:val="{abs_id}"/>'
    if restart:
        body += ('<w:lvlOverride w:ilvl="0"><w:startOverride w:val="1"/></w:lvlOverride>')
    el = E(body, "w:num")
    el.set(qn("w:numId"), str(num_id))
    return el

def install_numbering(doc, n_decimal_lists: int) -> None:
    lvl = (f'<w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="{{fmt}}"/>'
           f'<w:lvlText w:val="{{mark}}"/><w:lvlJc w:val="left"/>'
           f"<w:pPr>{Spec.NUM_IND}</w:pPr><w:rPr>{Spec.NUM_FONT}</w:rPr></w:lvl>")
    abs_bullet = E('<w:multiLevelType w:val="singleLevel"/>' + lvl.format(fmt="bullet", mark="•"),
                   "w:abstractNum")
    abs_bullet.set(qn("w:abstractNumId"), "100")
    abs_dec = E('<w:multiLevelType w:val="singleLevel"/>' + lvl.format(fmt="decimal", mark="%1."),
                "w:abstractNum")
    abs_dec.set(qn("w:abstractNumId"), "101")
    try:
        root = doc.part.numbering_part.element
    except Exception:
        return
    root.append(abs_bullet)
    root.append(abs_dec)
    root.append(_num_el(100, 100))
    for i in range(n_decimal_lists):
        root.append(_num_el(102 + i, 101, restart=True))

def install_footer(doc) -> None:
    S = Spec
    footer = doc.sections[0].footer
    footer.is_linked_to_previous = False
    rpr = (f'{EN_ALL}<w:sz w:val="{S.FTR_SZ}"/><w:szCs w:val="{S.FTR_SZ}"/>')
    p_xml = (
        '<w:pPr><w:jc w:val="center"/></w:pPr>'
        f'<w:r><w:rPr>{rpr}</w:rPr><w:fldChar w:fldCharType="begin"/></w:r>'
        f'<w:r><w:rPr>{rpr}</w:rPr><w:instrText>PAGE</w:instrText></w:r>'
        f'<w:r><w:rPr>{rpr}</w:rPr><w:fldChar w:fldCharType="separate"/></w:r>'
        f'<w:r><w:rPr>{rpr}<w:noProof/></w:rPr><w:t>1</w:t></w:r>'
        f'<w:r><w:rPr>{rpr}</w:rPr><w:fldChar w:fldCharType="end"/></w:r>'
    )
    new_p = P(p_xml)
    old_p = footer.paragraphs[0]._p
    old_p.getparent().replace(old_p, new_p)

def install_section(doc) -> None:
    S = Spec
    sectPr = doc.sections[0]._sectPr
    pgSz = sectPr.find(qn("w:pgSz"))
    if pgSz is None:
        pgSz = sectPr.makeelement(qn("w:pgSz"), {})
        sectPr.insert(0, pgSz)
    pgSz.set(qn("w:w"), str(S.PAGE_W))
    pgSz.set(qn("w:h"), str(S.PAGE_H))
    pgMar = sectPr.find(qn("w:pgMar"))
    if pgMar is None:
        pgMar = sectPr.makeelement(qn("w:pgMar"), {})
        sectPr.append(pgMar)
    for k in ("top", "right", "bottom", "left"):
        pgMar.set(qn(f"w:{k}"), str(S.MARGIN))
    pgMar.set(qn("w:header"), str(S.HDR_FTR_DIST))
    pgMar.set(qn("w:footer"), str(S.HDR_FTR_DIST))
    pgMar.set(qn("w:gutter"), "0")
    if sectPr.find(qn("w:docGrid")) is None:
        dg = sectPr.makeelement(qn("w:docGrid"), {})
        dg.set(qn("w:linePitch"), str(S.DOC_GRID_LINE))
        sectPr.append(dg)

def install_settings(doc) -> None:
    st = doc.settings.element

    def set_or_add(tag, attrs):
        el = st.find(qn(tag))
        if el is None:
            el = st.makeelement(qn(tag), {qn(k): v for k, v in attrs.items()})
            anchor = st.find(qn("w:compat"))
            if anchor is None:
                anchor = st.find(qn("w:rsids"))
            if anchor is not None:
                anchor.addprevious(el)
            else:
                st.append(el)
        else:
            for k, v in attrs.items():
                el.set(qn(k), v)

    set_or_add("w:defaultTabStop", {"w:val": "720"})
    set_or_add("w:characterSpacingControl", {"w:val": "doNotCompress"})
    set_or_add("w:updateFields", {"w:val": "true"})

W    = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
WP   = "{http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing}"
A    = "{http://schemas.openxmlformats.org/drawingml/2006/main}"
RNS  = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"

ARABIC_RE   = re.compile(r"[\u0600-\u06FF]")
ASCII_RE    = re.compile(r"[\x21-\x7e]+")
URL_RE      = re.compile(r"(https?://[^\s،؛]+|www\.[^\s،؛]+)")
CAPTION_RE  = re.compile(r"^(شکل|فیگور|figure|fig)\s*[0-9۰-۹]+\s*[:：\-–.]\s*", re.I)
TBLTITLE_RE = re.compile(r"^جدول\s*[0-9۰-۹]+\s*[:：\-–.]\s*")
HNUM_RE     = re.compile(r"^\s*([0-9۰-۹]+(?:\s*\.\s*[0-9۰-۹]+){0,2})\s*[.)]?\s+(.+)$")
BULLET_RE   = re.compile(r"^[-*•●▪◦+]\s+(.*)$")
NMARK_RE    = re.compile(r"^([0-9۰-۹]+)\s*[.)]\s+(.*)$")
CODE_RE     = re.compile(
    r"""(?xi) ^\s*(\$|\#|~/|\./) |
    \b(sudo|apt|apt-get|dpkg|snap|flatpak|pacman|dnf|yum|zypper|grub-install|update-grub)\b |
    \b(cd|ls|pwd|mkdir|rmdir|rm|cp|mv|touch|chmod|chown|chgrp|stat|file|ln|cat|less|more|head|tail|grep|sed|awk|find|sort|uniq|wc|cut|tr|xargs|which|whereis|env|export|alias|history|man|echo|printf)\b |
    \b(wget|curl|tar|unzip|gzip|gunzip|rsync|scp|ssh|ping|ip|nmcli|ss|netstat|ifconfig|traceroute|dig|nslookup|whoami|id|groups|hostname|uname|uptime|date|cal|df|du|free|top|htop|ps|kill|killall|lscpu|lspci|lsusb|lsblk|blkid|fdisk|mkfs|mount|umount|swapon|journalctl|dmesg|systemctl|service|useradd|adduser|usermod|passwd|groupadd|crontab|pip3?|python3?|bash|sh|exit|reboot|shutdown|sha256sum|md5sum|base64|gparted|tasksel|inxi|neofetch|dd|bc|nc)\b |
    (&&|\|\||--version|/etc/|/usr/|/var/|\.sh\b|\.deb\b|\.iso\b|\.conf\b|\.log\b)""")

def read_source(path: str) -> list:
    src = Document(path)
    items = []
    for child in src.element.body:
        tag = child.tag
        if tag == W + "p":
            items.append(_read_para(src, child))
        elif tag == W + "tbl":
            items.append(_read_tbl(child))
        elif tag.endswith("}sdt"):
            for sub in child.iter():
                if sub.tag == W + "p":
                    items.append(_read_para(src, sub, inside_sdt=True))
                elif sub.tag == W + "tbl":
                    items.append(_read_tbl(sub))
    return items

def _para_text(p_el) -> str:
    parts = [t.text or "" for t in p_el.iter(W + "t")]
    return "".join(parts).replace("\t", " ").replace("\r", " ").replace("\n", " ").strip()

def _read_para(src, p_el, inside_sdt: bool = False) -> dict:
    style = p_el.find(f"{W}pPr/{W}pStyle")
    style_id = style.get(W + "val") if style is not None else None
    text = _para_text(p_el)
    images = []
    for inline in p_el.iter(WP + "inline"):
        blip = inline.find(f".//{A}blip")
        if blip is None:
            continue
        rid = blip.get(RNS + "embed")
        ext = inline.find(f"{WP}extent")
        cx = int(ext.get("cx", "0")) if ext is not None else 0
        cy = int(ext.get("cy", "0")) if ext is not None else 0
        if rid and rid in src.part.related_parts:
            images.append((src.part.related_parts[rid].blob, cx, cy))
    num_fmt = None
    numPr = p_el.find(f"{W}pPr/{W}numPr")
    if numPr is not None:
        num_fmt = _source_num_fmt(src, numPr.find(f"{W}numId"))
    is_toc_junk = inside_sdt or style_id in {"TOC1", "TOC2", "TOC3", "TOCHeading", "TOC"} \
        or _has_toc_field(p_el)
    return {"type": "p", "text": text, "style": style_id, "images": images,
            "num": num_fmt, "toc_junk": is_toc_junk}

def _has_toc_field(p_el) -> bool:
    for it in p_el.iter(W + "instrText"):
        v = (it.text or "").strip().upper()
        if v.startswith("TOC") or "PAGEREF" in v:
            return True
    return False

def _source_num_fmt(src, numId_el) -> str | None:
    if numId_el is None:
        return None
    nid = numId_el.get(W + "val")
    try:
        root = src.part.numbering_part.element
    except Exception:
        return None
    abs_id = None
    for num in root.findall(W + "num"):
        if num.get(W + "numId") == nid:
            a = num.find(W + "abstractNumId")
            abs_id = a.get(W + "val") if a is not None else None
            break
    if abs_id is None:
        return None
    for an in root.findall(W + "abstractNum"):
        if an.get(W + "abstractNumId") != abs_id:
            continue
        lvl = an.find(f"{W}lvl")
        if lvl is not None:
            fmt = lvl.find(W + "numFmt")
            if fmt is not None and fmt.get(W + "val") == "bullet":
                return "bullet"
            return "decimal"
    return None

def _read_tbl(tbl_el) -> dict:
    grid = [int(g.get(W + "w", "0")) for g in tbl_el.findall(f"{W}tblGrid/{W}gridCol")]
    rows = []
    for tr in tbl_el.findall(W + "tr"):
        cells = []
        for tc in tr.findall(W + "tc"):
            tcPr = tc.find(W + "tcPr")
            gs = vm = None
            if tcPr is not None:
                g = tcPr.find(W + "gridSpan")
                gs = g.get(W + "val") if g is not None else None
                v = tcPr.find(W + "vMerge")
                if v is not None:
                    vm = v.get(W + "val") or "continue"
            paras = [t for t in (_para_text(p) for p in tc.findall(W + "p")) if t]
            cells.append({"paras": paras or [""], "gridSpan": gs, "vMerge": vm})
        if cells:
            rows.append(cells)
    return {"type": "tbl", "rows": rows, "grid": grid}

def is_code_text(t: str) -> bool:
    return bool(t) and not ARABIC_RE.search(t) and len(t) < 200 and bool(CODE_RE.search(t))

def is_toc_title(t: str) -> bool:
    return t.replace("\u200c", "").replace(" ", "") == "فهرستمطالب"

def _toc_line_junk(items) -> set:
    norm = lambda s: re.sub(r"\s+", " ", s.replace("\u200c", "")).strip()
    heads = set()
    for it in items:
        if it["type"] != "p":
            continue
        t = it["text"]
        if not t or it["toc_junk"]:
            continue
        heads.add(norm(t))
        m = HNUM_RE.match(t)
        if m:
            heads.add(norm(m.group(2)))
    junk = set()
    for idx, it in enumerate(items):
        if it["type"] != "p" or not it["text"]:
            continue
        m = re.match(r"^(.+?)\s*[\t\u2026\u00b7.]*\s*[0-9۰-۹]{1,3}\s*$", it["text"])
        if m and norm(m.group(1)) in heads:
            junk.add(idx)
    return junk

def _is_english(t: str) -> bool:
    letters = [c for c in t if c.isalpha()]
    if not letters:
        return False
    latin = sum(1 for c in letters if c.isascii())
    return latin >= 0.9 * len(letters)

def classify(items, opts) -> list:
    plan = []
    fig_n = tbl_n = 0
    fence = False
    prev_was_list = False
    seen_toc_pos = False
    headings = []
    junk_lines = _toc_line_junk(items)

    for idx, it in enumerate(items):
        if it["type"] == "tbl":
            plan.append({"act": "table", **it})
            prev_was_list = False
            continue

        text, style, images, num = it["text"], it["style"], it["images"], it["num"]

        if it["toc_junk"] or idx in junk_lines or is_toc_title(text or ""):
            if not seen_toc_pos and opts.toc:
                plan.append({"act": "toc"})
                seen_toc_pos = True
            continue

        if text.strip().startswith("```"):
            fence = not fence
            continue

        if images:
            for blob, cx, cy in images:
                plan.append({"act": "image", "blob": blob, "cx": cx, "cy": cy})
            rest = text.strip()
            if rest:
                if CAPTION_RE.match(rest):
                    fig_n += 1
                    rest = _relabel(rest, "شکل", fig_n, opts)
                    plan.append({"act": "caption", "text": rest})
                else:
                    plan.append({"act": "body", "text": rest})
            prev_was_list = False
            continue

        if not text:
            if opts.keep_empty:
                plan.append({"act": "body", "text": ""})
            continue

        if style == "ImageText" or CAPTION_RE.match(text):
            fig_n += 1
            plan.append({"act": "caption", "text": _relabel(text, "شکل", fig_n, opts)})
            prev_was_list = False
            continue

        if TBLTITLE_RE.match(text):
            tbl_n += 1
            plan.append({"act": "tbltitle", "text": _relabel(text, "جدول", tbl_n, opts)})
            prev_was_list = False
            continue

        level = {"Heading1": 1, "Heading2": 2, "Heading3": 3, "Title": 1,
                 "Heading4": 4, "Heading5": 5, "Heading6": 6}.get(style)
        mnum = HNUM_RE.match(text)
        prefix = None
        if mnum and num is None and not prev_was_list and not _is_english(text):
            prefix = mnum.group(1)
            plv = min(3, prefix.count(".") + 1)
            if level is None and ("." in prefix or
                                  (len(text) <= 75 and "،" not in text)):
                level = plv
        if level and num is None:
            level = min(level, 3)
            headings.append((level, text, prefix))
            plan.append({"act": "heading", "level": level, "text": text, "prefix": prefix})
            prev_was_list = False
            continue

        if num in ("bullet", "decimal"):
            plan.append({"act": "list", "kind": num, "text": text, "en": _is_english(text)})
            prev_was_list = True
            continue
        mb = BULLET_RE.match(text)
        mn = NMARK_RE.match(text)
        if mb:
            plan.append({"act": "list", "kind": "bullet", "text": mb.group(1).strip(), "en": _is_english(mb.group(1))})
            prev_was_list = True
            continue
        if mn:
            plan.append({"act": "list", "kind": "decimal", "text": mn.group(2).strip(), "en": _is_english(mn.group(2))})
            prev_was_list = True
            continue

        if fence or is_code_text(text):
            plan.append({"act": "code", "text": text, "en": _is_english(text)})
            prev_was_list = False
            continue

        if opts.smart_headings and _next_is_blocky(items, idx) and \
           len(text) < 60 and text.endswith(":") and "،" not in text[:20]:
            headings.append((3, text, None))
            plan.append({"act": "heading", "level": 3, "text": text, "prefix": None})
            prev_was_list = False
            continue

        plan.append({"act": "body", "text": text})
        prev_was_list = False

    if opts.toc and not seen_toc_pos:
        pos = next((i for i, a in enumerate(plan) if a["act"] == "heading"), 0)
        plan.insert(pos, {"act": "toc"})

    plan = _renumber_headings(plan, headings, opts)
    plan = _group_lists(plan)
    return plan

def _next_is_blocky(items, idx) -> bool:
    for j in range(idx + 1, min(idx + 3, len(items))):
        it = items[j]
        if it["type"] == "tbl":
            return True
        t = (it.get("text") or "").strip()
        if t and (is_code_text(t) or BULLET_RE.match(t)):
            return True
    return False

def _relabel(text: str, word: str, n: int, opts) -> str:
    pat = CAPTION_RE if word == "شکل" else TBLTITLE_RE
    m = pat.match(text)
    if not m:
        return text
    if not opts.renumber_labels:
        return text
    return f"{word} {Spec.fa_digits(str(n))}:{text[m.end():]}"

def _renumber_headings(plan, headings, opts) -> list:
    if opts.renumber_headings == "never":
        return plan
    h1_prefixes = [p for (lvl, t, p) in headings if lvl == 1]
    unnumbered = not h1_prefixes or all(p is None for p in h1_prefixes)
    mode = ("always" if (opts.renumber_headings == "always" or
                         (opts.renumber_headings == "auto" and unnumbered))
            else "normalize")
    if mode == "always":
        ch = sub = sub3 = 0
        for a in plan:
            if a["act"] != "heading":
                continue
            if a["level"] == 1:
                ch += 1; sub = sub3 = 0
                a["text"] = f"{Spec.fa_digits(str(ch))}. {_strip_hnum(a['text'])}"
            elif a["level"] == 2:
                sub += 1; sub3 = 0
                a["text"] = (f"{Spec.fa_digits(str(ch))}.{Spec.fa_digits(str(sub))}. "
                             f"{_strip_hnum(a['text'])}")
            else:
                sub3 += 1
                a["text"] = (f"{Spec.fa_digits(str(ch))}.{Spec.fa_digits(str(sub))}."
                             f"{Spec.fa_digits(str(sub3))}. {_strip_hnum(a['text'])}")
    else:
        for a in plan:
            if a["act"] != "heading":
                continue
            m = HNUM_RE.match(a["text"])
            if m:
                fa_prefix = ".".join(Spec.fa_digits(p) for p in m.group(1).split("."))
                dot = "." if "." not in m.group(1) else ""
                a["text"] = f"{fa_prefix}{dot} {m.group(2)}"
    return plan

def _strip_hnum(t: str) -> str:
    m = HNUM_RE.match(t)
    return m.group(2) if m else t

def _group_lists(plan) -> list:
    gid = 0
    prev_kind = None
    for a in plan:
        if a["act"] == "list":
            if a["kind"] == "decimal":
                if prev_kind != "decimal":
                    gid += 1
                a["group"] = gid
            else:
                a["group"] = 0
            prev_kind = a["kind"]
        else:
            prev_kind = None
    return plan

def split_fa_en(text: str) -> list:
    spans = [[m.start(), m.end()] for m in ASCII_RE.finditer(text)]
    merged = []
    for s, e in spans:
        if merged and text[merged[-1][1]:s] == " " and s - merged[-1][1] == 1:
            merged[-1][1] = e
        else:
            merged.append([s, e])
    segs, pos = [], 0
    for s, e in merged:
        if pos < s:
            segs.append(("fa", text[pos:s]))
        segs.append(("en", text[s:e]))
        pos = e
    if pos < len(text):
        segs.append(("fa", text[pos:]))
    return [(k, t) for k, t in segs if t]

def _with_urls(text: str) -> list:
    out, pos = [], 0
    for m in URL_RE.finditer(text):
        if m.start() > pos:
            out.extend(split_fa_en(text[pos:m.start()]))
        out.append(("url", m.group(0)))
        pos = m.end()
    if pos < len(text):
        out.extend(split_fa_en(text[pos:]))
    return out or [("fa", text)]

def runs_xml(text: str, mode: str, doc=None) -> str:
    if mode == "code":
        return (f'<w:r><w:rPr>{EN_ALL}<w:i/><w:iCs/><w:sz w:val="24"/>'
                f'<w:szCs w:val="24"/></w:rPr>{txt(text)}</w:r>')
    parts = []
    for kind, seg in _with_urls(text):
        if not seg:
            continue
        if kind == "url":
            rid = ""
            if doc is not None:
                url = seg if seg.startswith("http") else "https://" + seg
                rid = doc.part.relate_to(url, RT.HYPERLINK, is_external=True)
            link_rpr = (f'<w:rStyle w:val="Hyperlink"/>{EN_AH}<w:i/>'
                        f'<w:sz w:val="24"/><w:szCs w:val="24"/>')
            parts.append(f'<w:hyperlink r:id="{rid}" w:history="1">'
                         f'<w:r><w:rPr>{link_rpr}</w:rPr>{txt(seg)}</w:r></w:hyperlink>')
            continue
        if kind == "fa":
            rpr = {
                "body":     "<w:rtl/>",
                "heading":  "<w:rtl/>",
                "caption":  "<w:rtl/>",
                "tbltitle": '<w:sz w:val="24"/><w:rtl/>',
                "list":     f'{FA_BN}<w:sz w:val="28"/><w:rtl/>',
                "tblheader": "<w:rtl/>",
                "tbldata":  '<w:rtl/>',
            }.get(mode, "<w:rtl/>")
            parts.append(f"<w:r><w:rPr>{rpr}</w:rPr>{txt(seg)}</w:r>")
        else:
            rpr = {
                "caption":  "",
                "tbltitle": f'{EN_ALL}<w:i/><w:iCs/><w:sz w:val="24"/><w:szCs w:val="24"/>',
                "list":     f'{EN_ALL}<w:i/><w:iCs/><w:sz w:val="24"/><w:szCs w:val="24"/>',
                "tblheader": f'{EN_AH}<w:sz w:val="24"/>',
            }.get(mode)
            if rpr is None:
                rpr = f'{EN_ALL}<w:i/><w:iCs/><w:sz w:val="24"/><w:szCs w:val="24"/>'
            if mode == "tbldata":
                if re.fullmatch(r"[0-9][0-9.\-/+A-Za-z]*", seg):
                    rpr = f'{EN_ALL}<w:sz w:val="20"/><w:szCs w:val="24"/>'
                else:
                    rpr = f'{EN_ALL}<w:i/><w:iCs/><w:sz w:val="20"/><w:szCs w:val="24"/>'
            parts.append(f"<w:r><w:rPr>{rpr}</w:rPr>{txt(seg)}</w:r>" if rpr
                         else f"<w:r>{txt(seg)}</w:r>")
    return "".join(parts)

def body_p_xml(text: str, doc, en: bool = False) -> str:
    S = Spec
    if en:
        ppr = (f'<w:pPr><w:spacing w:after="{S.BODY_AFTER}" w:line="{S.BODY_LINE}" '
               f'w:lineRule="auto"/><w:jc w:val="left"/>'
               f'<w:rPr><w:color w:val="{S.TEXT_COLOR}"/></w:rPr></w:pPr>')
    else:
        ppr = (f'<w:pPr><w:bidi/><w:spacing w:after="{S.BODY_AFTER}" w:line="{S.BODY_LINE}" '
               f'w:lineRule="auto"/><w:ind w:firstLine="{S.BODY_FIRSTLINE}"/>'
               f'<w:jc w:val="{S.BODY_JC}"/><w:rPr><w:color w:val="{S.TEXT_COLOR}"/></w:rPr></w:pPr>')
    return ppr + runs_xml(text, "body", doc)

def heading_p_xml(level: int, text: str, bm_id: int, bm_name: str, doc) -> str:
    S = Spec
    pb = '<w:pageBreakBefore/>' if level == 1 else ""
    ppr = (f'<w:pPr><w:pStyle w:val="Heading{level}"/>{pb}<w:bidi/>'
           f'<w:rPr><w:color w:val="{S.TEXT_COLOR}"/></w:rPr></w:pPr>')
    bm = (f'<w:bookmarkStart w:id="{bm_id}" w:name="{bm_name}"/>'
          f"{runs_xml(text, 'heading', doc)}"
          f'<w:bookmarkEnd w:id="{bm_id}"/>')
    return ppr + bm

def caption_p_xml(text: str, doc) -> str:
    return f'<w:pPr><w:pStyle w:val="ImageText"/></w:pPr>' + runs_xml(text, "caption", doc)

def tbltitle_p_xml(text: str, doc) -> str:
    S = Spec
    ppr = (f'<w:pPr><w:keepNext/><w:bidi/>'
           f'<w:spacing w:before="{S.TBLTITLE_BEFORE}" w:after="{S.TBLTITLE_AFTER}" '
           f'w:line="360" w:lineRule="auto"/><w:jc w:val="center"/>'
           f'<w:rPr><w:color w:val="{S.TEXT_COLOR}"/></w:rPr></w:pPr>')
    return ppr + runs_xml(text, "tbltitle", doc)

def code_p_xml(text: str) -> str:
    S = Spec
    ppr = (f'<w:pPr>{S.CODE_PBDR}{S.CODE_SHD}'
           f'<w:spacing w:line="{S.CODE_LINE}" w:lineRule="auto"/>'
           f'<w:ind w:right="{S.CODE_IND_R}"/></w:pPr>')
    return ppr + runs_xml(text, "code")

def list_p_xml(text: str, kind: str, numid: int, doc, en: bool = False) -> str:
    S = Spec
    bidi = "" if en else "<w:bidi/>"
    ind = f'<w:ind w:firstLine="{S.BODY_FIRSTLINE}"/>' if not en else ""
    jc = "left" if en else "both"
    ppr = (f'<w:pPr><w:pStyle w:val="ListParagraph"/><w:numPr><w:ilvl w:val="0"/>'
           f'<w:numId w:val="{numid}"/></w:numPr>{bidi}'
           f'<w:spacing w:after="{S.LIST_AFTER}" w:line="{S.LIST_LINE}" w:lineRule="auto"/>'
           f'{ind}<w:jc w:val="{jc}"/>'
           f'<w:rPr><w:color w:val="{S.TEXT_COLOR}"/></w:rPr></w:pPr>')
    return ppr + runs_xml(text, "list", doc)

def add_image_paragraph(doc, blob: bytes, cx: int, cy: int) -> None:
    S = Spec
    p = doc.add_paragraph()
    run = p.add_run()
    if cx:
        run.add_picture(BytesIO(blob), width=Emu(min(cx, S.IMG_MAX_W_EMU)))
    else:
        run.add_picture(BytesIO(blob))
    ppr = parse_xml(f'<w:pPr {W_NS}><w:keepNext/>'
                    f'<w:spacing w:before="{S.IMG_BEFORE}" w:after="{S.IMG_AFTER}"/>'
                    f'<w:jc w:val="center"/></w:pPr>')
    p._p.insert(0, ppr)

def _cell_widths(rows, grid) -> list:
    ncols = max(len(r) for r in rows)
    if grid and len(grid) == ncols and sum(grid) > 1000:
        total = sum(grid)
        return [max(800, int(round(w * Spec.TBL_TOTAL_W / total))) for w in grid]
    weights = []
    for c in range(ncols):
        m = max((len(" ".join(rows[r][c]["paras"])) for r in range(len(rows))
                 if c < len(rows[r])), default=8)
        weights.append(max(8, m))
    total = sum(weights)
    return [max(800, int(round(w * Spec.TBL_TOTAL_W / total))) for w in weights]

def table_xml(rows, grid) -> str:
    S = Spec
    widths = _cell_widths(rows, grid)
    ncols = len(widths)
    out = [f'<w:tblPr><w:bidiVisual/><w:tblW w:w="{S.TBL_TOTAL_W}" w:type="dxa"/>'
           f'<w:tblBorders>{S.TBL_BORDER}</w:tblBorders>{S.TBL_MARGIN_LR}'
           '<w:tblLook w:val="04A0" w:firstRow="1" w:lastRow="0" w:firstColumn="1" '
           'w:lastColumn="0" w:noHBand="0" w:noVBand="1"/></w:tblPr>',
           "<w:tblGrid>" + "".join(f'<w:gridCol w:w="{w}"/>' for w in widths) + "</w:tblGrid>"]
    for ri, row in enumerate(rows):
        header = ri == 0
        trpr = "<w:trPr><w:cantSplit/>" + ("<w:tblHeader/>" if header else "") + "</w:trPr>"
        cells = []
        for ci in range(ncols):
            cell = row[ci] if ci < len(row) else {"paras": [""], "gridSpan": None, "vMerge": None}
            gs = f'<w:gridSpan w:val="{cell["gridSpan"]}"/>' if cell["gridSpan"] else ""
            vm = (f'<w:vMerge w:val="{cell["vMerge"]}"/>'
                  if cell["vMerge"] in ("restart", "continue") else "")
            shd = S.HDR_SHD if header else ""
            tcpr = (f'<w:tcPr><w:tcW w:w="{widths[ci]}" w:type="dxa"/>{gs}{vm}'
                    f"<w:tcBorders>{S.CELL_BORDER}</w:tcBorders>{shd}{S.CELL_MAR}</w:tcPr>")
            if header:
                paras = "".join(
                    f'<w:p><w:pPr><w:pStyle w:val="TableHeader"/></w:pPr>{runs_xml(t, "tblheader")}</w:p>'
                    for t in cell["paras"])
            else:
                paras = "".join(
                    '<w:p><w:pPr><w:pStyle w:val="TableContent"/><w:bidi/>'
                    '<w:jc w:val="left"/></w:pPr>'
                    + runs_xml(t, "tbldata") + "</w:p>" for t in cell["paras"])
            cells.append(f"<w:tc>{tcpr}{paras}</w:tc>")
        out.append(f"<w:tr>{trpr}{''.join(cells)}</w:tr>")
    return "".join(out)

def toc_elements(headings: list) -> list:
    entries = [(lvl, t, bm) for (lvl, t, bm) in headings if lvl <= 2]
    if not entries:
        return []
    title = P('<w:pPr><w:jc w:val="right"/><w:rPr><w:b/><w:bCs/></w:rPr></w:pPr>'
              f'<w:r><w:rPr><w:b/><w:bCs/><w:rtl/></w:rPr>{txt("فهرست مطالب")}</w:r>')
    toc_rpr = (f'{EN_AH}<w:i/><w:noProof/><w:kern w:val="2"/><w:sz w:val="24"/>'
               f'<w:szCs w:val="24"/><w:lang w:bidi="ar-SA"/>')
    paras = []
    for i, (lvl, text, bm) in enumerate(entries):
        style = "TOC1" if lvl == 1 else "TOC2"
        ind = "" if lvl == 1 else f'<w:ind w:left="{Spec.TOC2_INDENT}"/>'
        before = (f'<w:spacing w:before="{Spec.TOC1_BEFORE}"'
                  if lvl == 1 else "<w:spacing")
        ppr = (f'<w:pPr><w:pStyle w:val="{style}"/><w:tabs>{Spec.TOC_TAB}</w:tabs><w:bidi/>'
               f'{before} w:line="{Spec.TOC_LINE}" w:lineRule="auto"/>'
               f'<w:jc w:val="left"/>{ind}<w:rPr>{toc_rpr}</w:rPr></w:pPr>')
        field_begin = field_end = ""
        if i == 0:
            field_begin = (f'<w:r><w:rPr>{toc_rpr}</w:rPr>'
                           f'<w:fldChar w:fldCharType="begin"/></w:r>'
                           f'<w:r><w:rPr>{toc_rpr}</w:rPr>'
                           f'<w:instrText xml:space="preserve"> TOC \\h \\o "1-2" </w:instrText></w:r>'
                           f'<w:r><w:rPr>{toc_rpr}</w:rPr>'
                           f'<w:fldChar w:fldCharType="separate"/></w:r>')
        if i == len(entries) - 1:
            field_end = (f'<w:r><w:rPr>{toc_rpr}</w:rPr>'
                         f'<w:fldChar w:fldCharType="end"/></w:r>')
        link_rpr = f'<w:rStyle w:val="Hyperlink"/>{EN_AH}<w:i/><w:noProof/><w:sz w:val="24"/><w:rtl/>'
        pg = f'{EN_AH}<w:i/><w:noProof/><w:sz w:val="24"/>'
        body = (f'<w:hyperlink w:anchor="{bm}" w:history="1">'
                f'<w:r><w:rPr>{link_rpr}</w:rPr>{txt(text)}</w:r>'
                f'<w:r><w:rPr>{pg}</w:rPr><w:tab/></w:r>'
                f'<w:r><w:rPr>{pg}</w:rPr><w:fldChar w:fldCharType="begin"/></w:r>'
                f'<w:r><w:rPr>{pg}</w:rPr>'
                f'<w:instrText xml:space="preserve"> PAGEREF {bm} \\h </w:instrText></w:r>'
                f'<w:r><w:rPr>{pg}</w:rPr><w:fldChar w:fldCharType="separate"/></w:r>'
                f'<w:r><w:rPr>{pg}<w:rtl/></w:rPr><w:t>1</w:t></w:r>'
                f'<w:r><w:rPr>{pg}</w:rPr><w:fldChar w:fldCharType="end"/></w:r>'
                f"</w:hyperlink>")
        paras.append(P(ppr + field_begin + body + field_end))
    sdt = E(f'<w:sdtPr><w:rPr>{EN_AH}<w:i/><w:color w:val="000000"/>'
            f'<w:sz w:val="24"/><w:rtl/></w:rPr><w:alias w:val="فهرست مطالب"/>'
            f'<w:id w:val="1527210350"/><w:sdtEndPr/></w:sdtPr><w:sdtContent></w:sdtContent>',
            "w:sdt")
    content = sdt.find(qn("w:sdtContent"))
    for p in paras:
        content.append(p)
    return [title, sdt]

def repair(in_path: str, out_path: str, opts) -> dict:
    items = read_source(in_path)
    plan = classify(items, opts)

    bm_of = {}
    toc_headings = []
    for i, a in enumerate(plan):
        if a["act"] == "heading":
            bm_of[i] = (i + 1, f"_Toc9{i + 1:07d}")
            toc_headings.append((a["level"], a["text"], f"_Toc9{i + 1:07d}"))

    doc = Document()
    install_styles(doc)
    n_dec_groups = len({a.get("group") for a in plan
                        if a["act"] == "list" and a["kind"] == "decimal"})
    install_numbering(doc, n_dec_groups)
    install_section(doc)
    install_footer(doc)
    install_settings(doc)

    counts = {"heading": 0, "body": 0, "image": 0, "caption": 0, "table": 0,
              "code": 0, "list": 0, "tbltitle": 0}
    for i, a in enumerate(plan):
        act = a["act"]
        if act == "toc":
            for el in toc_elements(toc_headings):
                append_to_body(doc, el)
            continue
        counts[act] = counts.get(act, 0) + 1
        if act == "heading":
            bm_id, bm = bm_of[i]
            append_to_body(doc, P(heading_p_xml(a["level"], a["text"], bm_id, bm, doc)))
        elif act == "body":
            append_to_body(doc, P(body_p_xml(a["text"], doc, a.get("en", False))))
        elif act == "caption":
            append_to_body(doc, P(caption_p_xml(a["text"], doc)))
        elif act == "tbltitle":
            append_to_body(doc, P(tbltitle_p_xml(a["text"], doc)))
        elif act == "code":
            append_to_body(doc, P(code_p_xml(a["text"])))
        elif act == "list":
            numid = 100 if a["kind"] == "bullet" else 101 + a.get("group", 1)
            append_to_body(doc, P(list_p_xml(a["text"], a["kind"], numid, doc, a.get("en", False))))
        elif act == "image":
            add_image_paragraph(doc, a["blob"], a["cx"], a["cy"])
        elif act == "table":
            append_to_body(doc, E(table_xml(a["rows"], a["grid"]), "w:tbl"))

    doc.save(out_path)
    return counts

def main(argv=None) -> int:
    ap = argparse.ArgumentParser(
        prog="word_stylist",
        description="تعمیر یک‌کلیکی استایل سندهای پژوهشی فارسی مطابق قالب SparkyLinux")
    ap.add_argument("inputs", nargs="+", help="فایل(های) docx ورودی")
    ap.add_argument("-o", "--output", help="مسیر خروجی (فقط با یک ورودی)")
    ap.add_argument("--no-toc", action="store_true", help="فهرست مطالب نساز")
    ap.add_argument("--no-renumber-labels", action="store_true",
                    help="شماره‌گذاری مجدد «شکل/جدول» را خاموش کن")
    ap.add_argument("--no-renumber-headings", action="store_true",
                    help="شماره‌گذاری خودکار تیترها را خاموش کن")
    ap.add_argument("--renumber-headings", action="store_true",
                    help="شماره‌گذاری تیترها را در هر حالتی از نو انجام بده")
    ap.add_argument("--smart-headings", action="store_true",
                    help="سطرهای کوتاه منتهی به «:» قبل از جدول/کد/لیست را تیتر ۳ بگیر")
    ap.add_argument("--keep-empty", action="store_true", help="پاراگراف‌های خالی را نگه دار")
    ap.add_argument("-q", "--quiet", action="store_true", help="بدون گزارش")
    args = ap.parse_args(argv)

    if args.output and len(args.inputs) > 1:
        ap.error("گزینه -o فقط با یک فایل ورودی قابل استفاده است")

    ok = 0
    for path in args.inputs:
        out = args.output or re.sub(r"\.docx$", "", path, flags=re.I) + "_styled.docx"
        opts = argparse.Namespace(
            toc=not args.no_toc,
            renumber_labels=not args.no_renumber_labels,
            renumber_headings=("never" if args.no_renumber_headings else
                               "always" if args.renumber_headings else "auto"),
            smart_headings=args.smart_headings,
            keep_empty=args.keep_empty)
        try:
            counts = repair(path, out, opts)
            ok += 1
            if not args.quiet:
                c = "، ".join(f"{v} {k}" for k, v in counts.items() if v)
                print(f"[ok] {path}  ->  {out}")
                print(f"     {c}")
        except Exception as e:
            print(f"[خطا] {path}: {e}", file=sys.stderr)
    return 0 if ok else 1

if __name__ == "__main__":
    raise SystemExit(main())