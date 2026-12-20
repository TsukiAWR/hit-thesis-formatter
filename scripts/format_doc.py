"""Structure-preserving DOCX transformations. Never open a source for writing."""

from copy import deepcopy
from math_text import math_text, semantic_text, verify_contexts
from io import BytesIO
import re
from docx import Document
from docx.shared import Pt, Mm, RGBColor
from docx.enum.text import WD_TAB_ALIGNMENT as Tab
from docx.enum.style import WD_STYLE_TYPE
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.text.run import Run
from docx.text.paragraph import Paragraph
from docx.table import Table

HEADER = "哈尔滨工业大学本科毕业论文（设计）"
SPECIAL = (
    "摘要",
    "Abstract",
    "目录",
    "结论",
    "参考文献",
    "致谢",
    "攻读学士学位期间取得创新性成果",
    "原创性声明和使用权限",
    "原创性声明",
    "使用授权说明",
    "物理量名称及符号表",
)
BLACK = RGBColor(0, 0, 0)


def compact(t):
    return re.sub(r"\s", "", t)


def add(parent, k, **attrs):
    x = OxmlElement("w:" + k)
    for a, v in attrs.items():
        x.set(qn("w:" + a), str(v))
    parent.append(x)
    return x


def drop(parent, *names):
    for name in names:
        for x in parent.findall(qn("w:" + name)):
            parent.remove(x)


def font(r, size, face="宋体", bold=None):
    f = r.font
    f.name = "Times New Roman"
    f.size = Pt(size)
    f.color.rgb = BLACK
    if bold is not None:
        f.bold = bold
    x = r._element.get_or_add_rPr().rFonts
    for k in list(x.attrib):
        if "theme" in k.lower():
            del x.attrib[k]
    x.set(qn("w:eastAsia"), face)


def layout(p, size=12, align=3, indent=0, head=0, keep=False, line=1.25):
    x = p._p.get_or_add_pPr()
    drop(x, "spacing", "ind", "snapToGrid", "contextualSpacing")
    f = p.paragraph_format
    f.first_line_indent = Pt(indent)
    f.left_indent = f.right_indent = Pt(0)
    f.alignment = align
    f.space_before = f.space_after = Pt(0)
    f.line_spacing = line
    f.keep_with_next = bool(head or keep)
    f.keep_together = bool(head or keep)
    add(x, "snapToGrid", val=0)
    if head:
        for k, v in zip(
            ["beforeLines", "afterLines"],
            [(0, 0), (100, 80), (50, 50), (50, 50), (0, 0)][head],
        ):
            x.spacing.set(qn("w:" + k), str(v))
    for rr in p._p.xpath("./w:r|./w:hyperlink/w:r"):
        r = Run(rr, p)
        if r.text.strip():
            font(r, size, "黑体" if head else "宋体", False if head else None)
    return f


def field(p, code):
    add(p.add_run()._r, "fldChar", fldCharType="begin")
    add(p.add_run()._r, "instrText").text = " " + code + " "
    add(p.add_run()._r, "fldChar", fldCharType="separate")
    add(p.add_run()._r, "fldChar", fldCharType="end")


def classify(p):
    t = p.text.strip()
    if compact(t) in SPECIAL or p.style.name.lower().startswith("toc"):
        return 0
    m = re.fullmatch("heading ([1-4])", p.style.name.lower())
    if m:
        return int(m[1])
    if len(t) > 65 or re.search("[。！？；]$", t) or p._p.xpath("w:pPr/w:numPr"):
        return 0
    if re.match(r"^第[一二三四五六七八九十百\d]+章", t):
        return 1
    m = re.match(r"^(\d+(?:\.\d+){0,3})[.、．]?\s+[\u4e00-\u9fffA-Za-z]", t)
    if m and (
        "." in m[1]
        or re.match(r"^\d+[.、．]\s+", t)
        and not re.search("[，,；。]", t)
        or p.alignment == 1
        or any(r.bold for r in p.runs)
    ):
        return 1 + m[1].count(".")
    return 0


def prefix(p, match, new):
    # Only change the prefix of plain text runs. Keep bookmarks, citations and fields.
    if not match or p._p.xpath(".//w:fldChar|.//w:hyperlink|.//w:tab|.//w:br"):
        return
    left = match.end()
    for r in p.runs:
        if not left:
            break
        if not r.text:
            continue
        text = r.text
        if r._r.xpath(
            "./*[not(self::w:t or self::w:rPr or self::w:lastRenderedPageBreak)]"
        ):
            return
        r.text = new + text[left:]
        left = max(0, left - len(text))
        new = ""


def section_before(d, p):
    prev = p._p.getprevious()
    if prev is None:
        return
    while (
        prev is not None
        and prev.tag == qn("w:p")
        and not prev.xpath("w:pPr/w:sectPr|.//w:t|.//w:fldChar|.//w:br|.//w:drawing")
    ):
        prev = prev.getprevious()
    if prev is None or prev.tag == qn("w:p") and prev.xpath("w:pPr/w:sectPr"):
        return
    if (
        prev.tag == qn("w:p")
        and prev.xpath('.//w:br[@w:type="page"]')
        and not prev.xpath(".//w:t|.//w:fldChar|.//w:drawing")
    ):
        br = Paragraph(prev, p._parent)
        br.clear()
    else:
        br = p.insert_paragraph_before()
    br.paragraph_format.line_spacing = Pt(1)
    br.paragraph_format.space_after = Pt(0)
    section = next(
        (
            e
            for e in p._p.itersiblings()
            if e.tag == qn("w:sectPr")
            or e.tag == qn("w:p")
            and e.xpath("w:pPr/w:sectPr")
        ),
        None,
    )
    if section is None:
        return
    x = section if section.tag == qn("w:sectPr") else section.xpath("w:pPr/w:sectPr")[0]
    br._p.get_or_add_pPr().append(deepcopy(x))


def page_setup(d, front, body, thesis, header):
    def section_of(p):
        return (
            len(p._p.xpath("preceding-sibling::w:p/w:pPr/w:sectPr"))
            if p is not None
            else 0
        )

    start = section_of(front if front is not None else body)
    first = section_of(body) if body is not None else start
    for i, s in enumerate(d.sections):
        s.page_width = Mm(210)
        s.page_height = Mm(297)
        s.top_margin = Mm(38)
        s.left_margin = s.right_margin = s.bottom_margin = s.header_distance = Mm(30)
        s.footer_distance = Mm(23)
        if i < start:
            continue
        drop(s._sectPr, "docGrid", "pgNumType")
        n = add(s._sectPr, "pgNumType", fmt="upperRoman" if i < first else "decimal")
        if i in (start, first):
            n.set(qn("w:start"), "1")
        targets = [s.footer]
        if thesis or header or not s.header.is_linked_to_previous:
            targets.insert(0, s.header)
        for target in targets:
            if i > start and target.is_linked_to_previous:
                continue
            if i == start and start and target.is_linked_to_previous:
                target.is_linked_to_previous = False
            if target.tables or len(target.paragraphs) != 1:
                continue
            p = target.paragraphs[0]
            if p._p.xpath(".//w:drawing|.//w:object|.//w:pict"):
                continue
            if target._element.tag == qn("w:hdr"):
                if not (header or thesis or p.text.strip()):
                    continue
                if not p._p.xpath(".//w:fldChar") and (header or thesis):
                    p.text = header or HEADER
                layout(p, 9, 1, line=1.0)
                drop(p._p.pPr, "pBdr")
                add(
                    add(p._p.pPr, "pBdr"),
                    "bottom",
                    val="thinThickSmallGap",
                    sz=18,
                    space=1,
                    color="000000",
                )
            elif (
                not p.text.strip()
                or re.fullmatch(r"[\s第页0-9IVXLCDMivxlcdm—-]*", p.text)
                and not any(
                    x.text and x.text.strip().split()[0] != "PAGE"
                    for x in p._p.xpath(".//w:instrText")
                    if (x.text or "").strip()
                )
            ):
                p.clear()
                p.add_run("- ")
                field(p, "PAGE")
                p.add_run(" -")
                layout(p, 9, 1, line=1.0)
                for r in p.runs:
                    font(r, 9)


def three_lines(t):
    pr = t._tbl.tblPr
    drop(pr, "tblBorders", "tblInd", "tblW")
    add(pr, "tblW", type="pct", w=5000)
    t.alignment = 1
    b = add(pr, "tblBorders")
    for k in ["top", "left", "bottom", "right", "insideH", "insideV"]:
        add(
            b,
            k,
            val="single" if k in ("top", "bottom") else "nil",
            sz=12,
            color="000000",
        )
    size = (
        9
        if len(t.columns) > 5
        or any(len(c.text) > 30 for row in t.rows for c in row.cells)
        else 10.5
    )
    for i, row in enumerate(t.rows):
        tr = row._tr.get_or_add_trPr()
        drop(tr, "cantSplit", "trHeight")
        add(tr, "cantSplit")
        if not i:
            drop(tr, "tblHeader")
            add(tr, "tblHeader")
        for c in row.cells:
            tc = c._tc.get_or_add_tcPr()
            drop(tc, "shd", "tcBorders")
            add(tc, "shd", val="clear", fill="FFFFFF")
            if not i:
                add(add(tc, "tcBorders"), "bottom", val="single", sz=8, color="000000")
            for p in c.paragraphs:
                layout(
                    p, size, 1, keep=i < len(t.rows) - 1 and len(t.rows) < 13, line=1.1
                )
                drop(p._p.pPr, "shd")
                for r in p.runs:
                    rp = r._r.get_or_add_rPr()
                    drop(rp, "shd", "highlight")
                    r.font.color.rgb = BLACK
                    if not i:
                        r.bold = False


def formula(p, number):
    f = layout(p, 12, 0)
    f.keep_together = True
    f.tab_stops.clear_all()
    f.tab_stops.add_tab_stop(Mm(75), Tab.CENTER)
    f.tab_stops.add_tab_stop(Mm(149.8), Tab.RIGHT)
    if not p.text.startswith("\t"):
        r = p.add_run("\t")
        p._p.insert(1, r._r)
    if number:
        font(p.add_run("\t（" + number + "）"), 12)
    for r in p.runs:
        if (r.font.subscript or r.font.superscript) and r.text.isdigit():
            r.italic = False
    # Preserve existing superscript/subscript runs. Split simple algebra only.
    for r in list(p.runs):
        if (
            r._r.xpath("./*[not(self::w:rPr or self::w:t)]")
            or r.font.subscript
            or r.font.superscript
        ):
            continue
        if re.search("[一-鿿]", r.text):
            continue
        if re.fullmatch(r"\s*\d+(?:\.\d+)?\s*(?:m|s|h|kg|MPa|mm)\s*", r.text):
            r.italic = False
            continue
        parts = re.findall(
            r"(?:sin|cos|tan|ln|exp|log|MPa|kg|mm|(?<=\d)\s*(?:m|s|h)\b|[A-Z]{2,})|[A-Za-zα-ωΑ-Ωė][\u0300-\u036f]*|.",
            r.text,
        )
        if not parts:
            continue
        for token in parts:
            child = deepcopy(r._r)
            r._r.addprevious(child)
            sub = Run(child, p)
            sub.text = token
            sub.italic = bool(re.fullmatch(r"[A-Za-zα-ωΑ-Ωė][\u0300-\u036f]*", token))
        p._p.remove(r._r)


def transform(data, thesis=False, header=None, insert_toc=True, symbols=()):
    d = Document(BytesIO(data))
    ps = d.paragraphs
    front = next(
        (
            p
            for p in ps
            if compact(p.text) in ("摘要", "Abstract", "目录")
            and not p.style.name.lower().startswith("toc")
        ),
        None,
    )
    body = next(
        (p for p in ps if classify(p) == 1 and compact(p.text) not in SPECIAL), None
    )
    has_toc = any(
        re.search(r"\bTOC\b", v or "") for v in d._element.xpath("//w:instrText/text()")
    )
    if (
        insert_toc
        and not has_toc
        and body is not None
        and not any(p.style.name.lower().startswith("toc") for p in ps)
    ):
        title = next((p for p in ps if compact(p.text) == "目录"), None)
        if title is None:
            title = body.insert_paragraph_before("目  录")
            if front is None:
                front = title
            else:
                title.paragraph_format.page_break_before = True
        entry = body.insert_paragraph_before()
        field(entry, 'TOC \\o "1-3" \\h \\z \\t "专章,1"')
        has_toc = True
    if front is not None:
        if front._p.xpath("preceding-sibling::w:p[.//w:t]"):
            section_before(d, front)
        if body is not None:
            section_before(d, body)
    elif body is not None and body._p.xpath(
        'preceding-sibling::w:p[.//w:br[@w:type="page"]]'
    ):
        section_before(d, body)
    if "专章" not in d.styles:
        d.styles.add_style("专章", WD_STYLE_TYPE.PARAGRAPH)
    for i in range(3):
        name = "toc " + str(i + 1)
        st = next((s for s in d.styles if s.name.lower() == name), None)
        if st is None:
            st = d.styles.add_style(name, WD_STYLE_TYPE.PARAGRAPH)
        font(st, 12, "宋体" if i else "黑体", False)
        f = st.paragraph_format
        f.line_spacing = 1.25
        f.space_before = f.space_after = Pt(0)
        f.first_line_indent = Pt(0)
        f.left_indent = Pt(12 * i)
        f.tab_stops.clear_all()
        f.tab_stops.add_tab_stop(Mm(149.8), Tab.RIGHT, 1)
    chapter = 0
    counters = [0] * 4
    eq = 0
    reference = False
    start = front if front is not None else body
    before = start is not None and bool(
        start._p.xpath("preceding-sibling::w:p/w:pPr/w:sectPr")
    )
    for el in list(d._element.body):
        if el.tag == qn("w:tbl"):
            if not before:
                three_lines(Table(el, d._body))
            continue
        if el.tag != qn("w:p"):
            continue
        p = Paragraph(el, d._body)
        if start is not None and el is start._p:
            before = False
        t = p.text.strip()
        key = compact(t)
        style = p.style.name.lower()
        if (
            before
            and thesis
            and style in ("文种", "论文题名", "英文题名", "校名", "封面信息")
        ):
            size, face, bold = {
                "文种": (24, "宋体", True),
                "论文题名": (22, "黑体", False),
                "英文题名": (22, "宋体", True),
                "校名": (18, "楷体", True),
                "封面信息": (18, "宋体", True),
            }[style]
            p.alignment = 1
            for r in p.runs:
                font(r, size, face, bold)
        if before or style.startswith("toc"):
            continue
        if el.xpath(".//w:drawing|.//w:pict") and not t:
            layout(p, 12, 1, keep=True, line=1.0)
            continue
        if not t and not el.xpath(".//m:oMath|.//w:object"):
            continue
        if key in SPECIAL:
            reference = key == "参考文献"
            p.style = "专章" if key != "目录" else "Normal"
            f = layout(p, 18, 1, head=1)
            if start is None or el is not start._p:
                f.page_break_before = True
            continue
        n = classify(p)
        if n and not reference:
            p.style = "Heading " + str(n)
            m = re.match(
                r"^\s*(?:第\s*)?(\d+(?:\.\d+)*)(?:章\s*|[.、．]\s*|\s+)", p.text
            )
            counters[n - 1] += 1
            counters[n:] = [0] * (4 - n)
            numbered = bool(
                el.xpath("w:pPr/w:numPr") or p.style.element.xpath("w:pPr/w:numPr")
            )
            if m:
                numbers = list(map(int, m[1].split(".")))
                if len(numbers) == n:
                    counters[:n] = numbers
            elif (
                not numbered
                and all(counters[:n])
                and not re.match(r"^(第|[一二三四五六七八九十]+、|\d)", t)
                and not el.xpath(".//w:fldChar|.//w:hyperlink")
            ):
                seq = ".".join(map(str, counters[:n]))
                r = p.add_run(("第" + seq + "章" if n == 1 else seq) + "  ")
                el.insert(1, r._r)
            if m and not numbered:
                prefix(p, m, ("第" + m[1] + "章" if n == 1 else m[1]) + "  ")
            f = layout(p, [0, 18, 15, 14, 12][n], int(n == 1), head=n)
            if n == 1:
                chapter = int(m[1]) if m and m[1].isdigit() else chapter + 1
                eq = 0
                f.page_break_before = chapter > 1 or (
                    body is not None and el is not body._p
                )
            continue
        cap = re.match(r"^\s*([图表])\s*(\d+[-－]\d+)\s*", p.text)
        if cap and (
            "注" in style
            or "题" in style
            or not re.search("[。！？；]", t)
            and len(t) < 70
            and not re.match("所示|可知|显示|给出", p.text[cap.end() :])
        ):
            prefix(p, cap, cap[1] + cap[2] + "  ")
            layout(p, 10.5, 1, keep=cap[1] == "表")
            for node in el.xpath(".//w:r[w:t]"):
                Run(node, p).bold = False
            continue
        if reference and (t.startswith("附录") or style == "heading 1"):
            reference = False
        if reference:
            f = layout(p)
            f.left_indent = Pt(26)
            f.first_line_indent = Pt(-26)
            continue
        if el.xpath(".//m:oMathPara") or (not t and el.xpath(".//m:oMath|.//w:object")):
            layout(p, 12, 1)
            continue
        if (
            "=" in t
            and not re.search("[一-鿿]", t)
            and (
                p.alignment == 1
                or re.search(r"[（(]\d+-\d+[）)]$", t)
                or style == "独立公式"
            )
        ):
            eq += 1
            number = (
                f"{chapter}-{eq}"
                if chapter
                and not re.search(r"[（(]\d+-\d+[）)]$", t)
                and not el.xpath(".//w:fldChar")
                else None
            )
            if len(t) > 65 and "，" in t and not el.xpath(".//w:br|.//w:fldChar"):
                for r in p.runs:
                    if r.text == "，":
                        r.add_break()
                        r.add_tab()
                        break
            formula(p, number)
            continue
        if re.match(r"^(关键词|Keywords|注)[:：]", t):
            layout(p, 9 if t.startswith("注") else 12, 0)
            continue
        if style in (
            "normal",
            "body text",
            "body text first indent",
            "normal indent",
        ) and not el.xpath("w:pPr/w:numPr"):
            layout(p, indent=24)
    for im in d.inline_shapes:
        if (
            getattr(im.type, "name", None) == "PICTURE"
            and im.width
            and not 79.9 <= im.width.mm <= 90.1
        ):
            parent = im._inline.xpath("ancestor::w:p")[0]
            if (
                (
                    not start
                    or not any(
                        x is parent for x in start._p.itersiblings(preceding=True)
                    )
                )
                and len(parent.xpath(".//w:drawing")) == 1
                and not parent.xpath("ancestor::w:tc|.//w:t")
                and im.width.mm >= 60
            ):
                new = Mm(90 if im.width.mm > 90 else 80)
                im.height = int(im.height * new / im.width)
                im.width = new
    paragraphs = d.paragraphs
    verify_contexts(paragraphs, symbols)
    active = not (
        start is not None and start._p.xpath("preceding-sibling::w:p/w:pPr/w:sectPr")
    )
    for i, p in enumerate(paragraphs):
        if start is not None and p._p is start._p:
            active = True
        if compact(p.text) == "参考文献":
            active = False
        if active:
            context = paragraphs[i - 1].text[-90:] if i else ""
            math_text(p, context, symbols=symbols)
    page_setup(d, front, body, thesis, header)
    return black_copy(d)


def black_copy(d):
    for part in d.part.package.parts:
        if str(part.partname) in ("/word/footnotes.xml", "/word/endnotes.xml"):
            from docx.oxml import parse_xml
            from lxml import etree

            notes = parse_xml(part.blob)
            for r in notes.iter(qn("w:r")):
                if r.find(qn("w:t")) is not None:
                    Run(r, None).font.color.rgb = BLACK
            part._blob = etree.tostring(notes, encoding="UTF-8", xml_declaration=True)
        root = getattr(part, "_element", None)
        if root is None or not str(part.partname).startswith(
            ("/word/document", "/word/header", "/word/footer", "/word/styles")
        ):
            continue
        for c in root.iter(qn("w:color")):
            c.attrib.clear()
            c.set(qn("w:val"), "000000")
        for r in root.iter(qn("w:r")):
            if r.find(qn("w:t")) is not None:
                Run(r, None).font.color.rgb = BLACK
    buf = BytesIO()
    d.save(buf)
    return buf.getvalue()


def signature(data, symbols=()):
    """Compare text outside the TOC, all table cells and embedded object counts."""
    d = Document(BytesIO(data))
    parts = []
    for p in d.paragraphs:
        if (
            p.style.name.lower().startswith("toc")
            or compact(p.text) == "目录"
            or any(
                re.search(r"\bTOC\b", code)
                for code in p._p.xpath(".//w:instrText/text()")
            )
        ):
            continue
        s = compact(semantic_text(p, symbols))
        if classify(p):
            raw = "".join(p._p.xpath(".//w:t/text()|.//m:t/text()"))
            s = compact(re.sub(r"^\s*(?:第\d+章|\d+(?:\.\d+)*[.、．]?\s+)", "", raw))
        if "=" in s:
            s = re.sub(r"（\d+-\d+）$", "", s)
        if s:
            parts.append(s)
    return (
        parts,
        [
            [
                compact("".join(c.xpath(".//w:t/text()|.//m:t/text()")))
                for c in t._tbl.xpath(".//w:tc")
            ]
            for t in d.tables
        ],
        [
            len(d._element.xpath("//" + k))
            for k in [
                "w:drawing",
                "w:object",
                "m:oMath",
                "w:footnoteReference",
                "w:endnoteReference",
            ]
        ],
    )
