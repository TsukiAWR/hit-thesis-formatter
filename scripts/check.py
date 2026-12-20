"""Read-only DOCX inspection. The input is never handed to Word."""

from pathlib import Path
from io import BytesIO
from hashlib import sha256
from html import escape
from collections import Counter
from zipfile import ZipFile
import argparse
import json
import re
from docx import Document
from rules import cross_checks, coverage
from docx.oxml.ns import qn
from lxml import etree as ET

ROOT = Path(__file__).resolve().parents[1]
RULES = {
    r["id"]: r
    for r in json.loads((ROOT / "references/规则对照.json").read_text(encoding="utf8"))[
        "rules"
    ]
}
W = {"w": qn("w:r").split("}")[0][1:]}


def get(x, key, default=None):
    return x.get(qn("w:" + key), default) if x is not None else default


def audit(data, thesis=False, symbols=()):
    d = Document(BytesIO(data))
    issues = []

    def report(code, loc, actual, target, level="问题"):
        issues.append((level, code, loc, actual, target))

    styles = {x.style_id: x.element for x in d.styles}

    def chain(name):
        used = set()
        while name in styles and name not in used:
            used.add(name)
            s = styles[name]
            yield s
            name = get(s.find("w:basedOn", W), "val")

    defaults = d.styles.element.find("w:docDefaults", W)

    def value(layers, path, key="val"):
        for layer in layers:
            if layer is None:
                continue
            val = get(layer.find(path, W), key)
            if val is not None:
                return val

    def label(p):
        return "".join(p.xpath(".//w:t/text()", namespaces=W))

    def inspect(p, loc, size=None, face=None, caption=None):
        ps = get(p.find("w:pPr/w:pStyle", W), "val", "Normal")
        base = [p, *chain(ps)]
        seen = set()
        for r in p.findall(".//w:r", W):
            text = "".join(x.text or "" for x in r.findall("w:t", W)).strip()
            if not text:
                continue
            rs = get(r.find("w:rPr/w:rStyle", W), "val")
            layers = [
                r,
                *chain(rs),
                *base,
                defaults.find("w:rPrDefault", W) if defaults is not None else None,
            ]

            def attr(n, k="val"):
                return value(layers, "w:rPr/w:" + n, k)

            color = attr("color")

            def flag(code, msg, expected, level="问题"):
                if msg not in seen:
                    report(code, loc + " · " + text[:18], msg, expected, level)
                    seen.add(msg)

            if caption:
                for layer in layers:
                    if layer is None or layer is p:
                        continue
                    bold = layer.find("w:rPr/w:b", W)
                    if bold is not None:
                        if get(bold, "val", "1") not in ("0", "false", "off"):
                            flag(
                                "R072" if caption == "图" else "R062",
                                caption + "题加粗",
                                "题序和题名均用常规字重",
                            )
                        break
            if color and color.lower() not in ("auto", "000000"):
                flag("R001", "字体 #" + color, "纯黑 #000000")
            elif color is None or color == "auto":
                flag(
                    "R001",
                    "未显式指定字色或自动色",
                    "确认黑色显示并固定为 #000000",
                    "待核",
                )
            elif attr("color", "themeColor"):
                flag("R001", "使用主题色", "核实实际字色，固定为纯黑", "待核")
            if r.find("w:rPr/w:vanish", W) is not None and attr("vanish") not in (
                "0",
                "false",
                "off",
            ):
                flag("R001", "文字隐藏", "查明隐藏原因，确保可见", "待核")
            if size:
                ref = (
                    "R061"
                    if "行第" in loc
                    else "R030"
                    if ps.lower().startswith("toc")
                    else "R010"
                )
                sz = attr("sz")
                if sz and int(sz) / 2 not in size:
                    flag(
                        ref,
                        "字号 " + str(int(sz) / 2) + " pt",
                        " / ".join(map(str, size)) + " pt",
                    )
                for k, pattern, expected in [
                    ("eastAsia", "[一-鿿]", face),
                    ("ascii", "[a-zA-Z0-9]", "Times New Roman"),
                ]:
                    if expected and re.search(pattern, text):
                        actual = attr("rFonts", k)
                        if actual and actual.lower() != expected.lower():
                            flag(
                                ref,
                                actual,
                                expected,
                                "待核" if attr("rFonts", k + "Theme") else "问题",
                            )
                        elif not actual:
                            flag(ref, "字体未解析", expected, "待核")
        return base

    for i, s in enumerate(d.sections, 1):
        for k, n, v in zip(
            "page_width page_height top_margin bottom_margin left_margin right_margin header_distance footer_distance".split(),
            "纸宽 纸高 上边距 下边距 左边距 右边距 页眉距离 页脚距离".split(),
            [210, 297, 38, 30, 30, 30, 30, 23],
        ):
            a = getattr(s, k)
            if a is None or abs(a.mm - v) > 0.1:
                report(
                    "R002",
                    f"第{i}节 · " + n,
                    f"{a.mm:.2f} mm" if a is not None else "未设置",
                    f"{v} mm",
                    "问题" if k.startswith("page") else "建议",
                )
    active_footers = set()
    for section in d.sections:
        for ref in section._sectPr.xpath("w:footerReference"):
            kind = ref.get(qn("w:type"))
            if kind == "even" and not d.settings.odd_and_even_pages_header_footer:
                continue
            if kind == "first" and not section.different_first_page_header_footer:
                continue
            active_footers.add(
                str(d.part.related_parts[ref.get(qn("r:id"))].partname).lstrip("/")
            )
    with ZipFile(BytesIO(data)) as z:
        x = ET.fromstring(z.read("word/document.xml"))
        for name in z.namelist():
            if re.fullmatch(
                "word/(header[0-9]+|footer[0-9]+|footnotes|endnotes).xml", name
            ):
                for j, p in enumerate(
                    ET.fromstring(z.read(name)).findall(".//w:p", W), 1
                ):
                    base = inspect(p, name + f" 段{j}")
                    if name in active_footers:
                        codes = "".join(
                            p.xpath(
                                ".//w:instrText/text() | .//w:fldSimple/@w:instr",
                                namespaces=W,
                            )
                        )
                        text = label(p)
                        if re.search(r"\bPAGE\b", codes, re.I):
                            if (
                                not re.fullmatch(
                                    r"- (?:[0-9IVXLCDMivxlcdm]*|请更新域) -",
                                    text,
                                )
                                or value(base, "w:pPr/w:jc") != "center"
                            ):
                                report(
                                    "R009",
                                    name,
                                    text or "页码域未刷新",
                                    "居中显示 - 6 -，两侧各一个普通半角空格，保留动态 PAGE 域",
                                )
                        elif re.fullmatch(r"[- ]*\d+[\s-]*", text):
                            report(
                                "R009",
                                name,
                                text,
                                "使用动态 PAGE 域，避免手填页码",
                                "待核",
                            )
    body = x.find("w:body", W)
    plain = not any(a.style.name.startswith("Heading") for a in d.paragraphs)
    alltext = []
    chapter = ""
    prev = ""
    table = 0
    num = 0
    fig = None
    for el in body:
        if el.tag == qn("w:tbl"):
            table += 1
            cap = re.match(r"表\s*\d+[-－]\d+", prev)
            title = cap.group() if cap else f"第{table}张表"
            if not cap and chapter:
                report(
                    "R062",
                    title,
                    "上方未识别到表题",
                    "核对是否数据表及是否有表题",
                    "待核",
                )
            rows = el.findall("w:tr", W)
            for i, row in enumerate(rows, 1):
                for j, c in enumerate(row.findall("w:tc", W), 1):
                    loc = title + f" · 第{i}行第{j}列"
                    fill = get(c.find("w:tcPr/w:shd", W), "fill", "auto")
                    if i == 1 and not label(c).strip():
                        report(
                            "R063", loc, "表头无文本", "排除合并单元格后核实", "待核"
                        )
                    for p in c.findall(".//w:p", W):
                        start = len(issues)
                        inspect(
                            p, loc, (9, 10.5) if cap else None, "宋体" if cap else None
                        )
                        for m in range(start, len(issues)):
                            a, b, position, msg, t = issues[m]
                            if msg.upper() == "字体 #FFFFFF" and fill.lower() in (
                                "auto",
                                "ffffff",
                            ):
                                issues[m] = (
                                    a,
                                    b,
                                    position,
                                    "白字，单元格无显式深色底纹，可能不可见",
                                    "使用黑字白底，并检查实际显示",
                                )
                    if cap and fill.lower() not in ("auto", "ffffff"):
                        report("R060", loc, "底纹 #" + fill, "三线表建议白底", "建议")
            if cap:
                for edge in ["top", "bottom"]:
                    if get(el.find("w:tblPr/w:tblBorders/w:" + edge, W), "val") in (
                        None,
                        "none",
                        "nil",
                    ):
                        report(
                            "R060",
                            title,
                            edge + " 未检测到表级横线",
                            "核对单元格或表样式绘制的上下边线",
                            "待核",
                        )
                if rows and rows[0].find("w:trPr/w:tblHeader", W) is None:
                    report(
                        "R067", title, "首行未标注重复表头", "跨页时重复表头", "建议"
                    )
                for edge in ["left", "right", "insideV", "insideH"]:
                    val = get(el.find("w:tblPr/w:tblBorders/w:" + edge, W), "val")
                    if val and val not in ("none", "nil"):
                        report(
                            "R060",
                            title,
                            edge + " 边框 " + val,
                            "核对单元格覆盖后的三线表效果",
                            "待核",
                        )
            prev = ""
            continue
        if el.tag != qn("w:p"):
            continue
        num += 1
        txt = label(el).strip()
        alltext.append(txt)
        st = get(el.find("w:pPr/w:pStyle", W), "val", "Normal")
        sn = get(styles[st].find("w:name", W), "val", "") if st in styles else ""
        toc = sn.lower().startswith("toc")
        h = re.fullmatch(r"heading ([1-4])", sn.lower())
        if h and h[1] == "1":
            chapter = txt
        loc = f"正文流第{num}段 · " + txt[:28]
        cap = (
            re.match(r"([图表])\s*\d+[-－]\d+", txt)
            if not toc and (len(txt) < 70 or "注" in sn)
            else None
        )
        if cap and re.search("[。；！？]", txt) and "题" not in sn and "注" not in sn:
            cap = None
        if el.find(".//w:drawing", W) is not None and chapter:
            fig = loc
        if not txt:
            continue
        if fig:
            if not cap or cap[1] != "图":
                report("R075", fig, "后未紧跟识别到的图题", "核对图题及分页", "待核")
            fig = None
        normal = (
            (chapter or plain)
            and sn.lower() in ("normal", "body text", "body text first indent")
            and not txt.startswith("注")
            and not re.search(r"（\d+-\d+）$", txt)
        )
        level = int(h[1]) if h else 0
        size = (
            [0, 18, 15, 14, 12][level]
            if level
            else 10.5
            if cap
            else 12
            if toc or normal
            else None
        )
        base = inspect(
            el,
            loc,
            (size,) if size else None,
            "黑体" if h or (toc and txt.startswith("第")) else "宋体" if size else None,
            caption=cap[1] if cap else None,
        )
        if h or (normal and not cap):
            code = f"R0{39 + level}" if h else "R011"

            def para(k, a="val"):
                return value(base, "w:pPr/w:" + k, a)

            if para("spacing", "line") != "300" or para("spacing", "lineRule") not in (
                None,
                "auto",
            ):
                report(
                    code,
                    loc,
                    "行距 "
                    + str(para("spacing", "line") or "继承")
                    + " / "
                    + str(para("spacing", "lineRule") or "auto"),
                    "1.25 倍（300/240）",
                    "待核" if not para("spacing", "line") else "问题",
                )
            for side, expected in zip(
                ["before", "after"],
                [(0, 0), (100, 80), (50, 50), (50, 50), (0, 0)][level],
            ):
                lines = para("spacing", side + "Lines")
                points = para("spacing", side)
                if (
                    lines is not None
                    and int(lines) != expected
                    or lines is None
                    and (expected or points not in (None, "0"))
                ):
                    report(
                        code,
                        loc,
                        ("段前" if side == "before" else "段后")
                        + (
                            str(int(lines) / 100) + "行"
                            if lines
                            else str(int(points or 0) / 20) + " pt"
                        ),
                        str(expected / 100) + "行",
                        "待核" if lines is None and expected else "问题",
                    )
            if h and (para("jc") or "left") != ("center" if level == 1 else "left"):
                report(
                    code,
                    loc,
                    "对齐 " + str(para("jc")),
                    "居中" if level == 1 else "左对齐",
                )
            if h and not re.match(
                (r"^第\d+章" if level == 1 else r"^\d+" + r"(?:\.\d+)" * (level - 1))
                + r"  \S",
                txt,
            ):
                report(
                    code,
                    loc,
                    "未识别标准题序或间隔",
                    "检查自动编号和序题间两个半角空格",
                    "待核",
                )
            if (
                normal
                and not h
                and para("ind", "firstLineChars") != "200"
                and para("ind", "firstLine") != "480"
            ):
                report("R011", loc, "未识别两字符首缩进", "普通正文首行2字符", "建议")
        if cap:
            code = "R072" if cap[1] == "图" else "R062"
            if not re.match(r"^[图表]\d+-\d+  \S", txt):
                report(code, loc, "题序间隔或续题", "核对题序后2半角", "待核")
            if value(base, "w:pPr/w:jc") != "center":
                report(code, loc, "未识别居中", "题注居中", "待核")
        prev = txt
    if fig:
        report("R075", fig, "文末图片", "未找到后续图题", "待核")
    if thesis:
        for k, code in [
            ("摘要", "R024"),
            ("Abstract", "R024"),
            ("目录", "R028"),
            ("结论", "R037"),
            ("参考文献", "R082"),
            ("致谢", "R087"),
        ]:
            if not any(re.sub(r"\s", "", t) == k for t in alltext):
                report(code, "全文", "未识别" + k, "核查独立章节或内容控件", "待核")
    for i, im in enumerate(d.inline_shapes, 1):
        if not 79.9 <= im.width.mm <= 90.1:
            report(
                "R076",
                f"嵌入对象{i}",
                f"{im.width.mm:.1f} mm",
                "单图80–90 mm，组合图另核",
                "待核",
            )
    cross_checks(d, thesis, report, symbols)
    return issues


def check(src, out, thesis=False, extra=(), pages=None, formatted=False, symbols=()):
    src = Path(src).resolve()
    out = Path(out).resolve()
    if src.suffix.lower() != ".docx" or out.suffix.lower() != ".html" or src == out:
        raise ValueError("仅接受 DOCX 输入和独立 HTML 输出")
    data = src.read_bytes()
    digest = sha256(data).hexdigest()
    items = audit(data, thesis, symbols) + list(extra)
    counts = Counter(i[0] for i in items)
    items.sort(key=lambda i: ["问题", "待核", "建议"].index(i[0]))
    esc = escape
    h = """<!doctype html><html lang="zh-CN"><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1"><title>Word 排版检查</title>
<style>body{font:16px/1.65 "Microsoft YaHei",sans-serif;background:#f2f5f6;max-width:1150px;margin:auto;padding:3%;overflow-wrap:anywhere}header,article,details{background:white;padding:16px 22px;margin:10px 0;border-radius:8px}header{border-top:6px solid #186553}nav{position:sticky;top:0;padding:10px;background:#e3ecea}input,select{padding:7px;font:inherit;max-width:90%}article{border-left:5px solid #b22}article[data-k=待核]{border-color:#da932e}article[data-k=建议]{border-color:#528099}h2,p{margin:5px 0}small{font-size:14px}table{border-collapse:collapse;width:100%}td,th{text-align:left;vertical-align:top;padding:8px;border-bottom:1px solid #ddd}td:nth-child(2){min-width:8em}td:first-child{white-space:nowrap}</style>"""
    h += f"<header>哈工大理工类 · 只读检查　/　{'毕业论文' if thesis else '通用报告'}<h2>{esc(src.name)}</h2><p>问题 {counts['问题']}　待核 {counts['待核']}　建议 {counts['建议']}　（按记录计）</p><small>受检文件 SHA-256　{digest}</small></header>"
    h += "<details open><summary>检查范围与限制</summary>静态抽查分节尺寸、显式及部分继承字色、常用标题与正文样式、题注、表头、表格及嵌入宽度。段号按顶层段落计，含空段，不含表内段落。未覆盖的规则不能视作通过。主题和复杂样式、分页、目录页码、图内文字、公式正斜体及语义、签章需另核。未以 Word 打开或保存原件。</details>"
    h += (
        f"<details open><summary>{'排版后验收' if formatted else '只读检查'}</summary>{'已比较正文、表格单元格和嵌入对象数量。' if formatted else ''}"
        + (
            f"Word 副本已渲染 {pages} 页，抽查空页、标题、图表、黑字及目录页码。"
            if pages
            else "仅静态检查，未刷新目录或验证实际分页。"
        )
        + "</details>"
    )
    h += coverage(RULES, items, thesis, pages, Document(BytesIO(data)))
    h += '<nav><select id="filter"><option value="">所有类型</option><option>问题</option><option>待核</option><option>建议</option></select> <input placeholder="查找表号、原文、规则" id="search"> <span id="num"></span></nav>'
    for level, code, loc, actual, target in items:
        h += f'<article data-k="{level}"><b>{level}　{code}　{esc(loc)}</b><p>{esc(actual)}　→　{esc(target)}</p><small>依据　{esc(RULES[code]["section"])} · {esc(RULES[code]["decision"])}</small></article>'
    h += """<script>const g=id=>document.getElementById(id);function show(){let n=0;for(const x of document.querySelectorAll('article')){x.hidden=(g('filter').value&&g('filter').value!==x.dataset.k)||!x.textContent.toLowerCase().includes(g('search').value.toLowerCase());if(!x.hidden)n++}g('num').textContent=n+' 条'}document.oninput=show;show()</script></html>"""
    if sha256(src.read_bytes()).hexdigest() != digest:
        raise RuntimeError("检查期间源文件已变更")
    out.parent.mkdir(parents=True, exist_ok=True)
    with out.open("x", encoding="utf8") as f:
        f.write(h)
    print(out, counts)
    return items


if __name__ == "__main__":
    ap = argparse.ArgumentParser()
    ap.add_argument("file", type=Path)
    ap.add_argument("--out", type=Path)
    ap.add_argument("--thesis", action="store_true")
    args = ap.parse_args()
    check(
        args.file,
        args.out or args.file.with_name(args.file.stem + "_排版检查.html"),
        args.thesis,
    )
