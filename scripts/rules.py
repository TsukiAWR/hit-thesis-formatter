"""Additional cross-paragraph checks and conservative rule-level reporting."""

import re
from collections import Counter
from html import escape
from format_doc import compact, HEADER
from math_text import math_text, verify_contexts


def cross_checks(d, thesis, report, symbols=()):
    paragraphs = d.paragraphs
    verify_contexts(paragraphs, symbols)
    titles = []
    toc = []
    keywords = []
    refs = []
    cites = set()
    inrefs = False
    chapter = 0
    seen = set()
    prior = ""
    equations = 0
    for i, p in enumerate(paragraphs, 1):
        raw = p.text.strip()
        t = compact(raw)
        sty = p.style.name.lower()
        loc = f"第{i}段 · " + raw[:28]
        if sty.startswith("toc"):
            toc.append(compact(raw.split("\t")[0]))
            continue
        if p._p.xpath(".//m:oMath|.//w:object"):
            report(
                "R059",
                loc,
                "原生公式或嵌入对象",
                "核字形、脚标、可编辑性与编号",
                "待核",
            )
        handled = (
            math_text(
                p, paragraphs[i - 2].text[-90:] if i > 1 else "", report, loc, symbols
            )
            if not inrefs
            else set()
        )
        for run in p.runs:
            if run._r in handled:
                continue
            if run.font.subscript or run.font.superscript:
                if run.text.isdigit() and run.italic:
                    report("R054", loc, "固定数字脚标为斜体", "数字脚标用正体")
                elif re.fullmatch("[A-Za-z]+", run.text):
                    report(
                        "R053",
                        loc,
                        "上下标 " + run.text,
                        "依定义区分变量、轴、变动索引和描述性代号",
                        "待核",
                    )
        if not t:
            continue
        if "〔" in t and "〕" in t:
            report("R035", loc, "模板占位文字", "替换为真实内容", "待核")
        if (
            re.search(r"\b(?:19|20)\d\d年", raw)
            and re.search(r"(?<!\d)\d{2}年代", raw)
            and "世纪" not in raw
        ):
            report("R088", loc, "年代缺少世纪", "核对年代写法", "待核")
        if sty == "heading 1":
            chapter += 1
            equations = 0
        if sty in ["heading 1", "heading 2", "heading 3"]:
            titles.append(t)
            if re.search(r"[\[［]\d+[]］]", t):
                report("R081", loc, "标题含引文", "标题不标引文")
            if len(re.sub(r"^(第\d+章|[\d.]+)", "", t)) > 15:
                report("R038", loc, "标题超过15字", "确认题名是否需要精简", "建议")
        if t == "参考文献":
            inrefs = True
            continue
        if t in (
            "致谢",
            "原创性声明和使用权限",
            "攻读学士学位期间取得创新性成果",
        ) or t.startswith("附录"):
            inrefs = False
        if inrefs:
            m = re.match(r"[\[［](\d+)[]］]", t)
            if m:
                refs.append(int(m[1]))
                if not re.search(r"[\[［][A-Z]{1,3}(/OL)?[]］]", t):
                    report(
                        "R097",
                        loc,
                        "未见常用文献类型代码",
                        "核实文献类型及载体",
                        "待核",
                    )
            continue
        for match in re.finditer(r"[\[［](\d+)[]］]", t):
            cites.add(int(match[1]))
        kw = re.match(r"^(关键词|Keywords)[:：](.*)", raw, re.I)
        if kw:
            sep = "；" if kw[1] == "关键词" else ","
            items = [s for s in re.split("[,，;；]", kw[2]) if s.strip()]
            keywords.append(len(items))
            if not 3 <= len(items) <= 6:
                report("R023", loc, str(len(items)) + " 个关键词", "3–6个", "建议")
            if (
                any(a != sep for a in re.findall("[,，;；]", kw[2]))
                or raw[-1] in ",，;；。."
            ):
                report(
                    "R026" if sep == "；" else "R027",
                    loc,
                    "分隔符或末尾标点异常",
                    "使用 " + sep + " 分隔，末尾无标点",
                )
        m = re.match(
            r"^([图表]\d+[-－]\d+)\s+", raw.replace("图 ", "图").replace("表 ", "表")
        )
        if m and (p.alignment == 1 or "注" in sty or "题" in sty):
            name = m[1]
            if name in seen and "（续" not in t:
                report(
                    "R072" if name.startswith("图") else "R062",
                    loc,
                    "题序重复",
                    "核定章内唯一序号",
                )
            seen.add(name)
            if name not in prior:
                report(
                    "R075" if name.startswith("图") else "R066",
                    loc,
                    "前文未检出相同图表号",
                    "核查正文是否先引后列",
                    "待核",
                )
        if (
            "=" in t
            and not re.search("[一-鿿]", t)
            and (p.alignment == 1 or raw.endswith(("）", ")")) or sty == "独立公式")
        ):
            equations += 1
            number = re.search(r"[（(](\d+)-(\d+)[）)]$", t)
            if chapter and (not number or int(number[2]) != equations):
                report("R055", loc, "未识别连续式号", "核对章内编号及右对齐", "待核")
            if re.search(r"(?<![A-Za-z])[mhkG](?![A-Za-z])|[A-Za-z]_[A-Za-z]", raw):
                report(
                    "R051",
                    loc,
                    "公式内有多义字母或手工下标",
                    "按量定义、单位及下标语义核查字形",
                    "待核",
                )
            for r in p.runs:
                if r.italic and re.search(
                    r"\b(sin|cos|ln|exp|[A-Z]{2,}|kg|mm)\b", r.text
                ):
                    report(
                        "R052",
                        loc,
                        "函数、单位或缩写可能倾斜",
                        "固定代号应正体",
                        "待核",
                    )
                    break
        prior += t
    if toc:
        for t in titles:
            if t not in toc:
                report("R032", t, "未在普通目录段中匹配", "核对目录域及标题", "待核")
    elif thesis or len(titles) > 2:
        report("R028", "目录", "未识别到目录条目", "更新目录或核对内容控件", "待核")
    if len(set(keywords)) > 1:
        report("R026", "中英文摘要", "关键词数量不同", "逐一对应")
    if refs:
        if refs != list(range(1, len(refs) + 1)):
            report("R077", "参考文献", "编号有重复或跳号", "检查顺序编码")
        if cites - set(refs):
            report(
                "R077",
                "正文",
                "未匹配文献号 " + str(sorted(cites - set(refs))),
                "检查文后条目",
                "待核",
            )
    if thesis:
        if len(refs) < 15:
            report(
                "R078",
                "参考文献",
                f"识别到 {len(refs)} 个显式编号",
                "一般至少15篇，另查自动编号、外文与年限",
                "建议",
            )
        if len(keywords) < 2:
            report(
                "R024", "摘要", "未识别完整双语关键词", "核对中英文摘要及关键词", "待核"
            )
        if not any("原创性声明" in p.text for p in paragraphs):
            report("R086", "论文后置部分", "未见声明", "核原件、授权及签名", "待核")
        if not any(
            HEADER in "".join(h.itertext())
            for h in [
                part._element
                for part in d.part.package.parts
                if str(part.partname).startswith("/word/header")
            ]
        ):
            report("R006", "页眉", "未找到标准页眉", HEADER, "待核")
    if any(p._p.xpath(".//w:hyperlink") for p in paragraphs):
        names = set(d._element.xpath("//w:bookmarkStart/@w:name"))
        for a in set(d._element.xpath("//w:hyperlink/@w:anchor")) - names:
            if a:
                report("R032", "内部链接", a, "核实目标书签", "待核")


def coverage(rules, items, thesis, pages, d):
    findings = Counter(r[1] for r in items)
    tested = {1, 2}
    for p in d.paragraphs:
        if not p.text.strip():
            continue
        name = p.style.name.lower()
        if name.startswith("toc"):
            tested.add(30)
        if name in ("normal", "body text", "body text first indent"):
            tested.update([10, 11])
        if re.fullmatch("heading [1-4]", name):
            tested.update([38, 39 + int(name[-1])])
        if re.match(r"^图\s*\d+-\d+", p.text):
            tested.update([72, 75])
        if re.match(r"^表\s*\d+-\d+", p.text):
            tested.update([60, 61, 62, 63, 66])
        if "关键词" in p.text[:5]:
            tested.add(23)
    if d.inline_shapes:
        tested.add(76)
    if pages:
        tested.add(3)
        if 40 in tested:
            tested.update([8, 9, 45])
        if 30 in tested:
            tested.add(32)
        if d.tables:
            tested.add(67)
    academic = {5, 6, 12, *range(13, 28), 33, 34, 36, 37, 78, 84, 85, 86, 87}
    if thesis:
        tested.update([6, 24, 28, 37, 78, 82, 86, 87])
    entries = []
    for code, r in rules.items():
        n = int(code[1:])
        if code in findings:
            status = (
                "有问题"
                if any(x[1] == code and x[0] == "问题" for x in items)
                else "建议或待核"
            )
        elif not thesis and n in academic:
            status = "未启用论文专项"
        elif n in tested:
            status = "抽查无告警"
        else:
            status = "待核或无适用对象"
        entries.append(
            f"<tr><td>{code}</td><td>{status}</td><td>{escape(r['section'])}</td><td>{escape(r['decision'])}</td></tr>"
        )
    return (
        "<details><summary>全部规则及检查边界（103 条）</summary><p>抽查无告警只代表识别范围内无提示，不能证明整条规则通过。非适用对象和未自动化的要求请结合文档复核。</p><table><tr><th>编号</th><th>状态</th><th>依据</th><th>验收要求</th></tr>"
        + "".join(entries)
        + "</table></details>"
    )
