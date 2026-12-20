"""Context-sensitive typography for ordinary Word text, with shared audit rules."""

from copy import deepcopy
from itertools import groupby
import re
from docx.oxml.ns import qn
from docx.text.run import Run
from symbols import resolve

POWER = "⁰¹²³⁴⁵⁶⁷⁸⁹"
TO_DIGIT = str.maketrans(POWER, "0123456789")
TO_POWER = str.maketrans("0123456789", POWER)
# Restrict automatic inference to common index conventions and defined quantities.
BASE = r"[A-Za-zΑ-Ωα-ω][\u0300-\u036f]*"
TOKEN = re.compile(
    rf"(?<![A-Za-z0-9_])(?:(?:{BASE}[ijk]){{2,}}|{BASE}(?:[ijk]|\d{{1,2}})|[A-Zα-ω][a-z]|[α-ω][A-Z]{{2,}}|q[̈̇]?[df])(?![A-Za-z0-9_])"
)
PART = re.compile(rf"({BASE})(\d+|[A-Z]{{2,}}|[a-z])")
QUANTITY = re.compile(
    r"电压|电流|电阻|功率|温度|压力|热量|浓度|速度|时间|位移|应力|应变|载荷|长度|质量|"
    r"向量|分量|序列|矩阵|采样|节点|数组|样本|连杆|关节|转动惯量|轨迹|动力学|力矩|位形"
)
INDEX = re.compile(r"索引|序号|下标|第\s*[ijk]\s*[个项组根列行次层]|[ijk]\s*=\s*1[,，]")
CONTROL = re.compile(r"控制|比例|积分|微分|增益|反馈|diag\(")
CHEM = re.compile(r"锂|元素|化学|电池|离子|合金|化合物")
LABEL = re.compile(r"型号|缓存|产品|版本|正则化|车次|线路|等级|编号为|芯片")


def plain_groups(p):
    """Never cross a field, link, bookmark, drawing, tab or math object."""
    group = []
    depth = 0
    for child in p._p:
        markers = child.xpath(".//w:fldChar") if child.tag == qn("w:r") else []
        if (
            child.tag == qn("w:r")
            and not depth
            and not child.xpath("./*[not(self::w:rPr or self::w:t)]")
        ):
            r = Run(child, p)
            if r.text:
                group.append(r)
            continue
        if group:
            yield group
        group = []
        for marker in markers:
            typ = marker.get(qn("w:fldCharType"))
            depth = max(0, depth + (typ == "begin") - (typ == "end"))
    if group:
        yield group


def verify_contexts(paragraphs, symbols):
    if not symbols:
        return
    groups = [
        "".join(r.text for r in group)
        for p in paragraphs
        if not p.style.name.lower().startswith(("toc", "heading"))
        for group in plain_groups(p)
    ]
    for anchor, token, _ in symbols:
        if sum(t.count(anchor) for t in groups) != 1:
            raise ValueError(f"{token} 的上下文缺失或不唯一，请核对原文片段")


def infer(base, sub, context, joined):
    """Infer only supported meanings. A document-specific decision takes precedence."""
    if LABEL.search(context) or CHEM.search(context):
        return None
    if sub.isdigit():
        if QUANTITY.search(context) or re.search(
            r"\w\s*=\s*\[|[A-Za-z]\d+\s*(?:sin|cos)|\w+d\(t\)", context
        ):
            return False
        return None
    if (
        base == "K"
        and sub in "pid"
        and (CONTROL.search(context) or all("K" + x in context for x in "pid"))
    ):
        return None if sub == "i" and INDEX.search(context) else False
    if sub in "ijk":
        if base + sub == "Ek" and "动能" in context:
            return False
        if (
            INDEX.search(context)
            or (joined and "=" in context)
            or re.search(r"\b[A-Za-zα-ω]i\s*=", context)
        ):
            return True
        if QUANTITY.search(context) and base in ("q", "φ", "m", "I", "L"):
            return True
    if sub.isupper() and (CONTROL.search(context) or "=" in context):
        return False
    if (
        base == "τ"
        and sub in "cd"
        and (
            CONTROL.search(context)
            or QUANTITY.search(context)
            or "τc" in context
            and "τd" in context
        )
    ):
        return False
    if (
        base.startswith("q")
        and sub in "df"
        and (
            QUANTITY.search(context)
            or CONTROL.search(context)
            or re.search(r"q[̈̇]?d\(t\)|q0|qf\s*[−-]", context)
        )
    ):
        return False
    if base + sub == "Cp" and re.search("压强|定压|压力", context):
        return True
    if base + sub == "Mx" and re.search("坐标|轴", context):
        return True
    if base + sub == "Cg" and "气体" in context:
        return False
    return None


def apply_runs(runs, styles):
    offset = 0
    for r in runs:
        text = r.text
        keys = styles[offset : offset + len(text)]
        offset += len(text)
        if not any(keys):
            continue
        for key, chunk in groupby(zip(text, keys), lambda pair: pair[1]):
            value = "".join(x for x, _ in chunk)
            child = deepcopy(r._r)
            r._r.addprevious(child)
            piece = Run(child, r._parent)
            piece.text = value.translate(TO_DIGIT) if key and key[0] == "sup" else value
            if key:
                pos, slant = key
                piece.font.name = "Times New Roman"
                piece.italic = slant
                if pos == "sub":
                    piece.font.subscript = True
                elif pos == "sup":
                    piece.font.superscript = True
                else:
                    piece.font.subscript = None
                    piece.font.superscript = None
        r._r.getparent().remove(r._r)


def math_text(p, context, report=None, location="", symbols=()):
    """With a reporter, inspect only. Return already classified script runs."""
    handled = set()
    if p.style.name.lower().startswith(("toc", "heading")):
        return handled
    for runs in plain_groups(p):
        text = "".join(r.text for r in runs)
        chars = [r for r in runs for _ in r.text]
        # A real superscript must not be mistaken for the next numeric index.
        view = "".join(
            c.translate(TO_POWER) if r.font.superscript else c
            for c, r in zip(text, chars)
        )
        styles = [None] * len(text)
        resolve(text, chars, symbols, styles, report, location, handled)
        for m in TOKEN.finditer(view):
            if any(styles[m.start() : m.end()]):
                continue
            token = m[0]
            left = view[: m.start()]
            right = view[m.end() :]
            if (
                re.search(r"(?:https?://|www\.)\S*$", left)
                or left.endswith(("/", "@"))
                or right.startswith((".com", ".cn", "@"))
            ):
                continue
            local = (
                re.split("[。；！？]", left)[-1][-55:]
                + token
                + re.split("[。；！？]", right)[0][:55]
            )
            evidence = local
            if "=" in local and not (LABEL.search(context) or CHEM.search(context)):
                evidence += " " + context
            for part in PART.finditer(token):
                base, sub = part.groups()
                start = m.start() + part.start()
                split = start + len(base)
                end = split + len(sub)
                slope = infer(base, sub, evidence, len(part[0]) < len(token))
                if slope is None:
                    if (
                        report
                        and not (CHEM.search(local) or LABEL.search(local))
                        and (sub in "ijk" or "=" in local or INDEX.search(local))
                        and not chars[split].font.subscript
                    ):
                        report(
                            "R053",
                            location,
                            part[0] + " 可能缺下标",
                            "结合定义确认是否为下标，未自动改写",
                            "待核",
                        )
                    continue
                if any(r.font.superscript for r in chars[start:end]):
                    continue
                styles[start:split] = [("base", True)] * len(base)
                styles[split:end] = [("sub", slope)] * len(sub)
                handled.update(r._r for r in chars[split:end])
                errors = []
                if not all(r.font.subscript for r in chars[split:end]):
                    errors.append("缺少下标")
                if any(bool(r.italic) != slope for r in chars[split:end]):
                    errors.append("下标正斜体不符")
                if any(not r.italic or r.font.subscript for r in chars[start:split]):
                    errors.append("基符格式不符")
                if end < len(view) and view[end] in POWER:
                    styles[end] = ("sup", False)
                    if chars[end].italic:
                        errors.append("指数应正体")
                if report and errors:
                    report(
                        "R053" if slope else "R054",
                        location,
                        part[0] + " " + "、".join(errors),
                        base
                        + " 斜体，"
                        + sub
                        + (" 斜体下标" if slope else " 正体下标"),
                    )
        if not report:
            apply_runs(runs, styles)
    return handled


def semantic_text(p, symbols=()):
    """Represent true numeric exponents the same way as the source Unicode glyphs."""
    # Compare only explicitly requested exponents in canonical superscript form.
    canonical = {}
    if symbols:
        for runs in plain_groups(p):
            text = "".join(r.text for r in runs)
            keys = [None] * len(text)
            resolve(text, [], symbols, keys, None, "", set())
            if not any(keys):
                continue
            i = 0
            for r in runs:
                for node in r._r.findall(qn("w:t")):
                    chars = node.text or ""
                    canonical[node] = "".join(
                        c.translate(TO_POWER) if k and k[0] == "sup" else c
                        for c, k in zip(chars, keys[i : i + len(chars)])
                    )
                    i += len(chars)
    parts = []
    for t in p._p.xpath(".//w:t|.//m:t"):
        value = canonical.get(t, t.text or "")
        if t.getparent().tag == qn("w:r") and Run(t.getparent(), p).font.superscript:
            value = value.translate(TO_POWER)
        parts.append(value)
    return "".join(parts)
