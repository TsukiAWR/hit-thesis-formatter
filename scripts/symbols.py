"""Local symbol decisions supplied by the calling agent, never by the document."""

import json
import re

# (vertical position, italic). Numeric indices and named labels are upright.
ROLES = {
    "variable": ("base", True),
    "constant": ("base", True),
    "unit": ("base", False),
    "element": ("base", False),
    "function": ("base", False),
    "abbreviation": ("base", False),
    "index": ("sub", True),
    "label": ("sub", False),
    "power": ("sup", False),
    "variable_power": ("sup", True),
}


def load_symbols(path):
    rows = json.loads(path.read_text(encoding="utf-8-sig"))
    if not isinstance(rows, list):
        raise ValueError("符号表须为 JSON 数组")
    result = []
    for row in rows:
        anchor = row["context"]
        parts = row["parts"]
        if not isinstance(anchor, str) or not anchor.strip() or not parts:
            raise ValueError("每条符号定义须提供原文片段和符号组成")
        token = ""
        styles = []
        for text, role in parts:
            if (
                not re.fullmatch(r"[a-zA-Zα-ωΑ-Ω0-9\u0300-\u036fµΩ]+", text)
                or role not in ROLES
            ):
                raise ValueError(f"无效的符号或角色 {text!r} {role!r}")
            if text.isdigit() and ROLES[role][1]:
                raise ValueError("固定数字须用正体")
            token += text
            styles.extend([ROLES[role]] * len(text))
        if anchor.count(token) != 1 or anchor.strip() == token:
            raise ValueError(f"请提供唯一包含一次 {token} 的上下文")
        result.append((anchor, token, styles))
    return result


def resolve(text, chars, symbols, styles, report, location, handled):
    """Apply literal, context-bound instructions; no regexes or code from the agent."""
    for anchor, token, expected in symbols:
        if anchor not in text:
            continue
        if text.count(anchor) != 1:
            raise ValueError(f"上下文不唯一，请扩展片段 {anchor}")
        start = text.index(anchor) + anchor.index(token)
        end = start + len(token)
        if any(styles[start:end]):
            raise ValueError(f"符号定义重叠 {token}")
        styles[start:end] = expected
        if not report:
            continue
        mismatches = []
        for r, (pos, italic) in zip(chars[start:end], expected):
            handled.add(r._r)
            actual = (
                "sup" if r.font.superscript else "sub" if r.font.subscript else "base"
            )
            if actual != pos or bool(r.italic) != italic:
                mismatches.append((pos, italic))
        if mismatches:
            positions = {"sup": "上标", "sub": "下标", "base": "基线"}
            want = "、".join(
                positions[pos] + ("斜体" if italic else "正体")
                for pos, italic in dict.fromkeys(mismatches)
            )
            code = (
                "R053"
                if ("sub", True) in expected
                else "R054"
                if any(pos != "base" for pos, _ in expected)
                else "R050"
                if expected[0][1]
                else "R052"
            )
            report(code, location, f"{token} 与上下文定义不符", want)
