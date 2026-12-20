"""Run Word against temporary copies only. Avoid implicit external field updates."""

from pathlib import Path
from io import BytesIO
from zipfile import ZipFile
import re
from lxml import etree as ET
from docx import Document
from format_doc import compact, HEADER


def word_render(path, pdf, update=False):
    import win32com.client as win

    with ZipFile(path) as z:
        for f in z.namelist():
            if f.endswith(".rels"):
                for link in ET.fromstring(z.read(f)):
                    if link.get("TargetMode") == "External" and not link.get(
                        "Type", ""
                    ).endswith("/hyperlink"):
                        raise ValueError(
                            "含外部链接对象，只支持静态检查，请使用 --static"
                        )
            if f.endswith("vbaProject.bin"):
                raise ValueError("不渲染含宏的文档")
            if f.startswith("word/") and f.endswith(".xml"):
                nodes = ET.fromstring(z.read(f))
                codes = "".join(
                    nodes.xpath(
                        '//*[local-name()="instrText"]/text()|//@*[local-name()="instr"]'
                    )
                )
                if re.search(
                    r"\b(DDEAUTO|DDE|INCLUDETEXT|INCLUDEPICTURE|LINK|DATABASE)\b",
                    codes,
                    re.I,
                ):
                    raise ValueError("文档含外部域，请使用 --static")
    w = win.DispatchEx("Word.Application")
    try:
        w.DisplayAlerts = 0
        w.AutomationSecurity = 3
        d = w.Documents.Open(
            str(Path(path).resolve()),
            ConfirmConversions=False,
            ReadOnly=not update,
            AddToRecentFiles=False,
            Visible=False,
        )
        d.Repaginate()
        if update:
            for i in range(1, d.TablesOfContents.Count + 1):
                toc = d.TablesOfContents(i)
                toc.Update()
                for p in toc.Range.Paragraphs:
                    r = p.Range
                    r.Font.Name = "Times New Roman"
                    r.Font.NameFarEast = (
                        "黑体" if r.Text.strip().startswith("第") else "宋体"
                    )
                    r.Font.Size = 12
                    r.Font.Bold = False
                    r.Font.Color = 0
                for _ in range(2):
                    d.Repaginate()
                    toc.UpdatePageNumbers()
                toc.Range.Font.Color = 0
            d.Save()
        d.ExportAsFixedFormat(str(Path(pdf).resolve()), 17)
        d.Close(0)
    finally:
        w.Quit(0)


def rendered_checks(data, pdf, thesis):
    import pymupdf

    d = Document(BytesIO(data))
    problems = []
    pages = []
    black = []
    imgs = []
    lines = []
    footers = []

    def flag(i, k, where, found, want, level="待核"):
        problems.append((level, k, f"PDF 第{i + 1}页 · " + where, found, want))

    with pymupdf.open(pdf) as files:
        for i, page in enumerate(files):
            rows = []
            dark = []
            colored = []
            for block in page.get_text("dict", flags=0)["blocks"]:
                for line in block.get("lines", []):
                    t = compact("".join(a["text"] for a in line["spans"]))
                    if t:
                        rows.append((line["bbox"][1], t))
                    for a in line["spans"]:
                        if a["color"] == 0:
                            dark.append(a["text"])
                        elif a["text"].strip():
                            colored.append(a["text"])
            pages.append("".join(t for y, t in rows))
            black.append(compact("".join(dark)))
            lines.append([t for y, t in sorted(rows) if 95 < y < page.rect.height - 80])
            imgs.append(page.get_image_info())
            footers.append("".join(t for y, t in rows if y >= page.rect.height - 80))
            if not lines[-1] and not imgs[-1]:
                flag(i, "R003", "页面", "正文区未识别内容", "检查多余空页或矢量对象")
            if colored:
                flag(
                    i,
                    "R001",
                    "字色",
                    "非黑色片段 " + "".join(colored)[:40],
                    "核实文字与图例颜色",
                )
            if (
                "错误!未找到引用源" in pages[-1]
                or "Error!Referencesourcenotfound" in pages[-1]
            ):
                flag(i, "R032", "引用", "交叉引用失效", "修复书签与域", "问题")

    # Search the rendered body, excluding TOC lines with dot leaders.
    def locate(s):
        return next(
            (
                i
                for i, ls in enumerate(lines)
                if s in "".join(t for t in ls if "..." not in t)
            ),
            None,
        )

    first = None
    toc = []
    for p in d.paragraphs:
        t = compact(p.text)
        if not t:
            continue
        if p.style.name.lower().startswith("toc"):
            if "\t" in p.text:
                toc.append(tuple(map(compact, p.text.rsplit("\t", 1))))
            continue
        if p.style.name.lower().startswith("heading"):
            i = locate(t)
            if i is None:
                continue
            if p.style.name.lower() == "heading 1":
                if first is None:
                    first = i
                if lines[i] and not "".join(lines[i]).startswith(t):
                    flag(i, "R038", t, "章前还有正文", "每章独立起页")
            if "".join(lines[i]).endswith(t):
                flag(i, "R045", t, "标题在页末", "与下段同页")
        if re.match(r"图\d+-\d+", t) and len(t) < 70 and not re.search("[。；]", t):
            i = locate(t)
            if i is not None and not imgs[i]:
                flag(i, "R075", t[:24], "同页未检出位图", "核对矢量图或图题跨页")
    if first is not None:
        for i in range(first, len(pages)):
            if not re.search(r"(?<!\d)" + str(i - first + 1) + r"(?!\d)", footers[i]):
                flag(
                    i,
                    "R008",
                    "页脚",
                    footers[i] or "未提取到页码",
                    "核正文页码 " + str(i - first + 1),
                )
            elif footers[i] != f"-{i - first + 1}-":
                flag(i, "R009", "页脚", footers[i], "页码两侧各加短横线和空格")
            if thesis and HEADER not in pages[i]:
                flag(i, "R006", "页眉", "未见标准页眉", HEADER)
        for title, num in toc:
            if not num.isdigit():
                continue
            i = locate(title)
            if i is not None and i - first + 1 != int(num):
                flag(
                    i,
                    "R032",
                    title,
                    "目录页码 " + num,
                    "按正文起始页推算为 " + str(i - first + 1),
                )
    for t in d.tables:
        if not t.rows:
            continue
        names = [compact(c.text) for c in t.rows[0].cells if compact(c.text)]
        if not names:
            continue
        i = max(
            range(len(pages)), key=lambda j: sum(name in pages[j] for name in names)
        )
        if not any(s in pages[i] for s in names):
            problems.append(
                (
                    "待核",
                    "R001",
                    "表头 · " + names[0][:20],
                    "整行文字未能定位",
                    "排查表头隐藏、白字或复杂换行",
                )
            )
            continue
        missing = [s for s in names if s not in black[i]]
        if missing:
            flag(
                i,
                "R001",
                "表头",
                "未检出连续黑字 " + "、".join(missing)[:90],
                "检查白字、跨行、底纹和合并单元格",
            )
        if len(t.rows) > 1:
            end = [
                compact(c.text) for c in t.rows[-1].cells if len(compact(c.text)) > 3
            ]
            if (
                end
                and not any(s in pages[i] for s in end)
                and any(s in pg for pg in pages[i + 1 :] for s in end)
            ):
                flag(i, "R067", names[0], "表尾可能在后页", "核对续表号和重复表头")
    return problems, len(pages)
