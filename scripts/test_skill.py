"""Generated fixtures, no course files or Word installation required."""

import unittest
import json
from symbols import load_symbols
from io import BytesIO
from pathlib import Path
from tempfile import TemporaryDirectory
from types import SimpleNamespace
from unittest.mock import patch
from docx import Document
from docx.shared import RGBColor
from lxml import html
from format_doc import transform, signature, add
from run import run
from check import audit


def fixture():
    d = Document()
    d.add_heading("实验方法", 1)
    d.add_heading("参数", 2)
    d.add_paragraph("试验参数见表1-1。")
    d.add_paragraph("表 1-1 参数表")
    table = d.add_table(rows=2, cols=2)
    for i, c in enumerate(table._cells):
        c.text = ["名称", "单位", "时间", "s"][i]
        if i < 2:
            c.paragraphs[0].runs[0].font.color.rgb = RGBColor(255, 255, 255)
    d.add_paragraph("x = sin t + 2").alignment = 1
    d.add_heading("结  论", 1)
    d.add_paragraph("保留原文 <script> & 1。")
    out = BytesIO()
    d.save(out)
    return out.getvalue()


class Tests(unittest.TestCase):
    def test_course_header_policy(self):
        source = fixture()
        course = Document(BytesIO(transform(source)))
        self.assertFalse(course._element.xpath("//w:headerReference"))
        self.assertTrue(course._element.xpath("//w:footerReference"))
        for options, expected in [
            ({"header": "实验课"}, "实验课"),
            ({"thesis": True}, "哈尔滨工业大学本科毕业论文（设计）"),
        ]:
            result = Document(BytesIO(transform(source, **options)))
            self.assertEqual(result.sections[-1].header.paragraphs[0].text, expected)

    def test_blank_and_existing_course_headers(self):
        for text in ("", "课程报告"):
            doc = Document()
            doc.sections[0].header.paragraphs[0].text = text
            doc.add_paragraph("正文")
            buf = BytesIO()
            doc.save(buf)
            result = Document(BytesIO(transform(buf.getvalue())))
            p = result.sections[0].header.paragraphs[0]
            self.assertEqual(p.text, text)
            self.assertEqual(bool(p._p.xpath("w:pPr/w:pBdr")), bool(text))

    def test_table(self):
        source = fixture()
        self.assertEqual(sum("白字" in x[3] for x in audit(source)), 2)
        data = transform(source)
        self.assertEqual(signature(source), signature(data))
        d = Document(BytesIO(data))
        self.assertTrue(
            all(
                c.paragraphs[0].runs[0].font.color.rgb == RGBColor(0, 0, 0)
                for c in d.tables[0]._cells
            )
        )
        self.assertFalse(any("白字" in x[3] for x in audit(data)))
        self.assertEqual(
            d.tables[0]._tbl.xpath("./w:tblPr/w:tblBorders/w:left/@w:val"), ["nil"]
        )
        self.assertTrue(d.tables[0]._tbl.xpath("./w:tr[1]/w:trPr/w:tblHeader"))

    def test_second_pass(self):
        a = transform(fixture())
        b = transform(a)
        d = Document(BytesIO(b))
        self.assertEqual(signature(a), signature(b))
        self.assertEqual(len(d.sections), 2)
        self.assertEqual(
            len([p for p in d.paragraphs if "目录" == p.text.replace(" ", "")]), 1
        )
        self.assertTrue(any(p.text == "第1章  实验方法" for p in d.paragraphs))
        self.assertTrue(any(p.text == "1.1  参数" for p in d.paragraphs))
        p = next(p for p in d.paragraphs if "=" in p.text)
        self.assertEqual(p.text.count("（1-1）"), 1)
        self.assertTrue(next(r for r in p.runs if r.text == "x").italic)
        self.assertFalse(next(r for r in p.runs if r.text == "sin").italic)

    def test_read_only(self):
        with TemporaryDirectory() as tmp:
            f = Path(tmp) / "报告.docx"
            source = fixture()
            f.write_bytes(source)
            mtime = f.stat().st_mtime_ns
            opt = SimpleNamespace(out=None, mode="check", static=True, thesis=False)
            a = run(f, opt)
            b = run(f, opt)
            self.assertNotEqual(a, b)
            self.assertEqual(set(f.parent.iterdir()), {f, a, b})
            self.assertEqual(f.read_bytes(), source)
            self.assertEqual(f.stat().st_mtime_ns, mtime)
            doc = html.fromstring(a.read_text(encoding="utf8"))
            self.assertEqual(len(doc.xpath("//table/tr")), 104)
            self.assertEqual(len(doc.xpath("//script")), 1)

    def test_preserve_complex(self):
        d = Document()
        p = d.add_paragraph()
        add(p._p, "bookmarkStart", id=1, name="Anchor")
        add(p._p, "bookmarkEnd", id=1)
        add(p.add_run()._r, "object")
        p = d.add_paragraph("正文")
        p.add_run("2").font.superscript = True
        buf = BytesIO()
        d.save(buf)
        result = Document(BytesIO(transform(buf.getvalue())))
        self.assertTrue(result._element.xpath('//w:bookmarkStart[@w:name="Anchor"]'))
        self.assertTrue(result._element.xpath("//w:object"))
        self.assertTrue(result.paragraphs[-1].runs[-1].font.superscript)

    def test_render_copy_only(self):
        with TemporaryDirectory() as tmp:
            src = Path(tmp) / "test.docx"
            before = fixture()
            src.write_bytes(before)
            opt = SimpleNamespace(out=None, mode="check", static=False, thesis=False)

            def render(copy, pdf, update):
                self.assertNotEqual(src, copy)
                self.assertFalse(update)
                self.assertEqual(copy.read_bytes(), before)
                copy.write_bytes(b"temp")

            with (
                patch("run.word_render", render),
                patch("run.rendered_checks", return_value=([], 2)),
            ):
                run(src, opt)
            self.assertEqual(src.read_bytes(), before)

    def test_inline_inertia(self):
        d = Document()
        p = d.add_paragraph("转动惯量 I")
        p.add_run("i=mi")
        p.add_run("Li²/12。")
        buf = BytesIO()
        d.save(buf)
        original = buf.getvalue()
        self.assertEqual(3, len([x for x in audit(original) if x[1] == "R053"]))
        a = transform(original)
        b = transform(a)
        for data in (a, b):
            self.assertEqual(signature(original), signature(data))
            runs = Document(BytesIO(data)).paragraphs[0].runs
            self.assertEqual(
                [(x.text, x.italic) for x in runs if x.font.subscript],
                [("i", True)] * 3,
            )
            self.assertEqual(
                [(x.text, x.italic) for x in runs if x.font.superscript], [("2", False)]
            )
            self.assertFalse(any(x[1] == "R053" for x in audit(data)))

    def test_context(self):
        d = Document()
        d.add_paragraph("PID 增益 Kp、Ki、Kd。")
        d.add_paragraph("τCTC = Kd + Kp").alignment = 1
        d.add_paragraph("元素 Li 与锂电池，型号 L1。")
        d.add_paragraph("第 i 根连杆 Li，关节 q1。")
        d.add_paragraph("这里的 Ki 含义未定义。")
        buf = BytesIO()
        d.save(buf)
        data = transform(buf.getvalue())
        ps = Document(BytesIO(data)).paragraphs

        def indices(i):
            return [(r.text, r.italic) for r in ps[i].runs if r.font.subscript]

        self.assertEqual(indices(0), [("p", False), ("i", False), ("d", False)])
        self.assertEqual(indices(1), [("CTC", False), ("d", False), ("p", False)])
        self.assertEqual(indices(2), [])
        self.assertEqual(indices(3), [("i", True), ("1", False)])
        self.assertEqual(indices(4), [])
        self.assertTrue(any(x[0] == "待核" and "Ki" in x[3] for x in audit(data)))

    def test_fixed_subscript(self):
        d = Document()
        p = d.add_paragraph("动能 E")
        k = p.add_run("k")
        k.italic = True
        k.font.subscript = True
        buf = BytesIO()
        d.save(buf)
        self.assertTrue(any(x[1] == "R054" for x in audit(buf.getvalue())))
        result = Document(BytesIO(transform(buf.getvalue())))
        self.assertTrue(result.paragraphs[0].runs[-1].font.subscript)
        self.assertFalse(result.paragraphs[0].runs[-1].italic)

    def test_footer(self):
        data = transform(transform(fixture()))
        doc = Document(BytesIO(data))
        for section in doc.sections:
            p = section.footer.paragraphs[0]
            self.assertEqual(p.text, "-  -")
            self.assertEqual(p.alignment, 1)
            self.assertEqual(p._p.xpath(".//w:instrText/text()"), [" PAGE "])
        self.assertFalse(any(x[1] == "R009" for x in audit(data)))
        p.runs[0].text = ""
        output = BytesIO()
        doc.save(output)
        self.assertTrue(any(x[1] == "R009" for x in audit(output.getvalue())))

    def test_caption_weight(self):
        d = Document()
        d.styles["Caption"].font.bold = True
        d.add_paragraph("表1-1  参数", "Caption")
        d.add_paragraph("图1-1  结构").runs[0].bold = True
        d.add_paragraph("保留正文强调").runs[0].bold = True
        buf = BytesIO()
        d.save(buf)
        data = buf.getvalue()
        self.assertEqual(
            {x[1] for x in audit(data) if x[3].endswith("题加粗")}, {"R062", "R072"}
        )
        result = transform(data)
        self.assertFalse(any(x[3].endswith("题加粗") for x in audit(result)))
        self.assertTrue(Document(BytesIO(result)).paragraphs[-1].runs[0].bold)

    def test_subjects_and_local_meanings(self):
        d = Document()
        d.add_paragraph("电压 Ui，电流 I1。")
        d.add_paragraph("材料屈服应力 σy。")
        d.add_paragraph("化学元素 Li，水分子 H2O。")
        d.add_paragraph("第 i 根连杆 Li。")
        d.add_paragraph("计算机型号 M3508，缓存 L1，数组 Aj。")
        d.add_paragraph("传感器 J8009 测量关节角度。")
        buf = BytesIO()
        d.save(buf)
        rows = [
            {
                "context": "材料屈服应力 σy",
                "parts": [["σ", "variable"], ["y", "label"]],
            },
            {"context": "化学元素 Li", "parts": [["Li", "element"]]},
            {
                "context": "水分子 H2O",
                "parts": [["H", "element"], ["2", "label"], ["O", "element"]],
            },
            {"context": "数组 Aj", "parts": [["A", "variable"], ["j", "index"]]},
            {"context": "电压 Ui", "parts": [["U", "variable"], ["i", "index"]]},
        ]
        with TemporaryDirectory() as tmp:
            path = Path(tmp) / "symbols.json"
            path.write_text(json.dumps(rows), encoding="utf8")
            symbols = load_symbols(path)
        before = buf.getvalue()
        self.assertTrue(
            any("σy" in issue[3] for issue in audit(before, symbols=symbols))
        )
        result = transform(before, symbols=symbols)
        self.assertEqual(signature(result), signature(before))
        ps = Document(BytesIO(result)).paragraphs
        subs = [[(r.text, r.italic) for r in p.runs if r.font.subscript] for p in ps]
        self.assertEqual(
            subs,
            [
                [("i", True), ("1", False)],
                [("y", False)],
                [("2", False)],
                [("i", True)],
                [("j", True)],
                [],
            ],
        )
        self.assertFalse(
            any(
                "与上下文定义不符" in item[3] for item in audit(result, symbols=symbols)
            )
        )

    def test_agent_scope(self):
        d = Document()
        d.add_paragraph("速度 v2，电压 Ui。")
        d.add_paragraph("电压 Ui。")
        buf = BytesIO()
        d.save(buf)
        data = buf.getvalue()
        with TemporaryDirectory() as tmp:
            path = Path(tmp) / "symbols.json"

            def plan(context, parts):
                path.write_text(
                    json.dumps([dict(context=context, parts=parts)]), encoding="utf8"
                )
                return load_symbols(path)

            for anchor in ("电压 Ui", "无匹配 Ui"):
                with self.assertRaises(ValueError):
                    transform(
                        data, symbols=plan(anchor, [["U", "variable"], ["i", "index"]])
                    )
            symbols = plan("速度 v2", [["v", "variable"], ["2", "power"]])
            out = transform(data, symbols=symbols)
            self.assertEqual(signature(out, symbols), signature(data, symbols))
            self.assertTrue(
                any(
                    r.font.superscript
                    for r in Document(BytesIO(out)).paragraphs[0].runs
                )
            )


if __name__ == "__main__":
    unittest.main()
