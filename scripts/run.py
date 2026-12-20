"""CLI for one or more files. Stage artifacts before publishing to fresh paths."""

import argparse
from pathlib import Path
from tempfile import TemporaryDirectory
from docx import Document
from format_doc import signature, transform, black_copy
from render import word_render, rendered_checks
from check import check
from symbols import load_symbols


def fresh(path):
    candidate = path
    i = 1
    while candidate.exists() or candidate.is_symlink():
        i += 1
        candidate = path.with_name(f"{path.stem}_{i}{path.suffix}")
    return candidate


def run(src, args):
    src = src.resolve()
    if src.suffix.lower() != ".docx" or src.name.startswith("~$"):
        raise ValueError("请输入 DOCX 正文文件")
    symbols = load_symbols(args.symbols) if getattr(args, "symbols", None) else ()
    original = src.read_bytes()
    dest = args.out or src.parent
    formatting = args.mode == "format"
    with TemporaryDirectory(prefix="hit-word-") as tmp:
        copy = Path(tmp) / src.name
        pdf = copy.with_suffix(".pdf")
        data = original
        if formatting:
            data = transform(
                original, args.thesis, args.header, not args.no_toc, symbols
            )
            if signature(data, symbols) != signature(original, symbols):
                raise ValueError("初排前后内容不一致，停止输出")
        copy.write_bytes(data)
        pages = None
        extra = []
        if not args.static:
            word_render(copy, pdf, formatting)
            if formatting:
                data = black_copy(Document(copy))
                copy.write_bytes(data)
            extra, pages = rendered_checks(data, pdf, args.thesis)
        if formatting:
            if signature(original, symbols) != signature(data, symbols):
                raise ValueError("Word 更新后正文、单元格或对象数量有差异，停止输出")

        if src.read_bytes() != original:
            raise RuntimeError("运行中源文件发生变化，未发布结果")
        if not formatting:
            report = fresh(dest / (src.stem + "_排版检查.html"))
            check(src, report, args.thesis, extra, pages, symbols=symbols)
            return report
        reports = Path(tmp) / "排版检查报告.html"
        check(copy, reports, args.thesis, extra, pages, True, symbols)
        folder = fresh(
            dest / src.stem
            if args.out
            else dest / "排版结果" / src.stem
            if len(args.files) > 1
            else dest / "排版结果"
        )
        folder.mkdir(parents=True, exist_ok=False)
        for f in [copy, pdf, reports]:
            if f.exists():
                with (folder / f.name).open("xb") as out:
                    out.write(f.read_bytes())
        return folder


if __name__ == "__main__":
    ap = argparse.ArgumentParser()
    ap.add_argument("mode", choices=["format", "check"])
    ap.add_argument("files", nargs="+", type=Path)
    ap.add_argument("--out", type=Path, help="输出父目录")
    ap.add_argument("--thesis", action="store_true")
    ap.add_argument("--static", action="store_true", help="跳过 Word 渲染和目录刷新")
    ap.add_argument("--header", help="简单文本页眉")
    ap.add_argument("--no-toc", action="store_true", help="不新增目录")
    ap.add_argument("--symbols", type=Path, help="本篇文档的上下文符号定义 JSON")
    args = ap.parse_args()
    if args.symbols and len(args.files) != 1:
        ap.error("上下文符号表仅用于单份文档")
    failed = False
    for f in args.files:
        try:
            print("输出", run(f, args))
        except Exception as err:
            print("失败", f, repr(err))
            failed = True
    raise SystemExit(int(failed))
