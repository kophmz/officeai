# -*- coding: utf-8 -*-
"""Word 页眉分节 COM 探测 · 第二轮（补第一轮没验成的单位 / 域占位 / 节级独立性）。

第一轮 `CentimetersToPoints(3)` 报 0x80004005，导致页边距整组没验成。
这轮改用**磅值直接设**，并把 `{PAGE}` 占位替换、节级 vs 文档级 PageSetup 定死。
"""
from __future__ import annotations

import sys
import pythoncom
import win32com.client as win32

sys.stdout.reconfigure(encoding="utf-8")

app = None
PRIMARY = 1
FIRST = 2
EVEN = 3
WD_PAGE = 33
WD_NUMPAGES = 26
BREAK_NEXT = 2
BREAK_CONTINUOUS = 3
COLLAPSE_START = 1
COLLAPSE_END = 0

CM = 72.0 / 2.54  # 1 厘米 = 28.3464567 磅


def show(label, fn):
    try:
        print("  %-48s %s" % (label, fn()))
    except Exception as exc:
        print("  %-48s !! %s" % (label, str(exc)[:230]))


def newdoc():
    doc = app.Documents.Add()
    doc.Content.Text = "第一段\r第二段\r第三段"
    return doc


def margins(doc):
    return tuple(round(float(doc.Sections(i).PageSetup.LeftMargin), 2) for i in (1, int(doc.Sections.Count)))


def close(doc):
    try:
        doc.Close(0)
    except Exception as exc:
        print("  close failed:", str(exc)[:120])


def main():
    global app
    pythoncom.CoInitialize()
    try:
        app = win32.DispatchEx("Word.Application")
        app.Visible = False
        app.DisplayAlerts = 0

        print("[A] CentimetersToPoints 为何报错")
        show("int 3", lambda: round(float(app.CentimetersToPoints(3)), 2))
        show("float 3.0", lambda: round(float(app.CentimetersToPoints(3.0)), 2))
        doc = newdoc()
        show("doc.Application.CentimetersToPoints(3.0)", lambda: round(float(doc.Application.CentimetersToPoints(3.0)), 2))
        show("手工换算 3*72/2.54", lambda: round(3 * CM, 2))
        close(doc)

        print("[B] 页边距：磅值直设 / 节级独立 / 文档级作用范围")
        doc = newdoc()
        show("s1.PageSetup.LeftMargin=85.04", lambda: (
            setattr(doc.Sections(1).PageSetup, "LeftMargin", 85.04),
            round(float(doc.Sections(1).PageSetup.LeftMargin), 2))[1])
        show("TopMargin=56.69 / RightMargin=113.39", lambda: (
            setattr(doc.Sections(1).PageSetup, "TopMargin", 56.69),
            setattr(doc.Sections(1).PageSetup, "RightMargin", 113.39),
            (round(float(doc.Sections(1).PageSetup.TopMargin), 2),
             round(float(doc.Sections(1).PageSetup.RightMargin), 2)))[2])
        close(doc)

        doc = newdoc()
        end = int(doc.Content.End)
        doc.Range(end - 1, end - 1).InsertBreak(BREAK_NEXT)
        show("两节初始 L", lambda: margins(doc))
        show("只改 s2.PageSetup.LeftMargin=113.39", lambda: (
            setattr(doc.Sections(2).PageSetup, "LeftMargin", 113.39), margins(doc))[1])
        show("doc.PageSetup.LeftMargin 读回", lambda: round(float(doc.PageSetup.LeftMargin), 2))
        close(doc)

        doc = newdoc()
        end = int(doc.Content.End)
        doc.Range(end - 1, end - 1).InsertBreak(BREAK_NEXT)
        show("doc.PageSetup.LeftMargin=141.73 之前", lambda: margins(doc))
        show("doc.PageSetup.LeftMargin=141.73 之后", lambda: (
            setattr(doc.PageSetup, "LeftMargin", 141.73), margins(doc))[1])
        close(doc)

        print("[C] {PAGE} / {NUMPAGES} 占位用 Find 逐个换成真域")
        doc = newdoc()
        h = doc.Sections(1).Headers(PRIMARY)
        h.Range.Text = "第 {PAGE} 页 / 共 {NUMPAGES} 页"

        def replace(token, field_type):
            rng = h.Range
            find = rng.Find
            find.ClearFormatting()
            find.Text = token
            find.Forward = True
            find.Wrap = 0
            if not find.Execute():
                return "not found"
            fld = doc.Fields.Add(rng, field_type)
            return repr(str(fld.Code.Text))

        show("写纯文本", lambda: repr(str(h.Range.Text)))
        show("替换 {PAGE}", lambda: replace("{PAGE}", WD_PAGE))
        show("替换 {NUMPAGES}", lambda: replace("{NUMPAGES}", WD_NUMPAGES))
        show("页眉最终文本", lambda: repr(str(h.Range.Text)))
        show("Fields.Count", lambda: h.Range.Fields.Count)
        show("域代码 / 结果", lambda: [
            (repr(str(h.Range.Fields(i).Code.Text)), repr(str(h.Range.Fields(i).Result.Text)))
            for i in (1, 2)])
        show("正文段数没变", lambda: doc.Paragraphs.Count)
        close(doc)

        print("[D] 页脚同样形状 / 首页 / 偶数页页眉")
        doc = newdoc()
        doc.PageSetup.OddAndEvenPagesHeaderFooter = True
        doc.PageSetup.DifferentFirstPageHeaderFooter = True
        show("开关读回", lambda: (
            bool(doc.PageSetup.OddAndEvenPagesHeaderFooter),
            bool(doc.PageSetup.DifferentFirstPageHeaderFooter)))
        show("首页/偶数页页眉可写", lambda: (
            setattr(doc.Sections(1).Headers(FIRST).Range, "Text", "封面"),
            setattr(doc.Sections(1).Headers(EVEN).Range, "Text", "偶数页"),
            (repr(str(doc.Sections(1).Headers(FIRST).Range.Text)),
             repr(str(doc.Sections(1).Headers(EVEN).Range.Text)),
             repr(str(doc.Sections(1).Headers(PRIMARY).Range.Text))))[2])
        show("页脚写文本", lambda: (
            setattr(doc.Sections(1).Footers(PRIMARY).Range, "Text", "页脚"),
            repr(str(doc.Sections(1).Footers(PRIMARY).Range.Text)))[1])
        close(doc)

        print("[E] 分节符插到指定段落之前（at=2）")
        doc = newdoc()
        show("插之前", lambda: (
            doc.Sections.Count, doc.Paragraphs.Count,
            [repr(str(doc.Paragraphs(i).Range.Text)) for i in range(1, int(doc.Paragraphs.Count) + 1)]))
        rng = doc.Paragraphs(2).Range
        rng.Collapse(COLLAPSE_START)
        show("Collapse(1).InsertBreak(2)", lambda: (
            rng.InsertBreak(BREAK_NEXT),
            doc.Sections.Count, doc.Paragraphs.Count,
            [repr(str(doc.Paragraphs(i).Range.Text)) for i in range(1, int(doc.Paragraphs.Count) + 1)])[1:])
        close(doc)

        print("[F] 连续分节符 + 文末插之后各节页眉 LinkToPrevious")
        doc = newdoc()
        end = int(doc.Content.End)
        doc.Range(end - 1, end - 1).InsertBreak(BREAK_CONTINUOUS)
        show("continuous 后节数 / 页眉链", lambda: (
            doc.Sections.Count, doc.Sections(2).Headers(PRIMARY).LinkToPrevious,
            doc.Sections(2).Footers(PRIMARY).LinkToPrevious))
        show("s2 断开链接后 s1 不变", lambda: (
            setattr(doc.Sections(1).Headers(PRIMARY).Range, "Text", "抬头一"),
            setattr(doc.Sections(2).Headers(PRIMARY), "LinkToPrevious", False),
            setattr(doc.Sections(2).Headers(PRIMARY).Range, "Text", "抬头二"),
            repr(str(doc.Sections(1).Headers(PRIMARY).Range.Text)),
            repr(str(doc.Sections(2).Headers(PRIMARY).Range.Text)))[3:])
        close(doc)

    finally:
        if app is not None:
            try:
                app.Quit(0)
            except Exception as exc:
                print("  quit failed:", str(exc)[:120])
        pythoncom.CoUninitialize()


if __name__ == "__main__":
    main()
