# -*- coding: utf-8 -*-
"""Word 页眉/页脚/页面设置/分节的独立 COM 探测（ADR-040 的证据，只读 + 临时文档）。

不碰任何用户文档：每个场景开一个**新文档**，跑完 Quit。
要验的「凭印象会写错」：
  * 页眉是不是独立 story（写它会不会动 doc.Paragraphs 的索引）；
  * `{PAGE}` 占位能不能落成真的 PAGE 域，Fields.Add 在 HeaderFooter.Range 上怎么调；
  * 分节符的 InsertBreak 类型值、插完 Sections.Count / Paragraphs.Count 怎么变；
  * 新节页眉默认 LinkToPrevious 是不是 True（不先断开就会把第 1 节一起改了）；
  * Sections(i).PageSetup 与 doc.PageSetup 的区别（后者是不是会作用到所有节）。
"""
from __future__ import annotations

import sys
import pythoncom
import win32com.client as win32

sys.stdout.reconfigure(encoding="utf-8")

app = None

wdHeaderFooterPrimary = 1
wdHeaderFooterFirstPage = 2
wdHeaderFooterEvenPages = 3
wdFieldPage = 33
wdFieldNumPages = 26
wdSectionBreakNextPage = 2
wdSectionBreakContinuous = 3
wdCollapseEnd = 0


def show(label, fn):
    try:
        value = fn()
        print("  %-46s %s" % (label, value))
    except Exception as exc:
        print("  %-46s !! %s" % (label, str(exc)[:230]))


def repr_text(s):
    return repr(str(s))


def newdoc(text="第一段\r第二段\r第三段"):
    doc = app.Documents.Add()
    doc.Content.Text = text
    return doc


def section_info(doc):
    ps = doc.Sections(1).PageSetup
    return "sections=%s paragraphs=%s L=%s T=%s orient=%s paper=%s" % (
        doc.Sections.Count, doc.Paragraphs.Count,
        round(float(ps.LeftMargin), 1), round(float(ps.TopMargin), 1),
        ps.Orientation, ps.PaperSize)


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

        print("[1] 初始节 / 页眉 / 页面设置 / 段落数")
        doc = newdoc()
        h = doc.Sections(1).Headers(wdHeaderFooterPrimary)
        f = doc.Sections(1).Footers(wdHeaderFooterPrimary)
        show("初始", lambda: section_info(doc))
        show("页眉 Range.Text", lambda: repr_text(h.Range.Text))
        show("页脚 Range.Text", lambda: repr_text(f.Range.Text))
        show("页眉 Exists / LinkToPrevious", lambda: (h.Exists, h.LinkToPrevious))
        show("页眉 Fields.Count", lambda: h.Range.Fields.Count)
        show("CentimetersToPoints(3)", lambda: round(float(app.CentimetersToPoints(3)), 2))
        show("DifferentFirstPage / OddAndEven", lambda: (
            doc.PageSetup.DifferentFirstPageHeaderFooter, doc.PageSetup.OddAndEvenPagesHeaderFooter))
        show("Headers(2)/Headers(3) Exists", lambda: (
            doc.Sections(1).Headers(wdHeaderFooterFirstPage).Exists,
            doc.Sections(1).Headers(wdHeaderFooterEvenPages).Exists))
        close(doc)

        print("[2] 写页眉文本：会不会动正文段落？")
        doc = newdoc()
        before = (doc.Paragraphs.Count, doc.Paragraphs(2).Range.Text)
        show("写之前", lambda: (before[0], repr_text(before[1])))
        show("h.Range.Text = '公司抬头'", lambda: (
            setattr(h := doc.Sections(1).Headers(wdHeaderFooterPrimary).Range, "Text", "公司抬头"),
            repr_text(doc.Sections(1).Headers(wdHeaderFooterPrimary).Range.Text))[1])
        show("正文段数 / 第 2 段", lambda: (doc.Paragraphs.Count, repr_text(doc.Paragraphs(2).Range.Text)))
        show("HeaderFooter.LinkToAfter", lambda: doc.Sections(1).Headers(wdHeaderFooterPrimary).LinkToPrevious)
        close(doc)

        print("[3] {PAGE} 占位落成真域的几种写法")
        doc = newdoc()
        hh = doc.Sections(1).Headers(wdHeaderFooterPrimary)
        # 3a: 直接在 header.Range 上 Fields.Add
        show("3a Range.Fields.Add(range, 33)", lambda: (
            hh.Range.Fields.Add(hh.Range, wdFieldPage).Code.Text,
            repr_text(hh.Range.Text), hh.Range.Fields.Count))
        show("3a 域结果", lambda: repr_text(doc.Sections(1).Headers(wdHeaderFooterPrimary).Range.Fields(1).Result.Text))
        close(doc)

        doc = newdoc()
        hh = doc.Sections(1).Headers(wdHeaderFooterPrimary)
        # 3b: 先写前缀，collapse 到末尾，再 Fields.Add，再续后缀
        def build():
            rng = hh.Range
            rng.Text = "第 "
            rng.Collapse(wdCollapseEnd)
            fld = doc.Fields.Add(rng, wdFieldPage)
            return (repr_text(fld.Code.Text), repr_text(hh.Range.Text), hh.Range.Fields.Count)
        show("3b 前缀 + Fields.Add(33) + 后缀", lambda: build())
        show("3b InsertAfter(' 页')", lambda: (
            hh.Range.InsertAfter(" 页"), repr_text(hh.Range.Text))[1])
        show("3b 域结果 / 域代码", lambda: (
            repr_text(hh.Range.Fields(1).Code.Text),
            repr_text(hh.Range.Fields(1).Result.Text)))
        close(doc)

        doc = newdoc()
        hh = doc.Sections(1).Headers(wdHeaderFooterPrimary)
        # 3c: NUMPAGES 域，验第二个占位
        show("3c Fields.Add(range, 26)", lambda: (
            hh.Range.Fields.Add(hh.Range, wdFieldNumPages).Code.Text,
            repr_text(hh.Range.Text))[1])
        close(doc)

        print("[4] 页面设置：节级 vs 文档级")
        doc = newdoc()
        s1 = doc.Sections(1)
        show("节级 LeftMargin 设 3cm", lambda: (
            setattr(s1.PageSetup, "LeftMargin", app.CentimetersToPoints(3)),
            round(float(s1.PageSetup.LeftMargin), 1))[1])
        show("doc.PageSetup.LeftMargin 读回", lambda: round(float(doc.PageSetup.LeftMargin), 1))
        show("Orientation=1 / PaperSize=7", lambda: (
            setattr(s1.PageSetup, "Orientation", 1), setattr(s1.PageSetup, "PaperSize", 7),
            (s1.PageSetup.Orientation, s1.PageSetup.PaperSize))[2])
        show("DifferentFirstPage=True", lambda: (
            setattr(doc.PageSetup, "DifferentFirstPageHeaderFooter", True),
            (doc.PageSetup.DifferentFirstPageHeaderFooter,
             doc.Sections(1).Headers(wdHeaderFooterFirstPage).Exists))[1])
        close(doc)

        print("[5] 插分节符：Sections.Count / Paragraphs.Count / 新节默认行为")
        doc = newdoc()
        show("插之前", lambda: section_info(doc))
        end = int(doc.Content.End)
        show("Range(End-1).InsertBreak(2)", lambda: (
            doc.Range(end - 1, end - 1).InsertBreak(wdSectionBreakNextPage),
            section_info(doc))[1])
        show("第 1 / 2 节 LeftMargin", lambda: (
            round(float(doc.Sections(1).PageSetup.LeftMargin), 1),
            round(float(doc.Sections(2).PageSetup.LeftMargin), 1)))
        show("第 2 节页眉 LinkToPrevious", lambda: doc.Sections(2).Headers(wdHeaderFooterPrimary).LinkToPrevious)
        show("第 2 节页眉 Range.Text", lambda: repr_text(doc.Sections(2).Headers(wdHeaderFooterPrimary).Range.Text))
        show("doc.Paragraphs 末几段", lambda: [
            repr_text(doc.Paragraphs(i).Range.Text) for i in range(int(doc.Paragraphs.Count) - 2, int(doc.Paragraphs.Count) + 1)])
        close(doc)

        print("[6] 分节后：改第 2 节会不会连带第 1 节")
        doc = newdoc()
        end = int(doc.Content.End)
        doc.Range(end - 1, end - 1).InsertBreak(wdSectionBreakNextPage)
        h1 = doc.Sections(1).Headers(wdHeaderFooterPrimary)
        h2 = doc.Sections(2).Headers(wdHeaderFooterPrimary)
        h1.Range.Text = "第 1 节抬头"
        show("初始 h1 / h2", lambda: (repr_text(h1.Range.Text), repr_text(h2.Range.Text)))
        show("h2.LinkToPrevious（默认）", lambda: h2.LinkToPrevious)
        show("不先断开，直接写 h2", lambda: (
            setattr(h2.Range, "Text", "第 2 节抬头"),
            repr_text(doc.Sections(1).Headers(wdHeaderFooterPrimary).Range.Text),
            repr_text(doc.Sections(2).Headers(wdHeaderFooterPrimary).Range.Text)))
        close(doc)

        doc = newdoc()
        end = int(doc.Content.End)
        doc.Range(end - 1, end - 1).InsertBreak(wdSectionBreakNextPage)
        h1 = doc.Sections(1).Headers(wdHeaderFooterPrimary)
        h2 = doc.Sections(2).Headers(wdHeaderFooterPrimary)
        h1.Range.Text = "第 1 节抬头"
        show("先 h2.LinkToPrevious=False", lambda: (
            setattr(h2, "LinkToPrevious", False), h2.LinkToPrevious)[1])
        show("再写 h2 后 h1 / h2", lambda: (
            setattr(h2.Range, "Text", "第 2 节抬头"),
            repr_text(doc.Sections(1).Headers(wdHeaderFooterPrimary).Range.Text),
            repr_text(doc.Sections(2).Headers(wdHeaderFooterPrimary).Range.Text)))
        show("节级页边距独立：只改第 2 节", lambda: (
            setattr(doc.Sections(2).PageSetup, "LeftMargin", app.CentimetersToPoints(4)),
            round(float(doc.Sections(1).PageSetup.LeftMargin), 1),
            round(float(doc.Sections(2).PageSetup.LeftMargin), 1)))
        show("doc.PageSetup.LeftMargin（改一节的文档级读回）", lambda: round(float(doc.PageSetup.LeftMargin), 1))
        close(doc)

        print("[7] doc.PageSetup 改值是否作用到所有节")
        doc = newdoc()
        end = int(doc.Content.End)
        doc.Range(end - 1, end - 1).InsertBreak(wdSectionBreakNextPage)
        show("改之前 s1 / s2", lambda: (
            round(float(doc.Sections(1).PageSetup.LeftMargin), 1),
            round(float(doc.Sections(2).PageSetup.LeftMargin), 1)))
        show("doc.PageSetup.LeftMargin=5cm", lambda: (
            setattr(doc.PageSetup, "LeftMargin", app.CentimetersToPoints(5)),
            round(float(doc.Sections(1).PageSetup.LeftMargin), 1),
            round(float(doc.Sections(2).PageSetup.LeftMargin), 1)))
        close(doc)

        print("[8] 连续分节符（3）/ Sections.Add()")
        doc = newdoc()
        end = int(doc.Content.End)
        show("InsertBreak(3)", lambda: (
            doc.Range(end - 1, end - 1).InsertBreak(wdSectionBreakContinuous),
            section_info(doc))[1])
        close(doc)

        doc = newdoc()
        show("doc.Sections.Add()", lambda: (
            doc.Sections.Add(), section_info(doc))[1])
        show("Sections.Add 之后正文段落", lambda: [
            repr_text(doc.Paragraphs(i).Range.Text) for i in range(1, int(doc.Paragraphs.Count) + 1)])
        close(doc)

        print("[9] 页脚独立 / 首页页眉")
        doc = newdoc()
        show("页脚写文本", lambda: (
            setattr(doc.Sections(1).Footers(wdHeaderFooterPrimary).Range, "Text", "页脚 A"),
            repr_text(doc.Sections(1).Footers(wdHeaderFooterPrimary).Range.Text))[1])
        show("页眉是否被动过", lambda: repr_text(doc.Sections(1).Headers(wdHeaderFooterPrimary).Range.Text))
        show("DifferentFirstPage=True 后首页页眉可写", lambda: (
            setattr(doc.PageSetup, "DifferentFirstPageHeaderFooter", True),
            setattr(doc.Sections(1).Headers(wdHeaderFooterFirstPage).Range, "Text", "封面"),
            repr_text(doc.Sections(1).Headers(wdHeaderFooterFirstPage).Range.Text),
            repr_text(doc.Sections(1).Headers(wdHeaderFooterPrimary).Range.Text)))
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
