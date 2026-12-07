# -*- coding: utf-8 -*-
"""决策取证（只读临时文档、跑完 Quit）：两个 B 选项到底有没有可行的宿主路径。

A 议题 · PAGE 域显示 0：在 Visible=False + 多文档（贴近加载项真机）下，
  依次试更强的强制分页手段，看哪一步能让 PAGE 结果从 0 变成非 0。
B 议题 · 修订按范围：验证按段 Range.Revisions.AcceptAll / 倒序逐条 Accept /
  按作者筛选逐条 Accept，是否有一条能干净落地。

只打印 COM 独立读回的真值，不改项目里任何文档。
"""
from __future__ import annotations

import os
import sys
import tempfile

import pythoncom
import win32com.client as win32

sys.stdout.reconfigure(encoding="utf-8")

WD_FIELD_PAGE = 33
WD_FIELD_NUMPAGES = 26
WD_PRINT_VIEW = 3
WD_STATISTIC_PAGES = 2
WD_ACTIVE_END_PAGE_NUMBER = 3
PRIMARY = 1


def show(label, fn):
    try:
        print("  %-46s %s" % (label, fn()))
    except Exception as exc:
        print("  %-46s !! %s" % (label, str(exc)[:200]))


def txt(s):
    return str(s).replace("\r", "|").replace("\x07", "").replace("\x0c", "[SECT]")


def build_fields(doc):
    h = doc.Sections(1).Headers(PRIMARY)
    h.Range.Text = "第 {PAGE} 页 / 共 {NUMPAGES} 页"
    for token, kind in (("{PAGE}", WD_FIELD_PAGE), ("{NUMPAGES}", WD_FIELD_NUMPAGES)):
        rng = h.Range
        f = rng.Find
        f.ClearFormatting()
        f.Text = token
        f.Forward = True
        f.Wrap = 0
        if f.Execute():
            doc.Fields.Add(rng, kind)
    return h


def results(h):
    return [str(h.Range.Fields(i).Result.Text) for i in range(1, int(h.Range.Fields.Count) + 1)]


def page_part():
    print("\n===== A 议题：PAGE 域结果 0 的强制分页手段 =====")
    pythoncom.CoInitialize()
    app = None
    tmp = os.path.join(tempfile.gettempdir(), "officeai_page_decision.docx")
    try:
        app = win32.DispatchEx("Word.Application")
        app.Visible = False
        app.DisplayAlerts = 0
        main_doc = app.Documents.Add()
        main_doc.Content.Text = "\r".join("主文档第 %d 段" % i for i in range(1, 30))
        d = app.Documents.Add()
        d.Content.Text = "第一段\r第二段\r第三段"
        h = build_fields(d)
        show("初始（Visible=False, 多文档）", lambda: results(h))
        show("h.Range.Fields.Update()", lambda: (h.Range.Fields.Update(), results(h))[1])
        show("d.Repaginate()", lambda: (d.Repaginate(), results(h))[1])
        show("d.Activate()", lambda: (d.Activate(), results(h))[1])
        show("ActiveWindow.View.Type = wdPrintView", lambda: (
            setattr(d.ActiveWindow.View, "Type", WD_PRINT_VIEW), results(h))[1])
        show("切视图后再 Repaginate", lambda: (d.Repaginate(), results(h))[1])
        show("app.ScreenRefresh()", lambda: (app.ScreenRefresh(), results(h))[1])
        show("d.ComputeStatistics(wdStatisticPages)", lambda: d.ComputeStatistics(WD_STATISTIC_PAGES))
        show("d.Content.Information(wdActiveEndPageNumber)", lambda: d.Content.Information(WD_ACTIVE_END_PAGE_NUMBER))
        show("上述之后域结果", lambda: results(h))
        show("d.PrintPreview()", lambda: d.PrintPreview())
        show("打印预览后域结果", lambda: results(h))
        show("d.ClosePrintPreview()", lambda: d.ClosePrintPreview())
        show("关预览后域结果", lambda: results(h))
        show("保存为临时 docx", lambda: d.SaveAs2(tmp, 16))
        show("保存后域结果", lambda: results(h))
        d.Close(0)
        d2 = app.Documents.Open(tmp)
        h2 = d2.Sections(1).Headers(PRIMARY)
        show("重新打开后域结果", lambda: results(h2))
        d2.Close(0)
        main_doc.Close(0)
        if os.path.exists(tmp):
            os.remove(tmp)
    finally:
        if app is not None:
            try:
                app.Quit(0)
            except Exception as exc:
                print("  quit failed:", str(exc)[:100])
        pythoncom.CoUninitialize()


def make_revisions(app, author, label):
    app.UserName = author
    d = app.Documents.Add()
    d.Content.Text = "第一段原文\r第二段原文\r第三段原文"
    d.TrackRevisions = True
    d.Paragraphs(1).Range.InsertAfter("（甲改）")
    d.Paragraphs(2).Range.InsertAfter("（乙改）")
    d.TrackRevisions = False
    print("  %-46s count=%s" % (label, d.Revisions.Count))
    for i in range(1, int(d.Revisions.Count) + 1):
        r = d.Revisions(i)
        print("      rev%d type=%s author=%s start=%s text=%s" % (
            i, r.Type, r.Author, r.Range.Start, txt(r.Range.Text)))
    return d


def revision_part():
    print("\n===== B 议题：修订按范围处理有没有干净路径 =====")
    pythoncom.CoInitialize()
    app = None
    try:
        app = win32.DispatchEx("Word.Application")
        app.Visible = False
        app.DisplayAlerts = 0

        print("\n-- 场景 1：按段 Range.Revisions.AcceptAll() --")
        d1 = make_revisions(app, "甲", "初始")
        p2_start = d1.Paragraphs(2).Range.Start
        show("第 2 段 Range.Start", lambda: p2_start)
        show("第 1 段 Range.Revisions.AcceptAll()", lambda: d1.Paragraphs(1).Range.Revisions.AcceptAll())
        show("之后 Revisions.Count", lambda: d1.Revisions.Count)
        show("之后各段", lambda: [txt(d1.Paragraphs(i).Range.Text) for i in range(1, 4)])
        d1.Close(0)

        print("\n-- 场景 2：倒序逐条 Accept，只接受第 1 段范围内的 --")
        d2 = make_revisions(app, "甲", "初始")
        boundary = d2.Paragraphs(2).Range.Start
        picked = []
        for i in range(int(d2.Revisions.Count), 0, -1):
            r = d2.Revisions(i)
            if int(r.Range.Start) < int(boundary):
                picked.append((i, r.Type, r.Range.Start))
                r.Accept()
        print("  %-46s %s" % ("接受的条目", picked))
        show("之后 Revisions.Count", lambda: d2.Revisions.Count)
        show("之后各段", lambda: [txt(d2.Paragraphs(i).Range.Text) for i in range(1, 4)])
        d2.Close(0)

        print("\n-- 场景 3：按作者筛选（两个 UserName）倒序逐条 Accept --")
        d3 = app.Documents.Add()
        d3.Content.Text = "第一段原文\r第二段原文\r第三段原文"
        d3.TrackRevisions = True
        app.UserName = "甲"
        d3.Paragraphs(1).Range.InsertAfter("（甲改）")
        app.UserName = "乙"
        d3.Paragraphs(2).Range.InsertAfter("（乙改）")
        d3.TrackRevisions = False
        print("  %-46s %s" % ("初始 count", d3.Revisions.Count))
        for i in range(1, int(d3.Revisions.Count) + 1):
            r = d3.Revisions(i)
            print("      rev%d type=%s author=%s" % (i, r.Type, r.Author))
        picked = []
        for i in range(int(d3.Revisions.Count), 0, -1):
            r = d3.Revisions(i)
            if str(r.Author) == "甲":
                picked.append((i, r.Type, r.Author))
                r.Accept()
        print("  %-46s %s" % ("接受的条目", picked))
        show("之后 Revisions.Count", lambda: d3.Revisions.Count)
        show("之后各段", lambda: [txt(d3.Paragraphs(i).Range.Text) for i in range(1, 4)])
        show("剩下修订的作者", lambda: [d3.Revisions(i).Author for i in range(1, int(d3.Revisions.Count) + 1)])
        d3.Close(0)
    finally:
        if app is not None:
            try:
                app.Quit(0)
            except Exception as exc:
                print("  quit failed:", str(exc)[:100])
        pythoncom.CoUninitialize()


if __name__ == "__main__":
    page_part()
    revision_part()
