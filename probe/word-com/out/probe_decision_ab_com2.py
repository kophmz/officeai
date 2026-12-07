# -*- coding: utf-8 -*-
"""决策取证第二轮：复现 PAGE=0 的成因 + 逐条 Accept 的干净度。

第一轮（probe_decision_ab_com.py）在 Visible=False 多文档下初始即 ['1','1']，
所有强制分页手段都没改变它；修订侧夹具还暴露了落点错位。这一轮：
  A) 把目标文档切成「非活动文档」，看 PAGE 是否变 0、Activate 能否修回来。
  B) 用明确的 Range 造修订，验证倒序逐条 Accept() 能否干净落地、部分接受会留下什么。
"""
from __future__ import annotations

import sys

import pythoncom
import win32com.client as win32

sys.stdout.reconfigure(encoding="utf-8")

WD_FIELD_PAGE = 33
WD_FIELD_NUMPAGES = 26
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
    print("\n===== A：非活动文档能不能复现 PAGE=0 =====")
    pythoncom.CoInitialize()
    app = None
    try:
        app = win32.DispatchEx("Word.Application")
        app.Visible = False
        app.DisplayAlerts = 0
        main_doc = app.Documents.Add()
        main_doc.Content.Text = "\r".join("主文档第 %d 段" % i for i in range(1, 30))
        d = app.Documents.Add()
        d.Content.Text = "第一段\r第二段\r第三段"
        h = build_fields(d)
        show("新建后 ActiveDocument", lambda: app.ActiveDocument.Name)
        show("目标文档是活动时", lambda: results(h))
        show("main_doc.Activate()", lambda: main_doc.Activate())
        show("切走后 ActiveDocument", lambda: app.ActiveDocument.Name)
        show("目标文档非活动时", lambda: results(h))
        show("非活动时 h.Range.Fields.Update()", lambda: (h.Range.Fields.Update(), results(h))[1])
        show("非活动时 d.Repaginate()", lambda: (d.Repaginate(), results(h))[1])
        show("d.Activate() 修回来", lambda: (d.Activate(), results(h))[1])
        show("修回后 ActiveDocument", lambda: app.ActiveDocument.Name)
        show("再切回主文档", lambda: (main_doc.Activate(), results(h))[1])
        show("d.Windows(1).Activate()", lambda: (d.Windows(1).Activate(), results(h))[1])
        d.Close(0)
        main_doc.Close(0)
    finally:
        if app is not None:
            try:
                app.Quit(0)
            except Exception as exc:
                print("  quit failed:", str(exc)[:100])
        pythoncom.CoUninitialize()


def make(doc, app, tag):
    """在每段末尾插一句，段落 Range 都先 Collapse(0) 到段首再 InsertBefore，落点明确。"""
    doc.Content.Text = "第一段原文\r第二段原文\r第三段原文"
    doc.TrackRevisions = True
    for i in (1, 2):
        r = doc.Paragraphs(i).Range
        r.Collapse(1)  # wdCollapseStart
        r.InsertBefore("%s改" % tag)
    doc.TrackRevisions = False
    print("  %-46s %s" % ("初始 Revisions.Count", doc.Revisions.Count))
    for i in range(1, int(doc.Revisions.Count) + 1):
        rv = doc.Revisions(i)
        print("      rev%d type=%s start=%s end=%s author=%s text=%s" % (
            i, rv.Type, rv.Range.Start, rv.Range.End, rv.Author, txt(rv.Range.Text)))
    return [int(doc.Paragraphs(i).Range.Start) for i in range(1, 4)]


def paras(doc):
    return [txt(doc.Paragraphs(i).Range.Text) for i in range(1, int(doc.Paragraphs.Count) + 1)]


def revision_part():
    print("\n===== B：倒序逐条 Accept() 干净吗 =====")
    pythoncom.CoInitialize()
    app = None
    try:
        app = win32.DispatchEx("Word.Application")
        app.Visible = False
        app.DisplayAlerts = 0
        show("设置 app.UserName='甲' 后读回", lambda: (setattr(app, "UserName", "甲"), app.UserName)[1])

        print("\n-- 场景 1：倒序 Accept 全部 --")
        d1 = app.Documents.Add()
        make(d1, app, "甲")
        for i in range(int(d1.Revisions.Count), 0, -1):
            try:
                d1.Revisions(i).Accept()
            except Exception as exc:
                print("      accept rev%d !! %s" % (i, str(exc)[:120]))
        show("之后 Revisions.Count", lambda: d1.Revisions.Count)
        show("之后各段", lambda: paras(d1))
        d1.Close(0)

        print("\n-- 场景 2：只接受第 1 段范围内（按 Start 阈值） --")
        d2 = app.Documents.Add()
        starts = make(d2, app, "乙")
        boundary = starts[1]
        picked = []
        for i in range(int(d2.Revisions.Count), 0, -1):
            rv = d2.Revisions(i)
            if int(rv.Range.Start) < boundary:
                picked.append((i, int(rv.Range.Start), rv.Type))
                rv.Accept()
        print("  %-46s %s" % ("接受的条目", picked))
        show("之后 Revisions.Count", lambda: d2.Revisions.Count)
        show("剩余修订", lambda: [(d2.Revisions(i).Type, int(d2.Revisions(i).Range.Start))
                                for i in range(1, int(d2.Revisions.Count) + 1)])
        show("之后各段", lambda: paras(d2))
        d2.Close(0)

        print("\n-- 场景 3：整段替换（insert+delete 成对）后只接受一半 --")
        d3 = app.Documents.Add()
        d3.Content.Text = "第一段原文\r第二段原文\r第三段原文"
        d3.TrackRevisions = True
        d3.Paragraphs(1).Range.Text = "第一段改过\r"
        d3.TrackRevisions = False
        print("  %-46s %s" % ("初始 Revisions.Count", d3.Revisions.Count))
        for i in range(1, int(d3.Revisions.Count) + 1):
            rv = d3.Revisions(i)
            print("      rev%d type=%s start=%s text=%s" % (
                i, rv.Type, rv.Range.Start, txt(rv.Range.Text)))
        show("只 Accept rev1", lambda: d3.Revisions(1).Accept())
        show("之后 Revisions.Count", lambda: d3.Revisions.Count)
        show("之后各段", lambda: paras(d3))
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
