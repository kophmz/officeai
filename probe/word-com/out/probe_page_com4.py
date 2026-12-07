# -*- coding: utf-8 -*-
"""Word 页眉分节 COM 探测 · 第四轮：为什么真机验收里 PAGE 域结果是 0。

假设：verify_word_ops.py 的 Word 里始终开着主文档，新建的临时文档不是活动窗口，
Word 没给非活动文档分页，PAGE 域结果停在 0。验 Activate() / Repaginate() 的影响。
"""
from __future__ import annotations

import sys
import pythoncom
import win32com.client as win32

sys.stdout.reconfigure(encoding="utf-8")
app = None
PRIMARY = 1
WD_PAGE = 33
WD_NUMPAGES = 26


def show(label, fn):
    try:
        print("  %-48s %s" % (label, fn()))
    except Exception as exc:
        print("  %-48s !! %s" % (label, str(exc)[:230]))


def build(doc):
    h = doc.Sections(1).Headers(PRIMARY)
    h.Range.Text = "第 {PAGE} 页 / 共 {NUMPAGES} 页"
    for token, kind in (("{PAGE}", WD_PAGE), ("{NUMPAGES}", WD_NUMPAGES)):
        rng = h.Range
        f = rng.Find
        f.ClearFormatting()
        f.Text = token
        f.Forward = True
        f.Wrap = 0
        if f.Execute():
            doc.Fields.Add(rng, kind)
    h.Range.Fields.Update()
    return h


def results(h):
    return [str(h.Range.Fields(i).Result.Text) for i in range(1, int(h.Range.Fields.Count) + 1)]


def main():
    global app
    pythoncom.CoInitialize()
    try:
        app = win32.DispatchEx("Word.Application")
        app.Visible = True
        app.DisplayAlerts = 0

        main_doc = app.Documents.Add()
        main_doc.Content.Text = "\r".join(["主文档第 %d 段" % i for i in range(1, 30)])
        show("活动文档", lambda: app.ActiveDocument.Name)

        d = app.Documents.Add()
        d.Content.Text = "第一段\r第二段\r第三段"
        show("新建后活动文档", lambda: app.ActiveDocument.Name)
        h = build(d)
        show("不 Activate：域结果", lambda: results(h))
        show("doc.Repaginate() 之后", lambda: (d.Repaginate(), results(h))[1])
        show("doc.Fields.Update() 之后", lambda: (d.Fields.Update(), results(h))[1])
        show("d.Activate() 之后", lambda: (d.Activate(), results(h))[1])
        show("Activate 后再 Repaginate", lambda: (d.Repaginate(), results(h))[1])
        show("两个文档", lambda: [app.Documents(i).Name for i in range(1, int(app.Documents.Count) + 1)])

        d.Close(0)
        main_doc.Close(0)
    finally:
        if app is not None:
            try:
                app.Quit(0)
            except Exception as exc:
                print("  quit failed:", str(exc)[:120])
        pythoncom.CoUninitialize()


if __name__ == "__main__":
    main()
