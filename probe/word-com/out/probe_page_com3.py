# -*- coding: utf-8 -*-
"""Word 页眉分节 COM 探测 · 第三轮：真机验收暴露的两个问题。

1. 页眉 PAGE 域插完 Result 是 0（探测前两轮 Visible=False 时是 1）：
   验 Fields.Update() / doc.Repaginate() 哪个能让它变 1。
2. 设置页边距后再改 Orientation，Word 会把四个边距**旋转 90°**（L→B、R→T、T→L、B→R）：
   验「先方向/纸型、后边距」是否就是解。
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
CM = 72.0 / 2.54


def show(label, fn):
    try:
        print("  %-48s %s" % (label, fn()))
    except Exception as exc:
        print("  %-48s !! %s" % (label, str(exc)[:230]))


def newdoc():
    doc = app.Documents.Add()
    doc.Content.Text = "第一段\r第二段\r第三段"
    return doc


def close(doc):
    try:
        doc.Close(0)
    except Exception as exc:
        print("  close failed:", str(exc)[:120])


def build_header(doc, text="第 {PAGE} 页 / 共 {NUMPAGES} 页"):
    h = doc.Sections(1).Headers(PRIMARY)
    h.Range.Text = text
    for token, kind in (("{PAGE}", WD_PAGE), ("{NUMPAGES}", WD_NUMPAGES)):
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


def margins(doc):
    ps = doc.Sections(1).PageSetup
    return {k: round(float(getattr(ps, k)) / CM, 2) for k in
            ("LeftMargin", "RightMargin", "TopMargin", "BottomMargin")}


def main():
    global app
    pythoncom.CoInitialize()
    try:
        app = win32.DispatchEx("Word.Application")
        app.Visible = True   # 与 verify_word_ops.py 一致
        app.DisplayAlerts = 0

        print("[A] PAGE 域结果：Visible=True 下怎么变成 1")
        doc = newdoc()
        h = build_header(doc)
        show("刚插完", lambda: results(h))
        show("h.Range.Fields.Update() 之后", lambda: (
            h.Range.Fields.Update(), results(h))[1])
        show("doc.Repaginate() 之后", lambda: (
            doc.Repaginate(), results(h))[1])
        show("doc.Fields.Update() 之后", lambda: (
            doc.Fields.Update(), results(h))[1])
        close(doc)

        print("[B] 页边距 + 方向：顺序有没有关系")
        doc = newdoc()
        ps = doc.Sections(1).PageSetup
        ps.LeftMargin, ps.RightMargin = 3 * CM, 2 * CM
        ps.TopMargin, ps.BottomMargin = 2.5 * CM, 2.5 * CM
        show("只设边距", lambda: margins(doc))
        show("再改 Orientation=1（横向）", lambda: (
            setattr(ps, "Orientation", 1), margins(doc))[1])
        close(doc)

        doc = newdoc()
        ps = doc.Sections(1).PageSetup
        show("先 Orientation=1", lambda: (
            setattr(ps, "Orientation", 1), margins(doc))[1])
        ps.LeftMargin, ps.RightMargin = 3 * CM, 2 * CM
        ps.TopMargin, ps.BottomMargin = 2.5 * CM, 2.5 * CM
        show("再设四个边距", lambda: margins(doc))
        close(doc)

        print("[C] 先 PaperSize 再边距（A4 已经是默认，验不验都写）")
        doc = newdoc()
        ps = doc.Sections(1).PageSetup
        ps.Orientation, ps.PaperSize = 1, 7
        ps.LeftMargin, ps.RightMargin = 3 * CM, 2 * CM
        ps.TopMargin, ps.BottomMargin = 2.5 * CM, 2.5 * CM
        show("方向/纸型 → 边距", lambda: margins(doc))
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
