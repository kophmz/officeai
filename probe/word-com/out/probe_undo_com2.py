# -*- coding: utf-8 -*-
"""UndoRecord 第二轮：空批 / 嵌套 / 修订批次 / 单元边界 / Undo 无历史行为。

接 probe_undo_com.py。不碰用户文档，每场景新文档，跑完 Quit。
实现前必须验准的：
  * Start→无改动→End 会不会在撤销栈里留一个「空单元」，让用户白按一次 Ctrl+Z；
  * 嵌套两层（模拟 undo 工具递归调 Apply）时一次 Undo 退到哪；
  * End 之后的改动会不会被吞进上一个单元（边界是否封住）；
  * track_changes 修订批次打包后，一次 Undo 能不能把修订整体退干净；
  * doc.Undo() 在无历史 / 空名 / None 名时的行为。
"""
from __future__ import annotations

import pythoncom
import win32com.client as win32
import sys

sys.stdout.reconfigure(encoding="utf-8")

app = None


def show(label, fn):
    try:
        print("  %-52s %s" % (label, fn()))
    except Exception as exc:
        print("  %-52s !! %s" % (label, str(exc)[:230]))


def newdoc():
    doc = app.Documents.Add()
    doc.Content.Text = "第一段\r第二段\r第三段"
    return doc


def snap(doc):
    paras = []
    for i in range(1, doc.Paragraphs.Count + 1):
        r = doc.Paragraphs(i).Range
        paras.append(str(r.Text).replace("\r", "").replace("\x07", ""))
    try:
        rev = int(doc.Revisions.Count)
    except Exception:
        rev = -1
    return (tuple(paras), rev)


def close(doc):
    try:
        doc.Close(SaveChanges=False)
    except Exception:
        pass


def main():
    global app
    pythoncom.CoInitialize()
    try:
        app = win32.DispatchEx("Word.Application")
        app.Visible = False
        app.DisplayAlerts = 0
        print("Word", app.Version)
        ur = app.UndoRecord

        # ── 1. 空单元 ──────────────────────────────────────────────
        print("\n=== 1. Start → 无改动 → End，会不会留空单元 ===")
        d1 = newdoc()
        before1 = snap(d1)
        show("StartCustomRecord('空批')", lambda: ur.StartCustomRecord("空批"))
        show("  CustomRecordLevel", lambda: ur.CustomRecordLevel)
        show("EndCustomRecord", lambda: ur.EndCustomRecord())
        show("  doc.Undo() 第一次", lambda: d1.Undo())
        print("  Undo #1 后 =", snap(d1), " 是否等于任务前 =", snap(d1) == before1)
        show("  doc.Undo() 第二次", lambda: d1.Undo())
        print("  Undo #2 后 =", snap(d1))
        close(d1)

        # ── 2. 嵌套两层 ────────────────────────────────────────────
        print("\n=== 2. 嵌套两层（模拟 undo 工具递归 Apply） ===")
        d2 = newdoc()
        before2 = snap(d2)
        show("外层 Start", lambda: ur.StartCustomRecord("外层任务"))
        d2.Paragraphs(1).Range.Text = "外层改动\r"
        show("内层 Start", lambda: ur.StartCustomRecord("内层恢复批"))
        d2.Paragraphs(2).Range.Text = "内层改动\r"
        show("  嵌套 Level", lambda: ur.CustomRecordLevel)
        show("内层 End", lambda: ur.EndCustomRecord())
        show("外层 End", lambda: ur.EndCustomRecord())
        print("  after =", snap(d2))
        show("  doc.Undo() 第一次", lambda: d2.Undo())
        print("  Undo #1 后 =", snap(d2), " 回到任务前 =", snap(d2) == before2)
        show("  doc.Undo() 第二次", lambda: d2.Undo())
        print("  Undo #2 后 =", snap(d2))
        close(d2)

        # ── 3. End 之后边界是否封住 ───────────────────────────────
        print("\n=== 3. End 之后的新改动会不会被吞进上一个单元 ===")
        d3 = newdoc()
        before3 = snap(d3)
        show("Start A", lambda: ur.StartCustomRecord("任务 A"))
        d3.Paragraphs(1).Range.Text = "A 改的\r"
        show("End A", lambda: ur.EndCustomRecord())
        d3.Paragraphs(2).Range.Text = "A 之后用户自己改的\r"
        print("  after =", snap(d3))
        show("  doc.Undo() 第一次（应只退用户那次）", lambda: d3.Undo())
        print("  Undo #1 后 =", snap(d3))
        print("  >>> A 的改动还在 =", "A 改的" in snap(d3)[0])
        show("  doc.Undo() 第二次", lambda: d3.Undo())
        print("  Undo #2 后 =", snap(d3), " 回到任务前 =", snap(d3) == before3)
        close(d3)

        # ── 4. track_changes 修订批次 ──────────────────────────────
        print("\n=== 4. 修订批次打包后一次 Undo ===")
        d4 = newdoc()
        before4 = snap(d4)
        orig4 = d4.TrackRevisions
        show("Start", lambda: ur.StartCustomRecord("修订任务"))
        try:
            d4.TrackRevisions = True
            d4.Paragraphs(1).Range.Text = "修订下改的第一段\r"
        finally:
            d4.TrackRevisions = orig4
            ur.EndCustomRecord()
        print("  after =", snap(d4), " TrackRevisions =", d4.TrackRevisions)
        show("  doc.Undo() 一次", lambda: d4.Undo())
        print("  Undo 后 =", snap(d4), " TrackRevisions =", d4.TrackRevisions)
        print("  >>> 修订是否整体退干净 =", snap(d4) == before4)
        close(d4)

        # ── 5. 记录名边界 + 无历史 Undo ────────────────────────────
        print("\n=== 5. 记录名边界 / 无历史 Undo ===")
        d5 = newdoc()
        show("StartCustomRecord('')", lambda: ur.StartCustomRecord(""))
        show("  Level", lambda: ur.CustomRecordLevel)
        d5.Paragraphs(1).Range.Text = "空名改动\r"
        show("End", lambda: ur.EndCustomRecord())
        show("  doc.Undo() 一次", lambda: d5.Undo())
        print("  Undo 后 =", snap(d5))
        close(d5)

        d5b = app.Documents.Add()
        show("全新空文档 doc.Undo()（无历史）", lambda: d5b.Undo())
        close(d5b)

        # ── 6. 只读调用穿插 + 多次 Start/End 不配对会怎样 ──────────
        print("\n=== 6. 读写穿插后 Level 归零检查 ===")
        d6 = newdoc()
        show("Start", lambda: ur.StartCustomRecord("穿插任务"))
        d6.Paragraphs(1).Range.Text = "改动一\r"
        show("  只读 Paragraphs.Count", lambda: d6.Paragraphs.Count)
        d6.Paragraphs(2).Range.Font.Bold = -1
        show("  只读 Content.Text 长度", lambda: len(d6.Content.Text))
        show("End", lambda: ur.EndCustomRecord())
        show("  IsRecording", lambda: ur.IsRecordingCustomRecord)
        show("  doc.Undo()", lambda: d6.Undo())
        print("  Undo 后 =", snap(d6))
        close(d6)

        print("\n=== 第二轮探测结束 ===")
    finally:
        if app is not None:
            try:
                app.Quit(SaveChanges=0)
            except Exception as exc:
                print("Quit 异常:", exc)
        pythoncom.CoUninitialize()


if __name__ == "__main__":
    main()
