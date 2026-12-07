# -*- coding: utf-8 -*-
"""第三轮：按范围处理修订、DeleteRecursively、Done 重开、开关恢复（ADR-041 证据）。

每个场景独立新文档，跑完 Close + Quit。
"""
from __future__ import annotations

import pythoncom
import win32com.client as win32
import sys

sys.stdout.reconfigure(encoding="utf-8")

app = None


def show(label, fn):
    try:
        print("  %-56s %s" % (label, fn()))
    except Exception as exc:
        print("  %-56s !! %s" % (label, str(exc)[:230]))


def newdoc(text="第一段\r第二段\r第三段"):
    d = app.Documents.Add()
    d.Content.Text = text
    return d


def txt(s):
    return repr(str(s))


def close(d):
    try:
        d.Close(SaveChanges=False)
    except Exception:
        pass


def paras(d):
    return [txt(d.Paragraphs(i).Range.Text) for i in range(1, int(d.Paragraphs.Count) + 1)]


def main():
    global app
    pythoncom.CoInitialize()
    try:
        app = win32.DispatchEx("Word.Application")
        app.Visible = False
        app.DisplayAlerts = 0
        print("Word", app.Version)

        # ── A. Range.Revisions 按范围 AcceptAll/RejectAll ──
        print("\n=== A. Range.Revisions 按范围处理（按批次落修订的关键）===")
        a = newdoc()
        a.TrackRevisions = True
        a.Paragraphs(1).Range.Text = "A1\r"
        a.Paragraphs(2).Range.Text = "A2\r"
        show("改后 Revisions.Count", lambda: a.Revisions.Count)
        show("Paragraphs(1).Range.Revisions.Count", lambda: a.Paragraphs(1).Range.Revisions.Count)
        show("Paragraphs(1).Range.Revisions.AcceptAll()",
             lambda: a.Paragraphs(1).Range.Revisions.AcceptAll())
        show("按段 Accept 后 Revisions.Count", lambda: a.Revisions.Count)
        show("按段 Accept 后 paras()", lambda: paras(a))
        show("剩余 Revisions Type/Text",
             lambda: [(a.Revisions(i).Type, txt(a.Revisions(i).Range.Text))
                      for i in range(1, int(a.Revisions.Count) + 1)])
        close(a)

        b = newdoc()
        b.TrackRevisions = True
        b.Paragraphs(1).Range.Text = "B1\r"
        b.Paragraphs(2).Range.Text = "B2\r"
        show("改后 Revisions.Count", lambda: b.Revisions.Count)
        show("doc.Content.Revisions.RejectAll()", lambda: b.Content.Revisions.RejectAll())
        show("Content 拒后 Revisions.Count", lambda: b.Revisions.Count)
        show("Content 拒后 paras()", lambda: paras(b))
        close(b)

        # ── B. 只开一次开关、单段改动，段落数是否仍稳定 ──
        print("\n=== B. 单段改动 + 立刻恢复开关 ===")
        c = newdoc()
        before = c.TrackRevisions
        show("改前 TrackRevisions / paras", lambda: "%s / %s" % (before, paras(c)))
        c.TrackRevisions = True
        c.Paragraphs(1).Range.Text = "C1\r"
        c.TrackRevisions = before
        show("恢复后 TrackRevisions", lambda: c.TrackRevisions)
        show("恢复后 Revisions.Count", lambda: c.Revisions.Count)
        show("恢复后 paras()", lambda: paras(c))
        show("Paragraphs.Count", lambda: c.Paragraphs.Count)
        show("Rev(1).Type/Text", lambda: "%s / %s" % (c.Revisions(1).Type, txt(c.Revisions(1).Range.Text)))
        close(c)

        # ── C. DeleteRecursively ──
        print("\n=== C. 删除带回复的批注 ===")
        d = newdoc()
        d.Comments.Add(d.Paragraphs(1).Range, "主")
        d.Comments(1).Replies.Add(d.Paragraphs(1).Range, "从")
        show("删前 Comments.Count", lambda: d.Comments.Count)
        show("Comments(1).DeleteRecursively 存在吗", lambda: hasattr(d.Comments(1), "DeleteRecursively"))
        show("Comments(1).DeleteRecursively()", lambda: d.Comments(1).DeleteRecursively())
        show("删后 Comments.Count", lambda: d.Comments.Count)
        close(d)

        e = newdoc()
        e.Comments.Add(e.Paragraphs(1).Range, "主2")
        e.Comments(1).Replies.Add(e.Paragraphs(1).Range, "从2")
        show("删前 Comments.Count", lambda: e.Comments.Count)
        show("先删回复 Comments(2).Delete()", lambda: e.Comments(2).Delete())
        show("再删主 Comments(1).Delete()", lambda: e.Comments(1).Delete())
        show("逐个删后 Comments.Count", lambda: e.Comments.Count)
        close(e)

        # ── D. Done 重开（reopen）──
        print("\n=== D. Done 重开 ===")
        f = newdoc()
        f.Comments.Add(f.Paragraphs(1).Range, "待办")
        f.Comments(1).Replies.Add(f.Paragraphs(1).Range, "补充")
        show("初始各条 Done", lambda: [f.Comments(i).Done for i in (1, 2)])
        f.Comments(1).Done = True
        show("解决后各条 Done", lambda: [f.Comments(i).Done for i in (1, 2)])
        f.Comments(1).Done = False
        show("重开后各条 Done", lambda: [f.Comments(i).Done for i in (1, 2)])
        show("重开后 Comments.Count", lambda: f.Comments.Count)
        close(f)

        # ── E. 批注索引定位：reply 后新增的索引、Scope 是否可靠 ──
        print("\n=== E. 回复在 Comments 集合里的位置 ===")
        g = newdoc()
        g.Comments.Add(g.Paragraphs(1).Range, "主A")
        g.Comments.Add(g.Paragraphs(3).Range, "主B")
        show("两条主批注 Index/Scope",
             lambda: [(g.Comments(i).Index, txt(g.Comments(i).Scope.Text))
                      for i in (1, 2)])
        show("给第 1 条加回复", lambda: g.Comments(1).Replies.Add(g.Paragraphs(1).Range, "回A"))
        show("回复后各条 Index/Text/Ancestor",
             lambda: [(g.Comments(i).Index, txt(g.Comments(i).Range.Text),
                       None if g.Comments(i).Ancestor is None else txt(g.Comments(i).Ancestor.Range.Text))
                      for i in range(1, int(g.Comments.Count) + 1)])
        close(g)

        # ── F. 修订作者/时间，是否可用于「按批」分组 ──
        print("\n=== F. Revision 元数据 ===")
        h = newdoc()
        h.TrackRevisions = True
        h.Paragraphs(1).Range.Text = "F1\r"
        show("Rev(1).Author", lambda: txt(h.Revisions(1).Author))
        show("Rev(1).Date", lambda: str(h.Revisions(1).Date))
        show("Rev(1).Type", lambda: h.Revisions(1).Type)
        show("doc.Revisions.Count", lambda: h.Revisions.Count)
        close(h)

        print("\n第三轮探测结束")
    finally:
        if app is not None:
            try:
                app.Quit(0)
            except Exception as exc:
                print("  quit failed:", str(exc)[:120])
        pythoncom.CoUninitialize()


if __name__ == "__main__":
    main()
