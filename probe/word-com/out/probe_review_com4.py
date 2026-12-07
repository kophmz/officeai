# -*- coding: utf-8 -*-
"""第四轮（收窄）：Replies.Add 用 Scope 传参、批注 Index 返回值、track 写批开关恢复与 accept 结果。

ADR-041 证据。每个场景独立新文档，跑完 Close + Quit。
"""
from __future__ import annotations

import pythoncom
import win32com.client as win32
import sys

sys.stdout.reconfigure(encoding="utf-8")

app = None


def show(label, fn):
    try:
        print("  %-58s %s" % (label, fn()))
    except Exception as exc:
        print("  %-58s !! %s" % (label, str(exc)[:230]))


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

        # ── A. Replies.Add 第一个参数能不能用 Comment.Scope ──
        print("\n=== A. Replies.Add(Comment.Scope, text) ===")
        a = newdoc()
        a.Comments.Add(a.Paragraphs(1).Range, "主")
        show("主批注 Scope.Text", lambda: txt(a.Comments(1).Scope.Text))
        show("Replies.Add(Scope, '回')", lambda: a.Comments(1).Replies.Add(a.Comments(1).Scope, "回"))
        show("回后 Comments.Count", lambda: a.Comments.Count)
        show("回后各条 Text/Scope",
             lambda: [(txt(a.Comments(i).Range.Text), txt(a.Comments(i).Scope.Text))
                      for i in range(1, int(a.Comments.Count) + 1)])
        show("Reply.Scope 与主批注 Scope 是否同段", lambda: txt(a.Comments(2).Scope.Text))
        close(a)

        # ── B. Comments.Add 返回值的 Index（撤销记录要用）──
        print("\n=== B. Comments.Add 返回 Index ===")
        b = newdoc()
        c1 = b.Comments.Add(b.Paragraphs(1).Range, "甲")
        show("第 1 条返回 Index", lambda: c1.Index)
        c2 = b.Comments.Add(b.Paragraphs(2).Range, "乙")
        show("第 2 条返回 Index", lambda: c2.Index)
        show("集合里 Index", lambda: [b.Comments(i).Index for i in (1, 2)])
        show("新增后 Comments.Count", lambda: b.Comments.Count)
        close(b)

        # ── C. track 写批：开→单次改动→恢复，再 AcceptAll ──
        print("\n=== C. track 写批开关恢复 + AcceptAll 结果 ===")
        c = newdoc()
        original = c.TrackRevisions
        show("原 TrackRevisions", lambda: original)
        c.TrackRevisions = True
        c.Paragraphs(2).Range.Text = "新第二段\r"
        c.TrackRevisions = original
        show("恢复后 TrackRevisions", lambda: c.TrackRevisions)
        show("恢复后 Revisions.Count", lambda: c.Revisions.Count)
        show("恢复后 paras()", lambda: paras(c))
        show("Paragraphs.Count", lambda: c.Paragraphs.Count)
        show("doc.Revisions.AcceptAll()", lambda: c.Revisions.AcceptAll())
        show("AcceptAll 后 Revisions.Count", lambda: c.Revisions.Count)
        show("AcceptAll 后 paras()", lambda: paras(c))
        close(c)

        # ── D. track 写批：开→单次改动→恢复，再 RejectAll ──
        print("\n=== D. track 写批 + RejectAll 结果 ===")
        d = newdoc()
        original = d.TrackRevisions
        d.TrackRevisions = True
        d.Paragraphs(2).Range.Text = "新第二段\r"
        d.TrackRevisions = original
        show("恢复后 Revisions.Count / paras", lambda: "%s / %s" % (d.Revisions.Count, paras(d)))
        show("doc.Revisions.RejectAll()", lambda: d.Revisions.RejectAll())
        show("RejectAll 后 Revisions.Count", lambda: d.Revisions.Count)
        show("RejectAll 后 paras()", lambda: paras(d))
        close(d)

        # ── E. 用户本来就开着修订：工具不该改他的开关 ──
        print("\n=== E. 用户已开 TrackRevisions 时的恢复 ===")
        e = newdoc()
        e.TrackRevisions = True
        show("用户原值", lambda: e.TrackRevisions)
        e.Paragraphs(1).Range.Text = "用户修订\r"
        show("改后 Revisions.Count", lambda: e.Revisions.Count)
        # 工具若只做 accept/reject 而不碰开关：
        show("AcceptAll 后开关仍为 True", lambda: (e.Revisions.AcceptAll(), e.TrackRevisions)[1])
        show("AcceptAll 后 paras()", lambda: paras(e))
        close(e)

        # ── F. list_comments 需要的字段：Done / Ancestor.Index ──
        print("\n=== F. 读已解决状态与回复层级 ===")
        f = newdoc()
        f.Comments.Add(f.Paragraphs(1).Range, "主F")
        f.Comments(1).Replies.Add(f.Paragraphs(1).Range, "回F")
        f.Comments.Add(f.Paragraphs(3).Range, "另一个主")
        show("各条 Index/Done/Ancestor.Index/Text",
             lambda: [(f.Comments(i).Index, f.Comments(i).Done,
                       None if f.Comments(i).Ancestor is None else f.Comments(i).Ancestor.Index,
                       txt(f.Comments(i).Range.Text))
                      for i in range(1, int(f.Comments.Count) + 1)])
        show("Comments(1).Replies.Count", lambda: f.Comments(1).Replies.Count)
        close(f)

        print("\n第四轮探测结束")
    finally:
        if app is not None:
            try:
                app.Quit(0)
            except Exception as exc:
                print("  quit failed:", str(exc)[:120])
        pythoncom.CoUninitialize()


if __name__ == "__main__":
    main()
