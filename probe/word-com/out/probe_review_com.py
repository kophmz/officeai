# -*- coding: utf-8 -*-
"""Word 批注回复/解决状态 + 修订（TrackRevisions）的独立 COM 探测（ADR-041 证据，只读 + 临时文档）。

不碰任何用户文档：每个场景开一个**新文档**，跑完 Quit。
要验的「凭印象会写错」：
  * Comments.Add 返回的 Comment 到底有哪些可用属性（Index / Id / Done / Replies / IsReply / Ancestor）；
  * reply_comment：Comment.Replies.Add 在中文 Word 上是否存在、回复后 Comments.Count 怎么变；
  * resolve_comment：Done / Resolved 属性到底叫什么、能不能写、list_comments 能否读回；
  * 修订：TrackRevisions 打开后写正文产生几条 Revision、Type 值、Accept/Reject 的行为；
  * AcceptAll/RejectAll 是否归零、正文是否与预期一致；
  * 批注 id 稳定性：删掉前一条后 Index / Id 会不会漂。
"""
from __future__ import annotations

import pythoncom
import win32com.client as win32
import sys

sys.stdout.reconfigure(encoding="utf-8")

app = None


def show(label, fn):
    try:
        value = fn()
        print("  %-52s %s" % (label, value))
    except Exception as exc:
        print("  %-52s !! %s" % (label, str(exc)[:230]))


def newdoc(text="第一段\r第二段\r第三段"):
    doc = app.Documents.Add()
    doc.Content.Text = text
    return doc


def txt(s):
    return repr(str(s))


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

        # ── 场景 1：Comment 对象的属性面 ────────────────────────────
        print("\n=== 1. Comment 对象有哪些属性 ===")
        d1 = newdoc()
        c1 = d1.Comments.Add(d1.Paragraphs(1).Range, "第一条批注")
        show("Comments.Count", lambda: d1.Comments.Count)
        show("返回对象类型", lambda: type(c1).__name__)
        show("c.Index", lambda: c1.Index)
        show("c.Id", lambda: c1.Id)
        show("c.Author", lambda: txt(c1.Author))
        show("c.Initial", lambda: txt(c1.Initial))
        show("c.Scope.Text", lambda: txt(c1.Scope.Text))
        show("c.Range.Text", lambda: txt(c1.Range.Text))
        show("c.Done (读)", lambda: c1.Done)
        show("c.Resolved (读)", lambda: c1.Resolved)
        show("c.IsReply (读)", lambda: c1.IsReply)
        show("c.Replies.Count", lambda: c1.Replies.Count)
        show("c.Ancestor (读)", lambda: c1.Ancestor)
        close(d1)

        # ── 场景 2：Replies.Add 回复链 ──────────────────────────────
        print("\n=== 2. 回复链：Replies.Add / 层级 ===")
        d2 = newdoc()
        d2.Comments.Add(d2.Paragraphs(1).Range, "主批注")
        show("初始 Comments.Count", lambda: d2.Comments.Count)
        show("初始 c.Replies.Count", lambda: d2.Comments(1).Replies.Count)
        show("Replies.Add(range, text) 返回值",
             lambda: d2.Comments(1).Replies.Add(d2.Paragraphs(1).Range, "第一条回复"))
        show("Replies.Add 后 Comments.Count", lambda: d2.Comments.Count)
        show("Replies.Add 后 c.Replies.Count", lambda: d2.Comments(1).Replies.Count)
        show("reply 文本 c.Replies(1).Range.Text",
             lambda: txt(d2.Comments(1).Replies(1).Range.Text))
        show("reply.IsReply", lambda: d2.Comments(1).Replies(1).IsReply)
        show("reply.Ancestor.Range.Text",
             lambda: txt(d2.Comments(1).Replies(1).Ancestor.Range.Text))
        show("reply.Scope.Text", lambda: txt(d2.Comments(1).Replies(1).Scope.Text))
        show("Replies(1).Replies.Add 二次回复",
             lambda: d2.Comments(1).Replies(1).Replies.Add(d2.Paragraphs(1).Range, "第二条回复"))
        show("二次回复后 Replies(1).Replies.Count",
             lambda: d2.Comments(1).Replies(1).Replies.Count)
        for i in (1, 2, 3):
            show("Comments(%d).Range.Text" % i,
                 lambda i=i: txt(d2.Comments(i).Range.Text))
        close(d2)

        # ── 场景 3：解决状态 Done / Resolved ────────────────────────
        print("\n=== 3. 解决状态：哪个属性能写、写后读回 ===")
        d3 = newdoc()
        c3 = d3.Comments.Add(d3.Paragraphs(1).Range, "待解决批注")
        show("初始 Done", lambda: c3.Done)
        show("设 c.Done = True", lambda: setattr(c3, "Done", True))
        show("写后 c.Done 读回", lambda: c3.Done)
        show("写后 d3.Comments(1).Done 读回", lambda: d3.Comments(1).Done)
        show("Resolved 是否可写", lambda: setattr(c3, "Resolved", True))
        show("写后 Resolved 读回", lambda: c3.Resolved)
        show("解决后 Comments.Count", lambda: d3.Comments.Count)
        show("解决后批注文本", lambda: txt(d3.Comments(1).Range.Text))
        close(d3)

        # ── 场景 4：修订 TrackRevisions ────────────────────────────
        print("\n=== 4. 修订：TrackRevisions 打开后写正文 ===")
        d4 = newdoc()
        show("初始 TrackRevisions", lambda: d4.TrackRevisions)
        show("初始 Revisions.Count", lambda: d4.Revisions.Count)
        d4.TrackRevisions = True
        show("打开后 TrackRevisions", lambda: d4.TrackRevisions)
        d4.Paragraphs(1).Range.Text = "改后的第一段\r"
        show("改 1 段后 Revisions.Count", lambda: d4.Revisions.Count)
        show("改 1 段后 Paragraphs.Count", lambda: d4.Paragraphs.Count)
        show("第 1 段当前文本", lambda: txt(d4.Paragraphs(1).Range.Text))
        for i in (1, 2, 3):
            show("Rev(%d).Type / Range.Text" % i,
                 lambda i=i: "type=%s text=%s" % (d4.Revisions(i).Type, txt(d4.Revisions(i).Range.Text)))
        d4.Paragraphs(2).Range.Text = "改后的第二段\r"
        show("再改 1 段后 Revisions.Count", lambda: d4.Revisions.Count)
        close(d4)

        # ── 场景 5：Accept / Reject 逐条与 AcceptAll / RejectAll ────
        print("\n=== 5. Accept / Reject 的行为 ===")
        d5 = newdoc()
        d5.TrackRevisions = True
        d5.Paragraphs(1).Range.Text = "A 改第一段\r"
        show("改后 Revisions.Count", lambda: d5.Revisions.Count)
        show("改后段落文本（带修订显示）", lambda: txt(d5.Paragraphs(1).Range.Text))
        show("Rev(1).Accept()", lambda: d5.Revisions(1).Accept())
        show("Accept 后 Revisions.Count", lambda: d5.Revisions.Count)
        show("Accept 后段落文本", lambda: txt(d5.Paragraphs(1).Range.Text))
        close(d5)

        d6 = newdoc()
        d6.TrackRevisions = True
        d6.Paragraphs(1).Range.Text = "B 改第一段\r"
        show("改后 Revisions.Count", lambda: d6.Revisions.Count)
        show("Rev(1).Reject()", lambda: d6.Revisions(1).Reject())
        show("Reject 后 Revisions.Count", lambda: d6.Revisions.Count)
        show("Reject 后段落文本", lambda: txt(d6.Paragraphs(1).Range.Text))
        close(d6)

        d7 = newdoc()
        d7.TrackRevisions = True
        d7.Paragraphs(1).Range.Text = "C 改第一段\r"
        d7.Paragraphs(2).Range.Text = "C 改第二段\r"
        show("两处改动后 Revisions.Count", lambda: d7.Revisions.Count)
        show("Revisions.AcceptAll()", lambda: d7.Revisions.AcceptAll())
        show("AcceptAll 后 Revisions.Count", lambda: d7.Revisions.Count)
        show("AcceptAll 后第 1 段", lambda: txt(d7.Paragraphs(1).Range.Text))
        show("AcceptAll 后第 2 段", lambda: txt(d7.Paragraphs(2).Range.Text))
        close(d7)

        d8 = newdoc()
        d8.TrackRevisions = True
        d8.Paragraphs(1).Range.Text = "D 改第一段\r"
        show("改后 Revisions.Count", lambda: d8.Revisions.Count)
        show("Revisions.RejectAll()", lambda: d8.Revisions.RejectAll())
        show("RejectAll 后 Revisions.Count", lambda: d8.Revisions.Count)
        show("RejectAll 后第 1 段", lambda: txt(d8.Paragraphs(1).Range.Text))
        close(d8)

        # ── 场景 6：批注 id 稳定性 ─────────────────────────────────
        print("\n=== 6. 批注 id 稳定性（删前一条后 Index/Id 会不会漂）===")
        d9 = newdoc()
        d9.Comments.Add(d9.Paragraphs(1).Range, "批注一")
        d9.Comments.Add(d9.Paragraphs(2).Range, "批注二")
        show("两条时 Index", lambda: [d9.Comments(i).Index for i in (1, 2)])
        show("两条时 Id", lambda: [str(d9.Comments(i).Id) for i in (1, 2)])
        show("删第 1 条", lambda: d9.Comments(1).Delete())
        show("删后 Comments.Count", lambda: d9.Comments.Count)
        show("删后剩余 Index / 文本",
             lambda: "%s / %s" % (d9.Comments(1).Index, txt(d9.Comments(1).Range.Text)))
        show("删后剩余 Id", lambda: str(d9.Comments(1).Id))
        close(d9)

        print("\n探测结束（每个场景均已 Close，随后 Quit）")
    finally:
        if app is not None:
            try:
                app.Quit(0)
            except Exception as exc:
                print("  quit failed:", str(exc)[:120])
        pythoncom.CoUninitialize()


if __name__ == "__main__":
    main()
