# -*- coding: utf-8 -*-
"""第二轮：修订开关的持久性/读回影响、逐条 Reject 破坏性、批注 Done/回复层级定位（ADR-041 证据）。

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
        print("  %-54s %s" % (label, fn()))
    except Exception as exc:
        print("  %-54s !! %s" % (label, str(exc)[:230]))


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

        # ── A. TrackRevisions 是文档级持久开关吗 + 读回是否含被删文字 ──
        print("\n=== A. 修订开关与 Range.Text 读回 ===")
        a = newdoc()
        show("初始 TrackRevisions", lambda: a.TrackRevisions)
        show("初始 ShowRevisions", lambda: a.ShowRevisions)
        a.TrackRevisions = True
        a.Paragraphs(1).Range.Text = "新版第一段\r"
        show("改后 Revisions.Count", lambda: a.Revisions.Count)
        show("改后 Paragraphs.Count", lambda: a.Paragraphs.Count)
        show("改后 paras()", lambda: paras(a))
        show("改后 ShowRevisions", lambda: a.ShowRevisions)
        show("设 ShowRevisions=False", lambda: setattr(a, "ShowRevisions", False))
        show("关显示后 paras()", lambda: paras(a))
        show("关显示后 Revisions.Count", lambda: a.Revisions.Count)
        show("AcceptAll 后 TrackRevisions 还是 True 吗", lambda: (a.Revisions.AcceptAll(), a.TrackRevisions)[1])
        show("AcceptAll 后 paras()", lambda: paras(a))
        show("AcceptAll 后 Revisions.Count", lambda: a.Revisions.Count)
        close(a)

        # ── B. 多次改动，Revisions.Count 的规律 ──
        print("\n=== B. 多次改动与 Revisions.Count ===")
        b = newdoc()
        b.TrackRevisions = True
        show("改第 1 段后 count", lambda: (setattr(b.Paragraphs(1).Range, "Text", "X1\r"), b.Revisions.Count)[1])
        show("改第 2 段后 count", lambda: (setattr(b.Paragraphs(2).Range, "Text", "X2\r"), b.Revisions.Count)[1])
        show("改第 3 段后 count", lambda: (setattr(b.Paragraphs(3).Range, "Text", "X3\r"), b.Revisions.Count)[1])
        show("三次改动后全部 Type/Text",
             lambda: [(b.Revisions(i).Type, txt(b.Revisions(i).Range.Text))
                      for i in range(1, int(b.Revisions.Count) + 1)])
        show("三次改动后 paras()", lambda: paras(b))
        close(b)

        # ── C. 逐条 Reject 的破坏性（干净文档重演）──
        print("\n=== C. 逐条 Accept/Reject 是否会写坏文档 ===")
        c = newdoc()
        c.TrackRevisions = True
        c.Paragraphs(1).Range.Text = "改动A\r"
        show("改后 count / paras", lambda: "%s / %s" % (c.Revisions.Count, paras(c)))
        show("Rev(1).Type", lambda: c.Revisions(1).Type)
        show("Rev(2).Type", lambda: c.Revisions(2).Type)
        show("Rev(1).Reject()", lambda: c.Revisions(1).Reject())
        show("逐条 Reject 后 count / paras", lambda: "%s / %s" % (c.Revisions.Count, paras(c)))
        close(c)

        c2 = newdoc()
        c2.TrackRevisions = True
        c2.Paragraphs(1).Range.Text = "改动B\r"
        show("改后 count", lambda: c2.Revisions.Count)
        show("Rev(2).Reject()（先拒删除）", lambda: c2.Revisions(2).Reject())
        show("拒删除后 count / paras", lambda: "%s / %s" % (c2.Revisions.Count, paras(c2)))
        close(c2)

        # ── D. 批注 Done 用集合索引读写、reply 的 Done 与 Ancestor ──
        print("\n=== D. Done 与回复链定位（用集合索引，不用 Add 返回值）===")
        d = newdoc()
        d.Comments.Add(d.Paragraphs(1).Range, "主批注")
        d.Comments(1).Replies.Add(d.Paragraphs(1).Range, "回复一")
        show("Comments.Count", lambda: d.Comments.Count)
        show("各条 Index/Done/Scope/Ancestor",
             lambda: [(d.Comments(i).Index, d.Comments(i).Done,
                       txt(d.Comments(i).Scope.Text)[:14],
                       None if d.Comments(i).Ancestor is None else txt(d.Comments(i).Ancestor.Range.Text))
                      for i in (1, 2)])
        show("主批注 Replies.Count", lambda: d.Comments(1).Replies.Count)
        show("回复条 Replies.Count", lambda: d.Comments(2).Replies.Count)
        show("设 Comments(1).Done=True", lambda: setattr(d.Comments(1), "Done", True))
        show("写后各条 Done", lambda: [d.Comments(i).Done for i in (1, 2)])
        show("设 Comments(2).Done=True", lambda: setattr(d.Comments(2), "Done", True))
        show("写后各条 Done", lambda: [d.Comments(i).Done for i in (1, 2)])
        show("解决后 Comments.Count（会不会被隐藏）", lambda: d.Comments.Count)
        show("解决后文本", lambda: [txt(d.Comments(i).Range.Text) for i in (1, 2)])
        close(d)

        # ── E. 主批注删除后回复会不会一起没 ──
        print("\n=== E. 删主批注，Replies 会怎样 ===")
        e = newdoc()
        e.Comments.Add(e.Paragraphs(1).Range, "主")
        e.Comments(1).Replies.Add(e.Paragraphs(1).Range, "从")
        show("删前 Comments.Count / 文本",
             lambda: "%s / %s" % (e.Comments.Count, [txt(e.Comments(i).Range.Text) for i in (1, 2)]))
        show("Comments(1).Delete()", lambda: e.Comments(1).Delete())
        show("删后 Comments.Count / 文本",
             lambda: "%s / %s" % (e.Comments.Count,
                                  [txt(e.Comments(i).Range.Text) for i in range(1, int(e.Comments.Count) + 1)]))
        close(e)

        # ── F. 修订与批注互不干扰 ──
        print("\n=== F. TrackRevisions 下 Comments.Add 会不会产生修订 ===")
        f = newdoc()
        f.TrackRevisions = True
        show("加批注前 Revisions.Count", lambda: f.Revisions.Count)
        show("Comments.Add", lambda: f.Comments.Add(f.Paragraphs(1).Range, "修订模式下的批注"))
        show("加批注后 Revisions.Count", lambda: f.Revisions.Count)
        show("加批注后 Comments.Count", lambda: f.Comments.Count)
        close(f)

        # ── G. 无修订时 AcceptAll/RejectAll 是否安全 ──
        print("\n=== G. 零修订时 AcceptAll/RejectAll ===")
        g = newdoc()
        show("Revisions.Count", lambda: g.Revisions.Count)
        show("AcceptAll()", lambda: g.Revisions.AcceptAll())
        show("RejectAll()", lambda: g.Revisions.RejectAll())
        show("之后 paras()", lambda: paras(g))
        close(g)

        print("\n第二轮探测结束")
    finally:
        if app is not None:
            try:
                app.Quit(0)
            except Exception as exc:
                print("  quit failed:", str(exc)[:120])
        pythoncom.CoUninitialize()


if __name__ == "__main__":
    main()
