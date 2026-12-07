# -*- coding: utf-8 -*-
"""ADR-046：StoryRanges 到底怎么遍历。

探针三撞到：StoryRanges.Count=13，但 StoryRanges(i) 按 1..13 取会报
「集合所要求的成员不存在」——它是按 **WdStoryType 枚举值**索引的稀疏集合，
不是 1-based 连续集合。这轮钉死正确的枚举方式与 C# 动态调用的可用写法。
"""
from __future__ import annotations

import sys

import pythoncom
import win32com.client as win32

sys.stdout.reconfigure(encoding="utf-8")

app = None
wdFieldPage = 33
wdFieldNumPages = 26
wdFieldDate = 31


def show(label, fn):
    try:
        print("  %-50s %s" % (label, fn()))
    except Exception as exc:
        print("  %-50s !! %s" % (label, str(exc)[:180]))


def main():
    global app
    pythoncom.CoInitialize()
    doc = None
    try:
        app = win32.DispatchEx("Word.Application")
        app.Visible = False
        app.DisplayAlerts = 0
        doc = app.Documents.Add()
        doc.Content.Text = "第一段\r第二段\r第三段"
        doc.Fields.Add(doc.Paragraphs(1).Range, wdFieldDate)
        end = int(doc.Content.End)
        doc.Range(end - 1, end - 1).InsertBreak(2)
        hf = doc.Sections(2).Headers(1)
        hf.LinkToPrevious = False
        hf.Range.Fields.Add(hf.Range, wdFieldPage)
        ff = doc.Sections(2).Footers(1)
        ff.LinkToPrevious = False
        ff.Range.Fields.Add(ff.Range, wdFieldNumPages)

        print("[1] 集合规模与稀疏索引")
        show("StoryRanges.Count", lambda: doc.StoryRanges.Count)
        show("doc.Fields.Count", lambda: doc.Fields.Count)
        for i in list(range(1, 6)) + [7, 9, 12, 13, 15, 16, 17]:
            show("StoryRanges(%d)" % i,
                 lambda i=i: (int(doc.StoryRanges(i).StoryType),
                              int(doc.StoryRanges(i).Fields.Count)))

        print("\n[2] for .. in 枚举（pywin32 走 IEnumVARIANT）")
        def walk_enum():
            out = []
            for sr in doc.StoryRanges:
                out.append((int(sr.StoryType), int(sr.Fields.Count)))
                nxt = sr.NextStoryRange
                hops = 0
                while nxt is not None and hops < 10:
                    out.append(("next:%d" % int(nxt.StoryType), int(nxt.Fields.Count)))
                    nxt = nxt.NextStoryRange
                    hops += 1
            return out
        show("枚举 + NextStoryRange 链", walk_enum)

        print("\n[3] 按 WdStoryType 常量逐个取（稀疏键）")
        keys = [1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11, 12, 13, 14, 15, 16, 17]
        def walk_keys():
            out = []
            for k in keys:
                try:
                    sr = doc.StoryRanges(k)
                    out.append((k, int(sr.StoryType), int(sr.Fields.Count)))
                except Exception:
                    continue
            return out
        show("可用键与各自域数", walk_keys)

        print("\n[4] 域汇总（两种遍历结果是否一致）")
        def by_enum():
            out = []
            for sr in doc.StoryRanges:
                cur = sr
                while cur is not None:
                    for i in range(1, int(cur.Fields.Count) + 1):
                        out.append((int(cur.StoryType), str(cur.Fields(i).Code.Text).strip()))
                    cur = cur.NextStoryRange
            return out
        show("枚举汇总", by_enum)

        def by_keys():
            out = []
            for k in keys:
                try:
                    cur = doc.StoryRanges(k)
                except Exception:
                    continue
                while cur is not None:
                    for i in range(1, int(cur.Fields.Count) + 1):
                        out.append((int(cur.StoryType), str(cur.Fields(i).Code.Text).strip()))
                    cur = cur.NextStoryRange
            return out
        show("常量键汇总", by_keys)

        print("\n[5] 页眉/页脚 story 的 NextStoryRange 链（多节时）")
        def header_chain():
            out = []
            sr = doc.StoryRanges(7)
            hops = 0
            while sr is not None and hops < 10:
                out.append((int(sr.StoryType), int(sr.Fields.Count), repr(str(sr.Text))[:60]))
                sr = sr.NextStoryRange
                hops += 1
            return out
        show("StoryRanges(7) 链", header_chain)

    finally:
        if doc is not None:
            try:
                doc.Close(0)
            except Exception as exc:
                print("  close failed:", str(exc)[:120])
        if app is not None:
            try:
                app.Quit()
            except Exception as exc:
                print("  quit failed:", str(exc)[:120])


if __name__ == "__main__":
    main()
