# -*- coding: utf-8 -*-
"""ADR-046 真机夹具自检：按 verify_word_ops.py 场景 19 **完全相同的顺序**造文档。

探针二里在插分节符之后调 doc.Fields.Add 把分节符吃掉、Sections.Count 从 2 退回 1；
这轮把域放在分节之前，确认夹具能同时留下 2 节 + 3 个域 + 脚注/尾注/修订/属性/样式。
纯 COM 只读探测，不碰加载项，不碰用户文档。
"""
from __future__ import annotations

import sys

import pythoncom
import win32com.client as win32

sys.stdout.reconfigure(encoding="utf-8")

app = None


def txt(v):
    return repr(str(v))[:90]


def main():
    global app
    pythoncom.CoInitialize()
    doc = None
    try:
        app = win32.DispatchEx("Word.Application")
        app.Visible = False
        app.DisplayAlerts = 0
        doc = app.Documents.Add()
        doc.Content.Text = "第一段：标题\r第二段：正文内容\r第三段：结尾"
        doc.Paragraphs(1).Style = doc.Styles(-2)
        doc.Paragraphs(2).Style = doc.Styles(-1)
        doc.Paragraphs(3).Style = doc.Styles(-3)

        doc.Footnotes.Add(doc.Paragraphs(2).Range, "", "脚注内容 A")
        doc.Endnotes.Add(doc.Paragraphs(3).Range, "", "尾注内容 B")
        doc.TrackRevisions = True
        doc.Paragraphs(2).Range.InsertAfter("（修订插入）")
        doc.TrackRevisions = False
        doc.Fields.Add(doc.Paragraphs(1).Range, 31)
        doc.BuiltInDocumentProperties("Title").Value = "分类读验收"
        doc.BuiltInDocumentProperties("Author").Value = "验收作者"
        doc.CustomDocumentProperties.Add("ProbeKey", False, 4, "自定义值 A")
        doc.CustomDocumentProperties.Add("ProbeKey2", False, 4, "自定义值 B")

        end = int(doc.Content.End)
        doc.Range(end - 1, end - 1).InsertBreak(2)
        doc.Sections(2).PageSetup.LeftMargin = 90
        hf2 = doc.Sections(2).Headers(1)
        hf2.LinkToPrevious = False
        hf2.Range.Text = "第二节页眉"
        ff2 = doc.Sections(2).Footers(1)
        ff2.LinkToPrevious = False
        ff2.Range.Text = "第二节页脚"
        hf2.Range.Fields.Add(hf2.Range, 33)
        ff2.Range.Fields.Add(ff2.Range, 26)

        print("Sections.Count          =", doc.Sections.Count)
        print("Paragraphs.Count        =", doc.Paragraphs.Count)
        print("doc.Fields.Count        =", doc.Fields.Count)
        print("StoryRanges.Count       =", doc.StoryRanges.Count)
        # StoryRanges 按 WdStoryType 稀疏索引，只能用 IEnumVARIANT 枚举 + NextStoryRange 链
        codes = []
        for story in doc.StoryRanges:
            cur = story
            hops = 0
            while cur is not None and hops < 10:
                for i in range(1, int(cur.Fields.Count) + 1):
                    codes.append((int(cur.StoryType), str(cur.Fields(i).Code.Text).strip()))
                cur = cur.NextStoryRange
                hops += 1
        print("跨 story 域             =", codes)
        print("Revisions.Count         =", doc.Revisions.Count,
              txt(doc.Revisions(1).Range.Text))
        print("Footnotes/Endnotes      =", doc.Footnotes.Count, doc.Endnotes.Count,
              txt(doc.Footnotes(1).Range.Text), txt(doc.Endnotes(1).Range.Text))
        print("BuiltIn Title / Author  =", txt(doc.BuiltInDocumentProperties("Title").Value),
              txt(doc.BuiltInDocumentProperties("Author").Value))
        print("Custom                  =",
              [(str(p.Name), txt(p.Value)) for p in doc.CustomDocumentProperties])
        used = []
        for i in range(1, int(doc.Paragraphs.Count) + 1):
            n = str(doc.Paragraphs(i).Style.NameLocal)
            if n not in used:
                used.append(n)
        print("用到的样式（去重）       =", used, " 内置总数 =", doc.Styles.Count)
        for i in range(1, int(doc.Sections.Count) + 1):
            s = doc.Sections(i)
            print("  节 %d  L=%.2f header=%s footer=%s link=%s" % (
                i, float(s.PageSetup.LeftMargin),
                txt(s.Headers(1).Range.Text), txt(s.Footers(1).Range.Text),
                s.Headers(1).LinkToPrevious))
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
