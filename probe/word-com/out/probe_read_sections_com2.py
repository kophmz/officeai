# -*- coding: utf-8 -*-
"""read_document 按类别读：第二轮 COM 探测（ADR-046 证据）。

第一轮两处构造错误（分节符被末段覆盖、页眉域用 doc.Fields.Add 报「集合所要求的成员不存在」），
这轮按 ADR-040 已验过的写法重造，专门钉死：
  * doc.Fields 是否包含页眉/页脚 story 里的域（决定 fields 类别要遍历 StoryRanges 还是只主文档）；
  * 分节后 Sections / PageSetup / 各节页眉页脚的真值；
  * CustomDocumentProperties.Add 的正确签名与读回；
  * BuiltInDocumentProperties 按**白名单**取值是否稳定（全量遍历有属性抛异常、133ms）；
  * Styles 只取「文档实际用到」的样式（全量 373 个要 696ms）；
  * Revisions / Footnotes / Endnotes 逐条字段与耗时。
"""
from __future__ import annotations

import sys
import time

import pythoncom
import win32com.client as win32

sys.stdout.reconfigure(encoding="utf-8")

app = None

wdFieldPage = 33
wdFieldNumPages = 26
wdFieldDate = 31
wdSectionBreakNextPage = 2
wdStyleNormal = -1
wdStyleHeading1 = -2
wdStyleHeading2 = -3
wdHeaderFooterPrimary = 1
wdCollapseEnd = 0
wdMainTextStory = 1
msoPropertyTypeString = 4

# 内置属性白名单：避开 Last print date / Last save time 这类未赋值即抛异常的属性
BUILTIN = ["Title", "Subject", "Author", "Keywords", "Comments", "Template",
           "Last author", "Revision number", "Application name",
           "Creation date", "Number of pages", "Number of words", "Number of characters"]


def show(label, fn):
    t0 = time.time()
    try:
        value = fn()
        print("  %-46s %s   [%.1f ms]" % (label, value, (time.time() - t0) * 1000))
    except Exception as exc:
        print("  %-46s !! %s   [%.1f ms]" % (label, str(exc)[:200], (time.time() - t0) * 1000))


def txt(s):
    return repr(str(s))[:100]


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
        doc.Paragraphs(1).Style = doc.Styles(wdStyleHeading1)
        doc.Paragraphs(2).Style = doc.Styles(wdStyleNormal)
        doc.Paragraphs(3).Style = doc.Styles(wdStyleHeading2)

        # 分节符：按 ADR-040 已验写法，在 End-1 插，插完再写第 2 节内容
        end = int(doc.Content.End)
        doc.Range(end - 1, end - 1).InsertBreak(wdSectionBreakNextPage)
        show("插分节后 Sections.Count", lambda: doc.Sections.Count)
        doc.Sections(2).PageSetup.LeftMargin = 90
        doc.Sections(2).Headers(wdHeaderFooterPrimary).LinkToPrevious = False
        doc.Sections(2).Footers(wdHeaderFooterPrimary).LinkToPrevious = False
        show("第 2 节页眉写文字", lambda: (
            setattr(doc.Sections(2).Headers(wdHeaderFooterPrimary).Range, "Text", "第二节页眉 "),
            txt(doc.Sections(2).Headers(wdHeaderFooterPrimary).Range.Text))[1])
        show("第 2 节页脚写文字", lambda: (
            setattr(doc.Sections(2).Footers(wdHeaderFooterPrimary).Range, "Text", "第 "),
            txt(doc.Sections(2).Footers(wdHeaderFooterPrimary).Range.Text))[1])

        # 页眉域：用 HeaderFooter.Range.Fields.Add，不是 doc.Fields.Add
        hh = doc.Sections(2).Headers(wdHeaderFooterPrimary)
        show("页眉 Range.Fields.Add(PAGE)", lambda: (
            hh.Range.Fields.Add(hh.Range, wdFieldPage).Code.Text,
            txt(doc.Sections(2).Headers(wdHeaderFooterPrimary).Range.Text))[1])
        ff = doc.Sections(2).Footers(wdHeaderFooterPrimary)
        fr = ff.Range
        fr.Collapse(wdCollapseEnd)
        show("页脚 Range.Fields.Add(NUMPAGES)", lambda: (
            ff.Range.Fields.Add(fr, wdFieldNumPages).Code.Text,
            txt(ff.Range.Text))[1])
        show("正文 Fields.Add(DATE)", lambda: doc.Fields.Add(doc.Paragraphs(3).Range, wdFieldDate).Code.Text)

        show("Footnotes.Add", lambda: doc.Footnotes.Add(doc.Paragraphs(2).Range, "", "脚注内容 A").Index)
        show("Endnotes.Add", lambda: doc.Endnotes.Add(doc.Paragraphs(3).Range, "", "尾注内容 B").Index)

        doc.TrackRevisions = True
        doc.Paragraphs(2).Range.InsertAfter("（修订插入）")
        doc.TrackRevisions = False

        show("BuiltIn(Title) 设值", lambda: setattr(doc.BuiltInDocumentProperties("Title"), "Value", "探测用标题"))
        show("BuiltIn(Author) 设值", lambda: setattr(doc.BuiltInDocumentProperties("Author"), "Value", "探测用作者"))
        show("Custom.Add 正确签名", lambda: doc.CustomDocumentProperties.Add(
            "ProbeKey", False, msoPropertyTypeString, "探测用自定义值").Name)
        show("Custom.Add 第二个", lambda: doc.CustomDocumentProperties.Add(
            "ProbeNum", False, 1, 42).Name)

        print("\n[1] 域：doc.Fields 是否含页眉/页脚 story")
        show("doc.Fields.Count", lambda: doc.Fields.Count)
        show("doc.Fields 逐条", lambda: [
            (i, int(doc.Fields(i).Type), txt(doc.Fields(i).Code.Text))
            for i in range(1, int(doc.Fields.Count) + 1)])
        show("StoryRanges.Count", lambda: doc.StoryRanges.Count)

        def walk_stories():
            out = []
            for sr in doc.StoryRanges:
                out.append((int(sr.StoryType), int(sr.Fields.Count), txt(sr.Text)[:60]))
                nxt = sr.NextStoryRange
                hops = 0
                while nxt is not None and hops < 10:
                    out.append(("next:%d" % int(nxt.StoryType), int(nxt.Fields.Count), txt(nxt.Text)[:60]))
                    nxt = nxt.NextStoryRange
                    hops += 1
            return out
        show("StoryRanges 逐 story（含 NextStoryRange 链）", walk_stories)

        def all_fields():
            out = []
            for sr in doc.StoryRanges:
                cur = sr
                while cur is not None:
                    for i in range(1, int(cur.Fields.Count) + 1):
                        f = cur.Fields(i)
                        out.append((int(cur.StoryType), int(f.Type), txt(f.Code.Text), txt(f.Result.Text)))
                    cur = cur.NextStoryRange
            return out
        show("跨 story 汇总域", all_fields)

        print("\n[2] 节")
        def sections():
            out = []
            for i in range(1, int(doc.Sections.Count) + 1):
                sec = doc.Sections(i)
                ps = sec.PageSetup
                out.append((i, round(float(ps.LeftMargin), 1), round(float(ps.TopMargin), 1),
                            int(ps.Orientation), int(ps.PaperSize),
                            txt(sec.Headers(wdHeaderFooterPrimary).Range.Text),
                            txt(sec.Footers(wdHeaderFooterPrimary).Range.Text),
                            bool(sec.Headers(wdHeaderFooterPrimary).LinkToPrevious)))
            return out
        show("sections 逐节", sections)

        print("\n[3] 属性")
        def builtin_whitelist():
            out = []
            for name in BUILTIN:
                try:
                    out.append((name, txt(doc.BuiltInDocumentProperties(name).Value)))
                except Exception as exc:
                    out.append((name, "!! " + str(exc)[:50]))
            return out
        show("白名单逐个取值", builtin_whitelist)

        def custom():
            return [(str(p.Name), txt(p.Value)) for p in doc.CustomDocumentProperties]
        show("Custom 遍历", custom)
        show("Custom 按名取值", lambda: txt(doc.CustomDocumentProperties("ProbeKey").Value))
        show("BuiltIn 全量遍历耗时对照", lambda: sum(1 for _ in doc.BuiltInDocumentProperties))

        print("\n[4] 样式")
        def used_styles():
            seen = {}
            for i in range(1, int(doc.Paragraphs.Count) + 1):
                s = doc.Paragraphs(i).Style
                name = str(s.NameLocal)
                if name not in seen:
                    seen[name] = (int(s.Type), bool(s.BuiltIn), str(s.Font.Name),
                                  float(s.Font.Size), int(s.ParagraphFormat.Alignment))
            return seen
        show("文档实际用到的样式（去重）", used_styles)
        show("Styles 全量计数（不遍历）", lambda: doc.Styles.Count)

        print("\n[5] 修订 / 脚注 / 尾注")
        show("revisions", lambda: [
            (i, int(doc.Revisions(i).Type), str(doc.Revisions(i).Author), txt(doc.Revisions(i).Range.Text),
             txt(doc.Revisions(i).Date))
            for i in range(1, int(doc.Revisions.Count) + 1)])
        show("footnotes", lambda: [
            (i, int(doc.Footnotes(i).Index), txt(doc.Footnotes(i).Range.Text),
             txt(doc.Footnotes(i).Reference.Text))
            for i in range(1, int(doc.Footnotes.Count) + 1)])
        show("endnotes", lambda: [
            (i, int(doc.Endnotes(i).Index), txt(doc.Endnotes(i).Range.Text))
            for i in range(1, int(doc.Endnotes.Count) + 1)])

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
