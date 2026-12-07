# -*- coding: utf-8 -*-
"""read_document 按类别读：Word COM 事实探测（ADR-046 的证据，只读 + 临时文档）。

不碰任何用户文档：开一个**新文档**，造出六类数据后逐类读回，跑完 Quit。
要钉死的「凭印象会写错」：
  * Revisions / Fields / Footnotes / Endnotes / Sections / Styles / BuiltInDocumentProperties
    这些集合在这个 COM 宿主下到底能不能遍历、Count 是多少、字段叫什么；
  * Styles 集合是不是几百个内建样式（全读会不会把预算撑爆）；
  * BuiltInDocumentProperties 按名字取 vs 遍历，未赋值的属性会不会抛异常；
  * 每类读一遍的耗时（决定要不要限条数）；
  * PAGE / NUMPAGES 域在未分页时 Result.Text 是不是 0（ADR-040 遗留，本轮只记录不修）。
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
wdCollapseEnd = 0


def show(label, fn):
    t0 = time.time()
    try:
        value = fn()
        print("  %-44s %s   [%.1f ms]" % (label, value, (time.time() - t0) * 1000))
    except Exception as exc:
        print("  %-44s !! %s   [%.1f ms]" % (label, str(exc)[:220], (time.time() - t0) * 1000))


def txt(s):
    return repr(str(s))[:120]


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

        # 样式：给三段分别套不同段落样式。内置样式用 WdBuiltinStyle 索引，
        # 不用英文名——中文 Word 里 "Heading 1" 会报「集合所要求的成员不存在」。
        show("Styles(-2).NameLocal", lambda: str(doc.Styles(wdStyleHeading1).NameLocal))
        doc.Paragraphs(1).Style = doc.Styles(wdStyleHeading1)
        doc.Paragraphs(2).Style = doc.Styles(wdStyleNormal)
        doc.Paragraphs(3).Style = doc.Styles(wdStyleHeading2)

        # 分节：在最后插入下一页分节符
        tail = doc.Content
        tail.Collapse(wdCollapseEnd)
        tail.InsertBreak(wdSectionBreakNextPage)
        doc.Paragraphs.Last.Range.Text = "第二节：页眉页脚测试"
        doc.Sections(2).PageSetup.LeftMargin = 90
        doc.Sections(2).Headers(1).LinkToPrevious = False
        doc.Sections(2).Headers(1).Range.Text = "第二节页眉"
        doc.Sections(2).Footers(1).LinkToPrevious = False
        doc.Sections(2).Footers(1).Range.Text = "第二节页脚"

        # 域：正文里插 DATE，页脚里插 PAGE / NUMPAGES
        show("Fields.Add(DATE) 正文", lambda: doc.Fields.Add(doc.Paragraphs(3).Range, wdFieldDate).Code.Text)
        show("Fields.Add(PAGE) 页脚", lambda: doc.Fields.Add(doc.Sections(2).Footers(1).Range, wdFieldPage).Code.Text)
        show("Fields.Add(NUMPAGES) 页脚", lambda: doc.Fields.Add(doc.Sections(2).Footers(1).Range, wdFieldNumPages).Code.Text)

        # 脚注 / 尾注
        show("Footnotes.Add", lambda: doc.Footnotes.Add(doc.Paragraphs(2).Range, "", "脚注内容 A").Index)
        show("Endnotes.Add", lambda: doc.Endnotes.Add(doc.Paragraphs(3).Range, "", "尾注内容 B").Index)

        # 修订：临时打开 TrackRevisions 造一条插入修订，然后关回去
        doc.TrackRevisions = True
        doc.Paragraphs(2).Range.InsertAfter("（修订插入）")
        doc.TrackRevisions = False

        # 文档属性
        show("BuiltInDocumentProperties(Title).Value 设值",
             lambda: setattr(doc.BuiltInDocumentProperties("Title"), "Value", "探测用标题"))
        show("BuiltInDocumentProperties(Author).Value 设值",
             lambda: setattr(doc.BuiltInDocumentProperties("Author"), "Value", "探测用作者"))
        show("CustomDocumentProperties.Add",
             lambda: doc.CustomDocumentProperties.Add("ProbeKey", False, 1, "探测用自定义值").Name)

        print("\n[1] 集合规模")
        show("doc.Revisions.Count", lambda: doc.Revisions.Count)
        show("doc.Fields.Count", lambda: doc.Fields.Count)
        show("doc.Footnotes.Count", lambda: doc.Footnotes.Count)
        show("doc.Endnotes.Count", lambda: doc.Endnotes.Count)
        show("doc.Sections.Count", lambda: doc.Sections.Count)
        show("doc.Paragraphs.Count", lambda: doc.Paragraphs.Count)
        show("doc.Styles.Count", lambda: doc.Styles.Count)
        show("doc.BuiltInDocumentProperties.Count", lambda: doc.BuiltInDocumentProperties.Count)
        show("doc.CustomDocumentProperties.Count", lambda: doc.CustomDocumentProperties.Count)
        show("doc.TablesOfContents.Count", lambda: doc.TablesOfContents.Count)
        show("doc.Bookmarks.Count", lambda: doc.Bookmarks.Count)

        print("\n[2] revisions 逐条")
        def read_revisions():
            out = []
            for i in range(1, int(doc.Revisions.Count) + 1):
                r = doc.Revisions(i)
                out.append((i, int(r.Type), str(r.Author), txt(r.Range.Text)))
            return out
        show("revisions", read_revisions)

        print("\n[3] fields 逐条")
        def read_fields():
            out = []
            for i in range(1, int(doc.Fields.Count) + 1):
                f = doc.Fields(i)
                out.append((i, int(f.Type), txt(f.Code.Text), txt(f.Result.Text)))
            return out
        show("fields", read_fields)

        print("\n[4] notes 逐条")
        show("footnotes", lambda: [(i, txt(doc.Footnotes(i).Range.Text))
                                  for i in range(1, int(doc.Footnotes.Count) + 1)])
        show("endnotes", lambda: [(i, txt(doc.Endnotes(i).Range.Text))
                                 for i in range(1, int(doc.Endnotes.Count) + 1)])

        print("\n[5] properties 按名字取 / 遍历")
        show("按名字取 Title", lambda: txt(doc.BuiltInDocumentProperties("Title").Value))
        show("按名字取 Author", lambda: txt(doc.BuiltInDocumentProperties("Author").Value))
        show("按名字取 Subject（未赋值）", lambda: txt(doc.BuiltInDocumentProperties("Subject").Value))
        show("按名字取 Last author", lambda: txt(doc.BuiltInDocumentProperties("Last author").Value))
        show("按名字取 Revision number", lambda: txt(doc.BuiltInDocumentProperties("Revision number").Value))
        show("按名字取 Number of pages", lambda: txt(doc.BuiltInDocumentProperties("Number of pages").Value))
        show("按名字取不存在的名字", lambda: txt(doc.BuiltInDocumentProperties("NoSuchProp").Value))

        def walk_props():
            out = []
            for p in doc.BuiltInDocumentProperties:
                try:
                    out.append((str(p.Name), txt(p.Value)))
                except Exception as exc:
                    out.append((str(p.Name), "!! " + str(exc)[:60]))
            return out[:12]
        show("遍历 BuiltIn（前 12）", walk_props)

        def walk_custom():
            return [(str(p.Name), txt(p.Value)) for p in doc.CustomDocumentProperties]
        show("遍历 Custom", walk_custom)

        print("\n[6] styles")
        show("styles 总数", lambda: doc.Styles.Count)

        def used_styles():
            seen = []
            for i in range(1, int(doc.Paragraphs.Count) + 1):
                s = doc.Paragraphs(i).Style
                name = str(s.NameLocal)
                if name not in seen:
                    seen.append(name)
            return seen
        show("文档实际用到的段落样式", used_styles)

        def style_shape(name):
            s = doc.Styles(name)
            return (str(s.NameLocal), int(s.Type), bool(s.BuiltIn),
                    str(s.Font.Name), float(s.Font.Size), int(s.ParagraphFormat.Alignment))
        show("-2(标题1) 形状", lambda: style_shape(wdStyleHeading1))
        show("-1(正文) 形状", lambda: style_shape(wdStyleNormal))
        show("正文样式 Font.Size 直接读", lambda: float(doc.Paragraphs(2).Range.Font.Size))

        def walk_styles():
            n = 0
            for s in doc.Styles:
                n += 1
                if n <= 5:
                    _ = (str(s.NameLocal), int(s.Type))
            return n
        show("遍历整个 Styles 集合", walk_styles)

        print("\n[7] sections 逐节")
        def read_sections():
            out = []
            for i in range(1, int(doc.Sections.Count) + 1):
                sec = doc.Sections(i)
                ps = sec.PageSetup
                out.append((i, float(ps.PageWidth), float(ps.PageHeight),
                            float(ps.LeftMargin), float(ps.TopMargin),
                            int(ps.Orientation), int(ps.PaperSize),
                            txt(sec.Headers(1).Range.Text), txt(sec.Footers(1).Range.Text)))
            return out
        show("sections", read_sections)

        print("\n[8] 未分页时域结果（ADR-040 遗留，只记录）")
        show("doc.Fields 逐条 Result", read_fields)
        show("doc.ComputeStatistics(2) pages", lambda: doc.ComputeStatistics(2))
        show("doc.Repaginate()", lambda: doc.Repaginate())
        show("Repaginate 后 Fields 逐条 Result", read_fields)
        show("Repaginate 后 ComputeStatistics(2)", lambda: doc.ComputeStatistics(2))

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
