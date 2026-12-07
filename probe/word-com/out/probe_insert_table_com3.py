# -*- coding: utf-8 -*-
"""Word 文末插表 · 第三轮：最终判据（最后一张表 Range.End 距 Content.End == 1）定稿证据。

第二轮结论：
  * 锚点 Range(End-1,End-1).Information(12) 在文末已有表时是 0 → 漏判，不能用；
  * 判据 B（表数>0 且 Content.End - Tables(last).Range.End < 2）下连续插 3 张表各自独立 2x2；
  * 表格后有文字段落时差=9，旧写法本来就安全 → 不该无谓追加段落。
本轮钉死实现前最后的盲点：
  * 判据 B + values 连续插 3 张表，逐表逐格读回；
  * 表格后只有一个空段落（差=2）时旧写法是否安全；
  * 表格后有文字段落时判据 B 不追加段落，且新表独立；
  * 判据 B 打包进撤销单元，一次 doc.Undo() 全退且表数/正文/段数都回到任务前；
  * 追加段落产生的表格间段落（\r）是否是必要的分隔符。
"""
from __future__ import annotations

import pythoncom
import win32com.client as win32
import sys

sys.stdout.reconfigure(encoding="utf-8")

app = None


def show(label, fn):
    try:
        print("  %-60s %s" % (label, fn()))
    except Exception as exc:
        print("  %-60s !! %s" % (label, str(exc)[:230]))


def newdoc(text=None):
    doc = app.Documents.Add()
    if text is not None:
        doc.Content.Text = text
    return doc


def shape(doc):
    tables = []
    for i in range(1, int(doc.Tables.Count) + 1):
        t = doc.Tables(i)
        tables.append("%dx%d/%d" % (
            int(t.Rows.Count), int(t.Columns.Count), int(t.Range.Cells.Count)))
    return "tables=%s paras=%d end=%d" % (
        tables, int(doc.Paragraphs.Count), int(doc.Content.End))


def gap(doc):
    if int(doc.Tables.Count) == 0:
        return None
    return int(doc.Content.End) - int(doc.Tables(int(doc.Tables.Count)).Range.End)


def add_fixed(doc, rows, cols, values=None):
    """最终修法：最后一张表紧贴文档末尾 → 先追加段落，再用新 End-1 插表。"""
    need = gap(doc) is not None and gap(doc) < 2
    if need:
        doc.Content.InsertParagraphAfter()
    end = int(doc.Content.End)
    t = doc.Tables.Add(doc.Range(end - 1, end - 1), rows, cols)
    if values:
        for r in range(rows):
            for c in range(cols):
                t.Cell(r + 1, c + 1).Range.Text = values[r][c]
    return need, t


def add_old(doc, rows, cols, values=None):
    end = int(doc.Content.End)
    t = doc.Tables.Add(doc.Range(end - 1, end - 1), rows, cols)
    if values:
        for r in range(rows):
            for c in range(cols):
                t.Cell(r + 1, c + 1).Range.Text = values[r][c]
    return t


def cell(doc, ti, r, c):
    return str(doc.Tables(ti).Cell(r, c).Range.Text).rstrip("\r\a ")


def close(doc):
    try:
        doc.Close(SaveChanges=0)
    except Exception as exc:
        print("  close 异常:", str(exc)[:120])


def main():
    global app
    pythoncom.CoInitialize()
    try:
        app = win32.DispatchEx("Word.Application")
        app.Visible = False
        app.DisplayAlerts = 0
        print("Word", app.Version, "Visible =", app.Visible)

        # ── 1. 判据 B + values 连续 3 张表 ───────────────────────────
        print("\n=== 1. 判据 B + values：连续 3 张表逐格读回 ===")
        d = newdoc("开头一段")
        for i in range(1, 4):
            vals = [["T%dA" % i, "T%dB" % i], ["T%dC" % i, "T%dD" % i]]
            show("第 %d 张（追加? / 后形状）" % i, lambda i=i, vals=vals: (
                lambda res: (res[0], shape(d)))(add_fixed(d, 2, 2, vals)))
            show("  插完 gap", lambda: gap(d))
        show("表数 == 3?", lambda: int(d.Tables.Count) == 3)
        show("三张都 2x2?", lambda: all(
            int(d.Tables(i).Rows.Count) == 2 and int(d.Tables(i).Columns.Count) == 2
            for i in range(1, 4)))
        for i in range(1, 4):
            show("表 %d 四格" % i, lambda i=i: [
                cell(d, i, 1, 1), cell(d, i, 1, 2), cell(d, i, 2, 1), cell(d, i, 2, 2)])
        show("表间段落（第 8 段）", lambda: repr(str(d.Paragraphs(8).Range.Text)))
        close(d)

        # ── 2. 表格后只有一个空段落（差=2）时旧写法是否安全 ──────────
        print("\n=== 2. 表格后追加一个空段落：gap 与旧写法 ===")
        d = newdoc("第一段")
        add_old(d, 2, 2)
        show("初始 gap", lambda: gap(d))
        d.Content.InsertParagraphAfter()
        show("追加空段后 gap", lambda: gap(d))
        show("追加后形状", lambda: shape(d))
        show("旧写法再插 2x3", lambda: (add_old(d, 2, 3), shape(d))[1])
        show("表数 == 2 且第 1 张仍 2x2?", lambda:
             int(d.Tables.Count) == 2 and int(d.Tables(1).Rows.Count) == 2)
        close(d)

        # ── 3. 表格后有文字段落：判据 B 不该追加 ─────────────────────
        print("\n=== 3. 表格后有文字段落：判据 B 不追加，新表仍独立 ===")
        d = newdoc("第一段")
        add_old(d, 2, 2, [["A", "B"], ["C", "D"]])
        d.Content.InsertAfter("表格后的文字段落")
        show("gap（应 >2）", lambda: gap(d))
        before_paras = int(d.Paragraphs.Count)
        show("判据 B 插 3x2（追加?）", lambda: (add_fixed(d, 3, 2), shape(d))[0])
        show("表数 == 2 且表 1 仍 2x2?", lambda:
             int(d.Tables.Count) == 2 and int(d.Tables(1).Rows.Count) == 2)
        show("表 2 是 3x2?", lambda:
             int(d.Tables(2).Rows.Count) == 3 and int(d.Tables(2).Columns.Count) == 2)
        show("段数变化", lambda: "%d → %d" % (before_paras, int(d.Paragraphs.Count)))
        close(d)

        # ── 4. 判据 B + 撤销单元：一次 Undo 全退 ─────────────────────
        print("\n=== 4. 撤销单元：判据 B 插 2 张表，一次 Undo 全退 ===")
        d = newdoc("第一段\r第二段")
        before = (shape(d), [str(p.Range.Text) for p in d.Paragraphs])
        try:
            app.UndoRecord.StartCustomRecord("OfficeAI 写批探测")
            try:
                add_fixed(d, 2, 2, [["A", "B"], ["C", "D"]])
                add_fixed(d, 3, 2, [["E", "F"], ["G", "H"], ["I", "J"]])
            finally:
                app.UndoRecord.EndCustomRecord()
            show("打包后形状", lambda: shape(d))
            show("2 张表且 2x2 / 3x2?", lambda:
                 int(d.Tables.Count) == 2
                 and int(d.Tables(1).Rows.Count) == 2
                 and int(d.Tables(2).Rows.Count) == 3)
            show("表 2 (3,2) 文字", lambda: cell(d, 2, 3, 2))
            show("一次 Undo 返回", lambda: d.Undo())
            show("一次 Undo 后形状 == 任务前?", lambda: shape(d) == before[0])
            show("一次 Undo 后正文一致?", lambda:
                 [str(p.Range.Text) for p in d.Paragraphs] == before[1])
        except Exception as exc:
            print("  !! 失败:", str(exc)[:230])
        close(d)

        print("\n=== 探测结束 ===")
    finally:
        if app is not None:
            try:
                app.Quit(SaveChanges=0)
            except Exception as exc:
                print("Quit 异常:", exc)
        pythoncom.CoUninitialize()


if __name__ == "__main__":
    main()
