# -*- coding: utf-8 -*-
"""Word 文末插表落点独立 COM 探测（ADR-039 遗留 → ADR-044 证据，只读 + 临时文档）。

不碰任何用户文档：每个场景开一个**新文档**，跑完 Quit。
要验的「凭印象会写错」：
  * 复现：文末已有表时 `doc.Range(Content.End-1, ...)` + Tables.Add 会落进上一张表内部；
  * 末段判据：`Paragraphs.Last.Range.Information(12)`（wdWithInTable）在纯文本 / 末尾有表时各是什么；
  * 候选修法 A：`doc.Content.InsertParagraphAfter()` 追加段落后，再用新 End-1 插表；
  * 候选修法 B：`doc.Range(Content.End, Content.End)`（不回退一格）；
  * 候选修法 C：先 Collapse(0) 到文末再插；
  * 候选修法 D：在最后一张表 `table.Range` 之后 `InsertParagraphAfter()`；
  * 条件式修法在「末尾没表」时是否完全等价于原写法（不多留空段、段数不变）；
  * 连续插 3 张表、带 values 的单元格文字、一次 doc.Undo() 能否全退；
  * 追加出来的段落是空段还是会被新表吃掉、`Paragraphs.Count` 的净变化。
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


def newdoc(text="第一段\r第二段"):
    doc = app.Documents.Add()
    if text:
        doc.Content.Text = text
    return doc


def shape(doc):
    tables = []
    for i in range(1, int(doc.Tables.Count) + 1):
        t = doc.Tables(i)
        try:
            tables.append("%dx%d/%dcells" % (
                int(t.Rows.Count), int(t.Columns.Count), int(t.Range.Cells.Count)))
        except Exception as exc:
            tables.append("ERR:%s" % str(exc)[:50])
    paras = []
    for i in range(1, int(doc.Paragraphs.Count) + 1):
        r = doc.Paragraphs(i).Range
        txt = str(r.Text).replace("\r", "\\r").replace("\x07", "\\a")
        try:
            in_tbl = int(r.Information(12))
        except Exception:
            in_tbl = "?"
        paras.append("%s[%s]" % (txt[:20], in_tbl))
    return "tables=%s paras=%d end=%d :: %s" % (
        tables, len(paras), int(doc.Content.End), " | ".join(paras))


def last_in_table(doc):
    return bool(doc.Paragraphs(doc.Paragraphs.Count).Range.Information(12))


def add_end_minus1(doc, rows, cols, values=None):
    end = int(doc.Content.End)
    t = doc.Tables.Add(doc.Range(end - 1, end - 1), rows, cols)
    if values:
        for r in range(rows):
            for c in range(cols):
                t.Cell(r + 1, c + 1).Range.Text = values[r][c]
    return t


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

        # ── 1. 基线：末尾只有文本，旧写法插一张表 ──────────────────
        print("\n=== 1. 基线（末尾纯文本，旧写法 End-1） ===")
        d = newdoc()
        show("插表前", lambda: shape(d))
        show("末段在表内?", lambda: last_in_table(d))
        show("插 2x3 后", lambda: (add_end_minus1(d, 2, 3), shape(d))[1])
        show("末段在表内?", lambda: last_in_table(d))
        close(d)

        # ── 2. 复现 bug：文末已有表，再插第二张 ────────────────────
        print("\n=== 2. 复现：文末已有表 → 旧写法再插一张 ===")
        d = newdoc()
        add_end_minus1(d, 2, 2, [["A", "B"], ["C", "D"]])
        show("第一张表后", lambda: shape(d))
        show("末段在表内?", lambda: last_in_table(d))
        show("第二张表 Add 返回", lambda: str(add_end_minus1(d, 3, 3))[:60])
        show("插第二张后（期望 tables 仍 1 = bug）", lambda: shape(d))
        close(d)

        # ── 3. 候选 A：先追加段落，再用新 End-1 ─────────────────────
        print("\n=== 3. 候选 A：Content.InsertParagraphAfter() 追加段落后插表 ===")
        d = newdoc()
        add_end_minus1(d, 2, 2, [["A", "B"], ["C", "D"]])
        show("第一张表后", lambda: shape(d))
        show("InsertParagraphAfter 后", lambda: (d.Content.InsertParagraphAfter(), shape(d))[1])
        show("追加后末段在表内?", lambda: last_in_table(d))
        show("新 End-1 插 3x3 后", lambda: (add_end_minus1(d, 3, 3), shape(d))[1])
        show("表 1 形状", lambda: "%dx%d" % (int(d.Tables(1).Rows.Count), int(d.Tables(1).Columns.Count)))
        show("表 2 形状", lambda: "%dx%d" % (int(d.Tables(2).Rows.Count), int(d.Tables(2).Columns.Count)))
        close(d)

        # ── 4. 候选 B：Range(End, End) 不回退一格 ───────────────────
        print("\n=== 4. 候选 B：doc.Range(Content.End, Content.End) ===")
        d = newdoc()
        add_end_minus1(d, 2, 2)
        show("第一张表后", lambda: shape(d))
        show("Range(End,End) 插 3x3 后", lambda: (
            d.Tables.Add(d.Range(int(d.Content.End), int(d.Content.End)), 3, 3), shape(d))[1])
        close(d)

        # ── 5. 候选 C：Collapse(0) 到文末 ───────────────────────────
        print("\n=== 5. 候选 C：Content.Collapse(0) 后插表 ===")
        d = newdoc()
        add_end_minus1(d, 2, 2)
        show("第一张表后", lambda: shape(d))

        def collapse_add(doc):
            r = doc.Content
            r.Collapse(0)
            return "%s" % str(doc.Tables.Add(r, 3, 3))[:40]

        show("Collapse(0) + Add", lambda: collapse_add(d))
        show("插后", lambda: shape(d))
        close(d)

        # ── 6. 候选 D：最后一张表 Range 之后插段落 ──────────────────
        print("\n=== 6. 候选 D：table.Range.InsertParagraphAfter() ===")
        d = newdoc()
        add_end_minus1(d, 2, 2)
        show("第一张表后", lambda: shape(d))
        show("table.Range.InsertParagraphAfter 后", lambda: (
            d.Tables(1).Range.InsertParagraphAfter(), shape(d))[1])
        show("末段在表内?", lambda: last_in_table(d))
        close(d)

        # ── 7. 条件式修法在「末尾没表」时是否零影响 ─────────────────
        print("\n=== 7. 条件式：末尾没表时不追加段落（应与基线完全一致） ===")
        d = newdoc()
        base = shape(d)
        show("基线", lambda: base)

        def conditional_add(doc, rows, cols):
            if last_in_table(doc):
                doc.Content.InsertParagraphAfter()
            return add_end_minus1(doc, rows, cols)

        show("条件式插 2x3 后", lambda: (conditional_add(d, 2, 3), shape(d))[1])
        close(d)

        # ── 8. 连续插 3 张表（条件式），读回每张形状与单元格 ────────
        print("\n=== 8. 连续 3 张表（条件式 + values） ===")
        d = newdoc("开头一段")

        def cond_values(doc, rows, cols, values):
            if last_in_table(doc):
                doc.Content.InsertParagraphAfter()
            return add_end_minus1(doc, rows, cols, values)

        for i in range(1, 4):
            show("插第 %d 张后" % i, lambda i=i: (
                cond_values(d, 2, 2, [["T%dA" % i, "T%dB" % i], ["T%dC" % i, "T%dD" % i]]),
                shape(d))[1])
        for i in range(1, int(d.Tables.Count) + 1):
            t = d.Tables(i)
            show("表 %d (1,1)/(2,2) 文本" % i, lambda t=t: (
                str(t.Cell(1, 1).Range.Text).rstrip("\r\a "),
                str(t.Cell(2, 2).Range.Text).rstrip("\r\a ")))
        show("表数 == 3?", lambda: int(d.Tables.Count) == 3)
        show("每张表都 2x2?", lambda: all(
            int(d.Tables(i).Rows.Count) == 2 and int(d.Tables(i).Columns.Count) == 2
            for i in range(1, int(d.Tables.Count) + 1)))
        close(d)

        # ── 9. 追加段落会不会留下多余空段 / 净段数 ───────────────────
        print("\n=== 9. 段数净变化与空段 ===")
        d = newdoc("第一段\r第二段")
        show("初始", lambda: shape(d))
        show("插第 1 张后", lambda: (cond_values(d, 2, 2, None), shape(d))[1])
        show("插第 2 张后", lambda: (cond_values(d, 2, 2, None), shape(d))[1])
        show("末段文本 repr", lambda: repr(str(d.Paragraphs(d.Paragraphs.Count).Range.Text)))
        close(d)

        # ── 10. 条件式修法 + 撤销单元：一次 doc.Undo() 是否全退 ─────
        print("\n=== 10. 撤销单元：插 2 张表打包后一次 Undo ===")
        d = newdoc("第一段\r第二段")
        before = shape(d)
        try:
            app.UndoRecord.StartCustomRecord("OfficeAI 写批探测")
            try:
                cond_values(d, 2, 2, [["A", "B"], ["C", "D"]])
                cond_values(d, 3, 2, [["E", "F"], ["G", "H"], ["I", "J"]])
            finally:
                app.UndoRecord.EndCustomRecord()
            show("打包后", lambda: shape(d))
            show("一次 Undo 返回", lambda: d.Undo())
            show("一次 Undo 后 == 任务前?", lambda: shape(d) == before)
            show("一次 Undo 后", lambda: shape(d))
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
