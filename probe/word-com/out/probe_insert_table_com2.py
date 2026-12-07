# -*- coding: utf-8 -*-
"""Word 文末插表落点 · 第二轮：判据验准（ADR-044 证据）。

第一轮结论：
  * 旧写法 End-1 在「文末已有表」时把新表并进上一张表（2x2 → 5x3/13cells 怪表）；
  * 先 doc.Content.InsertParagraphAfter() 再用新 End-1 插表 → 两张表独立、形状正确；
  * 但 Paragraphs.Last.Range.Information(12) 在文末已有表时是 **False**（末尾 \r 在表外），
    拿它当条件会漏判 → 连续插 3 张表全被合并。
本轮验：
  * 锚点 Range(End-1, End-1).Information(12) 在四种文档形状下各是什么；
  * 最后一张表 Range.End 与 Content.End 的关系，能不能当判据；
  * 「表后有文字段落」时旧写法是否本来就安全（别无谓追加段落）；
  * 正确判据下连续插 3 张表、values 逐表读回、表间段落；
  * 空文档 / 只有表格的文档；
  * 追加段落是不是真的必要（试「只 +1 位置」等其它变体）；
  * 正确修法打包后一次 doc.Undo() 是否全退。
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
        try:
            tables.append("%dx%d/%d" % (
                int(t.Rows.Count), int(t.Columns.Count), int(t.Range.Cells.Count)))
        except Exception as exc:
            tables.append("ERR:%s" % str(exc)[:40])
    paras = []
    for i in range(1, int(doc.Paragraphs.Count) + 1):
        r = doc.Paragraphs(i).Range
        txt = str(r.Text).replace("\r", "\\r").replace("\x07", "\\a")
        try:
            in_tbl = int(r.Information(12))
        except Exception:
            in_tbl = "?"
        paras.append("%s[%s]" % (txt[:16], in_tbl))
    return "tables=%s paras=%d end=%d :: %s" % (
        tables, len(paras), int(doc.Content.End), " | ".join(paras))


def probe_points(doc):
    """锚点、末段、最后一张表 Range 的相对位置。"""
    end = int(doc.Content.End)
    anchor = doc.Range(end - 1, end - 1)
    out = {
        "end": end,
        "anchor.Start": int(anchor.Start),
        "anchor.InTable": int(anchor.Information(12)),
        "lastPara.InTable": int(doc.Paragraphs(doc.Paragraphs.Count).Range.Information(12)),
    }
    if int(doc.Tables.Count) > 0:
        t = doc.Tables(int(doc.Tables.Count))
        out["lastTable.Range.Start"] = int(t.Range.Start)
        out["lastTable.Range.End"] = int(t.Range.End)
        out["end - tableEnd"] = end - int(t.Range.End)
    return out


def add_old(doc, rows, cols, values=None):
    end = int(doc.Content.End)
    t = doc.Tables.Add(doc.Range(end - 1, end - 1), rows, cols)
    if values:
        for r in range(rows):
            for c in range(cols):
                t.Cell(r + 1, c + 1).Range.Text = values[r][c]
    return t


def add_fixed_anchor(doc, rows, cols, values=None):
    """判据 = 插表锚点落在表内 → 先追加段落。"""
    end = int(doc.Content.End)
    anchor = doc.Range(end - 1, end - 1)
    inside = bool(anchor.Information(12))
    if inside:
        doc.Content.InsertParagraphAfter()
        end = int(doc.Content.End)
    t = doc.Tables.Add(doc.Range(end - 1, end - 1), rows, cols)
    if values:
        for r in range(rows):
            for c in range(cols):
                t.Cell(r + 1, c + 1).Range.Text = values[r][c]
    return inside, t


def add_fixed_tableend(doc, rows, cols, values=None):
    """判据 = 最后一张表的 Range.End 距离 Content.End 不足 2。"""
    end = int(doc.Content.End)
    need = False
    if int(doc.Tables.Count) > 0:
        need = end - int(doc.Tables(int(doc.Tables.Count)).Range.End) < 2
    if need:
        doc.Content.InsertParagraphAfter()
        end = int(doc.Content.End)
    t = doc.Tables.Add(doc.Range(end - 1, end - 1), rows, cols)
    if values:
        for r in range(rows):
            for c in range(cols):
                t.Cell(r + 1, c + 1).Range.Text = values[r][c]
    return need, t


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

        # ── 1. 四种文档形状下，锚点判据 vs 末段判据 ─────────────────
        cases = [
            ("纯文本", "第一段\r第二段", 0),
            ("空文档", "", 0),
            ("文末已有表（带 values）", "第一段\r第二段", 1),
            ("文末已有表（空表）", "第一段", 1),
        ]
        print("\n=== 1. 四种形状：锚点 / 末段 / 最后一张表 Range ===")
        for name, text, with_table in cases:
            d = newdoc(text)
            if with_table:
                add_old(d, 2, 2)
            show(name, lambda d=d: probe_points(d))
            close(d)

        # ── 2. 表格后再写文字段落，旧写法是否本来安全 ───────────────
        print("\n=== 2. 表格后有文字段落：旧写法是否安全 ===")
        d = newdoc("第一段")
        add_old(d, 2, 2, [["A", "B"], ["C", "D"]])
        d.Content.InsertAfter("表格后的文字段落")
        show("追加文字后", lambda: shape(d))
        show("锚点判据（应为 False）", lambda: probe_points(d))
        show("旧写法再插 2x3", lambda: (add_old(d, 2, 3), shape(d))[1])
        close(d)

        # ── 3. 判据 A（锚点 InTable）连续插 3 张表 ───────────────────
        print("\n=== 3. 判据 A：锚点 InTable → 连续插 3 张表 ===")
        d = newdoc("开头一段")
        for i in range(1, 4):
            vals = [["T%dA" % i, "T%dB" % i], ["T%dC" % i, "T%dD" % i]]
            show("第 %d 张（追加段落? / 后形状）" % i, lambda i=i, vals=vals: (
                lambda res: (res[0], shape(d)))(add_fixed_anchor(d, 2, 2, vals)))
        show("表数 == 3?", lambda: int(d.Tables.Count) == 3)
        show("每张都 2x2?", lambda: all(
            int(d.Tables(i).Rows.Count) == 2 and int(d.Tables(i).Columns.Count) == 2
            for i in range(1, int(d.Tables.Count) + 1)))
        for i in range(1, int(d.Tables.Count) + 1):
            t = d.Tables(i)
            show("表 %d (1,1)/(2,2)" % i, lambda t=t: (
                str(t.Cell(1, 1).Range.Text).rstrip("\r\a "),
                str(t.Cell(2, 2).Range.Text).rstrip("\r\a ")))
        close(d)

        # ── 4. 判据 B（最后表 Range.End）连续插 3 张表 ───────────────
        print("\n=== 4. 判据 B：最后表 Range.End 距 End<2 → 连续插 3 张表 ===")
        d = newdoc("开头一段")
        for i in range(1, 4):
            show("第 %d 张（追加段落? / 后形状）" % i, lambda i=i: (
                lambda res: (res[0], shape(d)))(add_fixed_tableend(d, 2, 2)))
        show("表数 == 3?", lambda: int(d.Tables.Count) == 3)
        close(d)

        # ── 5. 空文档 / 只有表格的文档 ───────────────────────────────
        print("\n=== 5. 空文档与只有表格的文档 ===")
        d = newdoc("")
        show("空文档锚点", lambda: probe_points(d))
        show("锚点判据插 2x2", lambda: (add_fixed_anchor(d, 2, 2), shape(d))[1])
        show("再插 3x2", lambda: (add_fixed_anchor(d, 3, 2), shape(d))[1])
        show("表数 == 2?", lambda: int(d.Tables.Count) == 2)
        close(d)

        # ── 6. 只 +1 位置 / 不追加段落的其它变体 ─────────────────────
        print("\n=== 6. 不追加段落的变体（都该失败） ===")
        d = newdoc("第一段")
        add_old(d, 2, 2)
        show("初始", lambda: shape(d))
        show("Range(End-2,End-2) 插表", lambda: (
            d.Tables.Add(d.Range(int(d.Content.End) - 2, int(d.Content.End) - 2), 2, 2),
            shape(d))[1])
        close(d)

        d = newdoc("第一段")
        add_old(d, 2, 2)
        show("初始（空表）", lambda: shape(d))
        show("最后一段 Range 插表", lambda: (
            d.Tables.Add(d.Paragraphs(d.Paragraphs.Count).Range, 2, 2), shape(d))[1])
        close(d)

        # ── 7. 追加段落后的段数净变化（锚点判据） ────────────────────
        print("\n=== 7. 锚点判据：段数净变化 ===")
        d = newdoc("第一段\r第二段")
        show("初始", lambda: shape(d))
        show("第 1 张（不需要追加）", lambda: (add_fixed_anchor(d, 2, 2, None), shape(d))[1])
        show("第 2 张（需要追加）", lambda: (add_fixed_anchor(d, 2, 2, None), shape(d))[1])
        show("两张表之间的段落文本", lambda: repr(str(
            d.Paragraphs(9).Range.Text)))
        close(d)

        # ── 8. 正确修法 + 撤销单元：一次 Undo 全退 ───────────────────
        print("\n=== 8. 撤销单元：正确修法插 2 张表，一次 Undo 全退 ===")
        d = newdoc("第一段\r第二段")
        before = shape(d)
        try:
            app.UndoRecord.StartCustomRecord("OfficeAI 写批探测")
            try:
                add_fixed_anchor(d, 2, 2, [["A", "B"], ["C", "D"]])
                add_fixed_anchor(d, 3, 2, [["E", "F"], ["G", "H"], ["I", "J"]])
            finally:
                app.UndoRecord.EndCustomRecord()
            show("打包后", lambda: shape(d))
            show("表数 == 2 且各形状对?", lambda:
                 int(d.Tables.Count) == 2
                 and int(d.Tables(1).Rows.Count) == 2
                 and int(d.Tables(2).Rows.Count) == 3)
            show("一次 Undo 返回", lambda: d.Undo())
            show("一次 Undo 后 == 任务前?", lambda: shape(d) == before)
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
