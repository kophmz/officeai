# -*- coding: utf-8 -*-
"""Word 表格结构 op 的独立 COM 探测（ADR-039 的证据，只读 + 临时文档）。

不碰任何用户文档：每个场景开一个**新文档**，跑完 Quit。
第一版踩的坑（保留在结论里，别再犯）：
  * `Rows(2).Add()` 不是有效调用（Row 没有 Add）；要用 `table.Rows.Add(BeforeRow)`。
  * 第二张表插在 `Content.End-1` 会落进**上一张表内部**，把表撑成怪表，之后所有行列数都不可信。
    所以每个场景开新文档；现有 `insert_table` 只在文档末尾插一张表，没有这个场景。
"""
from __future__ import annotations

import sys
import pythoncom
import win32com.client as win32

sys.stdout.reconfigure(encoding="utf-8")

app = None


def show(label, fn):
    try:
        print("  %-42s %s" % (label, fn()))
    except Exception as exc:
        print("  %-42s !! %s" % (label, str(exc)[:220]))


def shape(t):
    return "rows=%s cols=%s cells=%s" % (t.Rows.Count, t.Columns.Count, t.Range.Cells.Count)


def grid(t):
    out = []
    for r in range(1, int(t.Rows.Count) + 1):
        row = []
        for c in range(1, int(t.Columns.Count) + 1):
            try:
                row.append(str(t.Cell(r, c).Range.Text).replace("\r", "").replace("\x07", ""))
            except Exception:
                row.append("<X>")
        out.append("|".join(row))
    return " / ".join(out)


def new_table(rows, cols, prefix="v"):
    doc = app.Documents.Add()
    doc.Content.Text = "表前一段"
    end = int(doc.Content.End)
    t = doc.Tables.Add(doc.Range(end - 1, end - 1), rows, cols)
    for r in range(1, rows + 1):
        for c in range(1, cols + 1):
            t.Cell(r, c).Range.Text = "%s%dc%d" % (prefix, r, c)
    return doc, t


def close(doc):
    try:
        doc.Close(0)
    except Exception as exc:
        print("  close failed:", str(exc)[:120])


def main():
    global app
    pythoncom.CoInitialize()
    try:
        app = win32.DispatchEx("Word.Application")
        app.Visible = False
        app.DisplayAlerts = 0

        print("[1] 插行 / 删行（Rows.Add 的参数语义）")
        doc, t = new_table(3, 4)
        print("  初始", shape(t), grid(t))
        show("Rows.Add(Rows(2)) 之前", lambda: (t.Rows.Add(t.Rows(2)), shape(t))[1])
        show("插后内容", lambda: grid(t))
        show("Rows.Add() 末尾", lambda: (t.Rows.Add(), shape(t))[1])
        show("Rows(2).Delete()", lambda: (t.Rows(2).Delete(), shape(t))[1])
        show("删后内容", lambda: grid(t))
        close(doc)

        print("[2] 插列 / 删列（干净表）")
        doc, t = new_table(3, 4)
        show("Columns.Add(Columns(2)) 之前", lambda: (t.Columns.Add(t.Columns(2)), shape(t))[1])
        show("Columns.Add() 末尾", lambda: (t.Columns.Add(), shape(t))[1])
        show("Columns(2).Delete()", lambda: (t.Columns(2).Delete(), shape(t))[1])
        show("删后内容", lambda: grid(t))
        close(doc)

        print("[3] 合并：坐标重排与「已合并」检测")
        doc, t = new_table(2, 3, "m")
        print("  初始", shape(t), grid(t))
        show("Cell(1,1).Merge(Cell(1,2))", lambda: (t.Cell(1, 1).Merge(t.Cell(1, 2)), "ok")[1])
        show("合并后 shape", lambda: shape(t))
        show("合并后 grid", lambda: grid(t))
        show("Cells.Count == rows*cols ?", lambda: int(t.Range.Cells.Count) == int(t.Rows.Count) * int(t.Columns.Count))
        show("每个 cell 的 RowIndex/ColumnIndex", lambda: [
            (c.RowIndex, c.ColumnIndex) for c in t.Range.Cells])
        show("Columns.Count 还读得到吗", lambda: t.Columns.Count)
        show("含合并时 Columns.Add(Columns(2))", lambda: (t.Columns.Add(t.Columns(2)), shape(t))[1])
        show("含合并时 Rows.Add(Rows(2))", lambda: (t.Rows.Add(t.Rows(2)), shape(t))[1])
        show("含合并时 Columns(2).Delete()", lambda: (t.Columns(2).Delete(), shape(t))[1])
        close(doc)

        print("[3b] 跨行列矩形合并")
        doc, t = new_table(3, 3, "q")
        print("  初始", shape(t), grid(t))
        show("Cell(1,1).Merge(Cell(2,2))", lambda: (t.Cell(1, 1).Merge(t.Cell(2, 2)), shape(t))[1])
        show("合并后 grid", lambda: grid(t))
        show("合并后 shape", lambda: shape(t))
        close(doc)

        print("[4] 拆分：Cell.Split(NumRows, NumColumns)")
        doc, t = new_table(2, 2, "s")
        print("  初始", shape(t), grid(t))
        show("Cell(1,1).Split(2,2)", lambda: (t.Cell(1, 1).Split(2, 2), shape(t))[1])
        show("拆分后 grid", lambda: grid(t))
        show("Cells.Count == rows*cols ?", lambda: int(t.Range.Cells.Count) == int(t.Rows.Count) * int(t.Columns.Count))
        close(doc)

        print("[5] 表格样式：内置 id / 本地名 / 英文别名")
        doc, t = new_table(2, 2)
        for candidate in ["Table Grid", "网格型", "网格表 1 浅色", -155, "wdStyleTableGrid"]:
            def apply(c=candidate):
                t.Style = c
                return "NameLocal=%r" % (t.Style.NameLocal,)
            show("Style = %r" % (candidate,), apply)
        show("Styles(-155).NameLocal", lambda: doc.Styles(-155).NameLocal)
        show("Styles(-155).Type", lambda: doc.Styles(-155).Type)
        show("表格样式清单（Type=3，前 12）", lambda: [
            doc.Styles(i).NameLocal for i in range(-300, -100)
            if _is_table_style(doc, i)][:12])
        close(doc)

        print("[6] 单元格格式写读回")
        doc, t = new_table(2, 2)
        cell = t.Cell(2, 2)
        show("Shading.BackgroundPatternColor=0x0000FF", lambda: (
            setattr(cell.Shading, "BackgroundPatternColor", 0x0000FF),
            hex(int(cell.Shading.BackgroundPatternColor)))[1])
        show("VerticalAlignment=1 (center)", lambda: (
            setattr(cell, "VerticalAlignment", 1), int(cell.VerticalAlignment))[1])
        show("Range.Font.Bold=-1", lambda: (
            setattr(cell.Range.Font, "Bold", -1), int(cell.Range.Font.Bold))[1])
        show("Range.Font.Size=14", lambda: (
            setattr(cell.Range.Font, "Size", 14), float(cell.Range.Font.Size))[1])
        show("Range.ParagraphFormat.Alignment=1", lambda: (
            setattr(cell.Range.ParagraphFormat, "Alignment", 1),
            int(cell.Range.ParagraphFormat.Alignment))[1])
        show("Font.Color=0xFF0000 (BGR 蓝)", lambda: (
            setattr(cell.Range.Font, "Color", 0xFF0000), hex(int(cell.Range.Font.Color)))[1])
        show("Borders(1).LineStyle=1", lambda: (
            setattr(cell.Borders(1), "LineStyle", 1), int(cell.Borders(1).LineStyle))[1])
        show("读回整表 shape 未变", lambda: shape(t))
        close(doc)

        print("[done]")
    finally:
        try:
            if app is not None:
                app.Quit()
        except Exception as exc:
            print("  quit failed:", str(exc)[:120])
        pythoncom.CoUninitialize()


def _is_table_style(doc, i):
    try:
        return int(doc.Styles(i).Type) == 3   # wdStyleTypeTable
    except Exception:
        return False


if __name__ == "__main__":
    main()
