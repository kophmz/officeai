# -*- coding: utf-8 -*-
"""P2 第二轮：把第一轮的三个疑点验准。

1. UpdateLink 为什么报「方法无效」——关掉源簿后是否可用？Type 该传什么？
2. externalLinks 部件为什么没出现——是不是源簿同实例打开导致的？
3. Names.Add 为什么抛异常——是不存在的表名，还是中文名，还是 RefersTo 写法？
4. 图表源 / SpecialCells / #REF! 判据的边界。
"""
from __future__ import annotations

import json
import tempfile
import zipfile
from pathlib import Path

import win32com.client as win32

OUT = Path(__file__).parent / "probe_links_result2.json"
XL_EXCEL_LINKS = 1
XL_OPENXML_WORKBOOK = 51
R: dict = {}


def safe(label: str, fn):
    try:
        R[label] = fn()
    except Exception as ex:
        R[label] = {"__error__": "%s: %s" % (type(ex).__name__, ex)}


def parts(path: Path):
    with zipfile.ZipFile(path) as z:
        return [n for n in z.namelist() if "externallink" in n.lower()]


def main() -> int:
    tmp = Path(tempfile.mkdtemp(prefix="officeai_probe_links2_"))
    xl = win32.DispatchEx("Excel.Application")
    xl.Visible = False
    xl.DisplayAlerts = False
    xl.AskToUpdateLinks = False
    try:
        # 源簿：写完立刻关掉，模拟「引用一个没打开的簿」
        src = xl.Workbooks.Add()
        src.Worksheets(1).Range("A1").Value = 42
        src_path = tmp / "src2.xlsx"
        src.SaveAs(str(src_path), FileFormat=XL_OPENXML_WORKBOOK)
        src.Close(SaveChanges=False)
        R["src_closed"] = True

        wb = xl.Workbooks.Add()
        ws = wb.Worksheets(1)
        ws.Name = "数据"
        for i in range(1, 11):
            ws.Cells(i, 1).Value = i * 10

        formula = "='%s\\[src2.xlsx]Sheet1'!$A$1" % tmp
        R["formula_written"] = formula
        ws.Range("B1").Formula = formula
        safe("formula_readback_with_closed_source", lambda: str(ws.Range("B1").Formula))
        safe("value_readback", lambda: repr(ws.Range("B1").Value2))
        safe("link_sources", lambda: repr(wb.LinkSources(XL_EXCEL_LINKS)))

        path = tmp / "main2.xlsx"
        wb.SaveAs(str(path), FileFormat=XL_OPENXML_WORKBOOK)
        safe("external_parts_saved_with_closed_source", lambda: parts(path))

        # ── UpdateLink：三种 Type 都试 ────────────────────────
        def try_update(t: int):
            v = wb.LinkSources(XL_EXCEL_LINKS)
            if not v:
                return "no link"
            # 改源文件内容（直接改磁盘上的 xlsx 会破坏 zip，改用另一个实例）
            try:
                wb.UpdateLink(v[0], t)
                return {"type": t, "ok": True, "value": repr(ws.Range("B1").Value2)}
            except Exception as ex:
                return {"type": t, "ok": False, "error": str(ex)}

        for t in (1, 2, 3):
            safe("update_link_type_%d" % t, lambda t=t: try_update(t))

        # 用第二个独立实例改源值，再让本实例 UpdateLink
        def update_with_changed_source():
            xl2 = win32.DispatchEx("Excel.Application")
            xl2.Visible = False
            xl2.DisplayAlerts = False
            try:
                s = xl2.Workbooks.Open(str(src_path))
                s.Worksheets(1).Range("A1").Value = 777
                s.Save()
                s.Close(SaveChanges=False)
            finally:
                xl2.Quit()
            v = wb.LinkSources(XL_EXCEL_LINKS)
            before = repr(ws.Range("B1").Value2)
            out = {"before": before, "link": str(v[0]) if v else None}
            try:
                wb.UpdateLink(v[0], XL_EXCEL_LINKS)
                out["update_ok"] = True
            except Exception as ex:
                out["update_ok"] = False
                out["update_error"] = str(ex)
            out["after"] = repr(ws.Range("B1").Value2)
            return out
        safe("update_link_changed_source", update_with_changed_source)

        # ── BreakLink：源关闭时 ──────────────────────────────
        def break_it():
            v = wb.LinkSources(XL_EXCEL_LINKS)
            wb.BreakLink(v[0], XL_EXCEL_LINKS)
            wb.Save()
            return {
                "formula": str(ws.Range("B1").Formula),
                "value": repr(ws.Range("B1").Value2),
                "has_formula": bool(ws.Range("B1").HasFormula),
                "sources": repr(wb.LinkSources(XL_EXCEL_LINKS)),
                "parts": parts(path),
            }
        safe("break_link_closed_source", break_it)

        # ── Names.Add 逐个试，定位抛异常的那一步 ───────────────
        for label, name, refers in [
            ("ascii_good", "GoodName", "=数据!$A$1:$A$10"),
            ("cn_good", "好名称", "=数据!$B$1"),
            ("missing_sheet", "BadName", "='不存在的表'!$B$2"),
            ("hash_ref", "AlreadyBroken", "=#REF!$A$1"),
        ]:
            def add(lbl=label, n=name, rf=refers):
                try:
                    wb.Names.Add(n, rf)
                    return {"ok": True, "refers": str(wb.Names.Item(n).RefersTo)}
                except Exception as ex:
                    return {"ok": False, "error": str(ex)}
            safe("name_add_" + label, add)

        safe("names_final", lambda: [
            {"name": str(wb.Names.Item(i).Name), "refers": str(wb.Names.Item(i).RefersTo)}
            for i in range(1, wb.Names.Count + 1)])

        # ── SpecialCells 边界 ────────────────────────────────
        ws.Range("E1:E6").Value = "x"
        safe("specialcells_no_formula", lambda: repr(
            ws.Range("E1:E6").SpecialCells(-4123).Address))
        ws.Range("E2").Formula = "=1+1"
        safe("specialcells_one_formula", lambda: repr(
            ws.Range("E1:E6").SpecialCells(-4123).Address))
        # 错误值 SpecialCells(xlCellTypeFormulas, xlErrors) = -4123, 16
        ws.Range("E3").Formula = "=NA()"
        safe("specialcells_errors", lambda: repr(
            ws.Range("E1:E6").SpecialCells(-4123, 16).Address))

        # ── 图表源：干净 vs 偏离 ──────────────────────────────
        def charts():
            co1 = ws.ChartObjects().Add(300, 20, 300, 160)
            co1.Chart.ChartType = 51
            co1.Chart.SetSourceData(ws.Range("A1:A10"))   # 干净
            co2 = ws.ChartObjects().Add(300, 200, 300, 160)
            co2.Chart.ChartType = 51
            co2.Chart.SetSourceData(ws.Range("A1:A5"))    # 偏离
            out = []
            for i in range(1, ws.ChartObjects().Count + 1):
                ch = ws.ChartObjects().Item(i).Chart
                out.append({
                    "index": i,
                    "formula": str(ch.SeriesCollection(1).Formula),
                    "series_count": int(ch.SeriesCollection().Count),
                })
            return {"charts": out, "sheet_chartobjects": int(ws.ChartObjects().Count),
                    "workbook_charts": int(wb.Charts.Count),
                    "used": str(ws.UsedRange.Address)}
        safe("charts_clean_vs_off", charts)

        # ChartObject 挂在表上；wb.Charts 是图表工作表，别混
        ws2 = wb.Worksheets.Add()
        ws2.Name = "图表表"
        chs = wb.Charts.Add()
        chs.Name = "独立图表"
        safe("charts_collection_kinds", lambda: {
            "worksheet_chartobjects": int(ws.ChartObjects().Count),
            "chart_sheets": int(wb.Charts.Count),
            "chart_sheet_name": str(chs.Name),
        })

        return 0
    finally:
        try:
            while xl.Workbooks.Count > 0:
                xl.Workbooks.Item(1).Close(SaveChanges=False)
        except Exception as ex:
            R["__close_error__"] = str(ex)
        try:
            xl.Quit()
        except Exception as ex:
            R["__quit_error__"] = str(ex)
        OUT.write_text(json.dumps(R, ensure_ascii=False, indent=2), encoding="utf-8")
        print(json.dumps(R, ensure_ascii=False, indent=2))


if __name__ == "__main__":
    raise SystemExit(main())
