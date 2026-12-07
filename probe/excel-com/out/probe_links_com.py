# -*- coding: utf-8 -*-
"""P2 探测：Excel COM 外部链接 / 缺表引用 / 断定义名称 / 图表源 / 单元格类型判定。

独立 Excel 实例（DispatchEx）、临时文件、finally 全关 + Quit。
只读证据，不改主工程。结果写同目录 probe_links_result.json。
"""
from __future__ import annotations

import json
import tempfile
import zipfile
from pathlib import Path

import win32com.client as win32

OUT = Path(__file__).parent / "probe_links_result.json"
XL_EXCEL_LINKS = 1
XL_OPENXML_WORKBOOK = 51

R: dict = {}


def safe(label: str, fn):
    try:
        R[label] = fn()
    except Exception as ex:  # 探测脚本要把异常本身也当证据
        R[label] = {"__error__": "%s: %s" % (type(ex).__name__, ex)}


def main() -> int:
    tmp = Path(tempfile.mkdtemp(prefix="officeai_probe_links_"))
    xl = win32.DispatchEx("Excel.Application")
    xl.Visible = False
    xl.DisplayAlerts = False
    xl.AskToUpdateLinks = False
    R["tmp_dir"] = str(tmp)
    try:
        # ── 1. 源簿：给跨簿引用当靶子 ──────────────────────────
        src = xl.Workbooks.Add()
        src.Worksheets(1).Range("A1").Value = 42
        src_path = tmp / "src.xlsx"
        src.SaveAs(str(src_path), FileFormat=XL_OPENXML_WORKBOOK)
        R["src_path"] = str(src_path)

        main_wb = xl.Workbooks.Add()
        ws = main_wb.Worksheets(1)
        ws.Name = "数据"
        for i in range(1, 11):
            ws.Cells(i, 1).Value = i * 10

        # 无链接时 LinkSources 到底回什么
        safe("link_sources_empty", lambda: repr(main_wb.LinkSources(XL_EXCEL_LINKS)))

        # ── 2. 造跨簿引用 ────────────────────────────────────
        ext_formula = "='%s\\[src.xlsx]Sheet1'!$A$1" % tmp
        R["ext_formula_written"] = ext_formula
        ws.Range("B1").Formula = ext_formula
        safe("ext_formula_readback", lambda: str(ws.Range("B1").Formula))
        safe("ext_value_readback", lambda: repr(ws.Range("B1").Value2))
        safe("link_sources_with_link", lambda: repr(main_wb.LinkSources(XL_EXCEL_LINKS)))

        def link_type_and_count():
            v = main_wb.LinkSources(XL_EXCEL_LINKS)
            return {"type": type(v).__name__, "len": len(v) if v else 0,
                    "first": str(v[0]) if v else None}
        safe("link_sources_shape", link_type_and_count)

        # ── 3. UpdateLink / BreakLink ────────────────────────
        def update_link():
            v = main_wb.LinkSources(XL_EXCEL_LINKS)
            if not v:
                return "no link"
            src.Worksheets(1).Range("A1").Value = 99
            src.Save()
            main_wb.UpdateLink(v[0], XL_EXCEL_LINKS)
            return {"formula": str(ws.Range("B1").Formula), "value": repr(ws.Range("B1").Value2)}
        safe("update_link", update_link)

        def break_link():
            v = main_wb.LinkSources(XL_EXCEL_LINKS)
            if not v:
                return "no link"
            name = v[0]
            main_wb.BreakLink(name, XL_EXCEL_LINKS)
            return {
                "formula": str(ws.Range("B1").Formula),
                "value": repr(ws.Range("B1").Value2),
                "has_formula": bool(ws.Range("B1").HasFormula),
                "sources_after": repr(main_wb.LinkSources(XL_EXCEL_LINKS)),
            }
        safe("break_link", break_link)

        # 保存后看 xlsx 里 externalLinks 部件是否真的没了
        main_path = tmp / "main.xlsx"
        main_wb.SaveAs(str(main_path), FileFormat=XL_OPENXML_WORKBOOK)

        def external_parts():
            with zipfile.ZipFile(main_path) as z:
                names = [n for n in z.namelist() if "externalLink" in n.lower()]
            return names
        safe("external_parts_after_break", external_parts)

        # 再起一个新链接并保存，看部件名（对照组）
        ws.Range("B2").Formula = ext_formula
        main_wb.Save()
        safe("external_parts_with_link", external_parts)
        safe("link_sources_recreated", lambda: repr(main_wb.LinkSources(XL_EXCEL_LINKS)))

        # ── 4. 缺表引用：写引用 → 删表 → 看公式变成什么 ────────
        tmp_sheet = main_wb.Worksheets.Add()
        tmp_sheet.Name = "将被删"
        tmp_sheet.Range("A1").Value = 7
        ws.Range("C1").Formula = "='将被删'!A1"
        safe("sheet_ref_before_delete", lambda: str(ws.Range("C1").Formula))
        tmp_sheet.Delete()
        safe("sheet_ref_after_delete", lambda: {
            "formula": str(ws.Range("C1").Formula),
            "value": repr(ws.Range("C1").Value2),
            "text": str(ws.Range("C1").Text),
        })

        # ── 5. 断定义名称 ────────────────────────────────────
        def names_probe():
            main_wb.Names.Add("好名称", "=数据!$A$1:$A$10")
            main_wb.Names.Add("指向没表的名称", "='不存在的表'!$B$2")
            out = []
            for i in range(1, main_wb.Names.Count + 1):
                n = main_wb.Names.Item(i)
                out.append({"name": str(n.Name), "refers_to": str(n.RefersTo),
                            "refers_to_range": repr(getattr(n, "RefersToRange", None))})
            return out
        safe("names_list", names_probe)

        # 删掉名称引用的表，看 RefersTo 会不会变 #REF!
        victim = main_wb.Worksheets.Add()
        victim.Name = "名称靶子"
        main_wb.Names.Add("将断的名称", "='名称靶子'!$A$1")
        victim.Delete()

        def name_after_delete():
            return {"refers_to": str(main_wb.Names.Item("将断的名称").RefersTo)}
        safe("name_after_delete", name_after_delete)

        # ── 6. 图表源范围 ────────────────────────────────────
        def chart_probe():
            co = ws.ChartObjects().Add(300, 20, 320, 180)
            ch = co.Chart
            ch.ChartType = 51  # xlColumnClustered
            ch.SetSourceData(ws.Range("A1:A5"))
            f1 = str(ch.SeriesCollection(1).Formula)
            # 数据扩到 A10，图表源仍停在 A5 —— 这就是 "chart_range_off_data"
            return {"formula_5": f1, "series_count": int(ch.SeriesCollection().Count),
                    "used_address": str(ws.UsedRange.Address)}
        safe("chart_source", chart_probe)

        # ── 7. find_cells 类型判定素材 ────────────────────────
        ws.Range("E1").Formula = "=1+1"
        ws.Range("E2").Value = "纯文本"
        ws.Range("E3").Value = 3.5
        ws.Range("E4").Value = True
        ws.Range("E5").Formula = "=NA()"
        ws.Range("E6").Value = ""

        def cell_types():
            out = []
            for i in range(1, 7):
                c = ws.Range("E%d" % i)
                out.append({"addr": "E%d" % i,
                            "value2_type": type(c.Value2).__name__,
                            "value2": repr(c.Value2),
                            "has_formula": repr(c.HasFormula),
                            "formula": str(c.Formula),
                            "text": str(c.Text)})
            return out
        safe("cell_types", cell_types)

        # 批量读 HasFormula：混合区域是不是回 null（跟 Font.Bold 一样）
        safe("has_formula_mixed", lambda: repr(ws.Range("E1:E6").HasFormula))
        safe("special_cells_formula", lambda: repr(
            ws.Range("E1:E6").SpecialCells(-4123).Address))  # xlCellTypeFormulas

        # 公式错误值在 Value2 里是 int 还是别的
        safe("error_value2", lambda: repr(ws.Range("E5").Value2))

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
