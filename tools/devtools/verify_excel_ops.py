# -*- coding: utf-8 -*-
"""Excel 侧真机验收：工具 / CLI / MCP 全链路（端点 18766）。

**判据一律用 COM 独立读回**，不用工具自己的返回值当答案——
工具说"写进去了"和 Excel 里真的有东西，是两件事。

用法：
    python tools\\devtools\\verify_excel_ops.py
    python tools\\devtools\\verify_excel_ops.py --keep     # 跑完不关 Excel（手工看一眼）

跑之前要保证 xll 是刚 build 的（install.ps1 指向 bin\\Debug\\net472）。
"""
from __future__ import annotations

import argparse
import io
import json
import os
import subprocess
import sys
import time
import urllib.error
import urllib.request
from pathlib import Path

from pane_layout import force_auto_open

ROOT = Path(__file__).resolve().parents[2]
XLL = ROOT / "src/OfficeAI.ExcelAddIn/bin/Debug/net472/OfficeAI.ExcelAddIn-AddIn64.xll"
HANDSHAKE = ROOT / "users/bridge.json"
CLI = ROOT / "src/OfficeAI.Cli/bin/Debug/net472/officeai.exe"
RESULT = ROOT / "logs/verify_excel_ops_result.json"
DIAG = ROOT / "logs/excel-addin-probe.jsonl"

# 本机有 http_proxy：不显式禁用的话，连 127.0.0.1 也会被送去代理
_OPENER = urllib.request.build_opener(urllib.request.ProxyHandler({}))

_failed: list[str] = []


def check(name: str, ok: bool, detail: str = "") -> None:
    print(("  ok   " if ok else "  FAIL ") + name + (" | " + detail if detail else ""))
    if not ok:
        _failed.append(name)


def call(port: int, token: str, name: str, args: dict) -> dict:
    body = json.dumps({"name": name, "args": args}, ensure_ascii=False).encode("utf-8")
    req = urllib.request.Request(
        "http://127.0.0.1:%d/tool" % port,
        data=body,
        method="POST",
        headers={"Content-Type": "application/json; charset=utf-8", "X-OfficeAI-Token": token},
    )
    with _OPENER.open(req, timeout=90) as resp:
        return json.loads(resp.read().decode("utf-8"))


def get(port: int, token: str, path: str) -> dict:
    """诊断端点的 GET：/selection 这类只读事实走这里。"""
    req = urllib.request.Request(
        "http://127.0.0.1:%d%s" % (port, path),
        method="GET",
        headers={"X-OfficeAI-Token": token},
    )
    with _OPENER.open(req, timeout=30) as resp:
        return json.loads(resp.read().decode("utf-8"))


def post(port: int, token: str, path: str, payload: dict) -> dict:
    """诊断端点的 POST：/rollback 这类会动文档的动作走这里。"""
    body = json.dumps(payload, ensure_ascii=False).encode("utf-8")
    req = urllib.request.Request(
        "http://127.0.0.1:%d%s" % (port, path),
        data=body,
        method="POST",
        headers={"Content-Type": "application/json; charset=utf-8", "X-OfficeAI-Token": token},
    )
    with _OPENER.open(req, timeout=90) as resp:
        return json.loads(resp.read().decode("utf-8"))


def wait_bridge(timeout: float = 90.0) -> tuple[int, str]:
    """等加载项把 users/bridge.json 写出来、并且端口能 ping 通。"""
    deadline = time.time() + timeout
    last = ""

    while time.time() < deadline:
        if HANDSHAKE.is_file():
            try:
                data = json.loads(HANDSHAKE.read_text(encoding="utf-8"))
                port, token = int(data["port"]), data["token"]

                req = urllib.request.Request("http://127.0.0.1:%d/ping" % port)
                with _OPENER.open(req, timeout=3) as resp:
                    if json.loads(resp.read().decode("utf-8")).get("ok"):
                        return port, token
            except Exception as exc:  # noqa: BLE001 - 探测期什么错都可能
                last = str(exc)

        time.sleep(0.5)

    raise RuntimeError("等不到对外接口：" + (last or "bridge.json 没出现"))


def text_of(envelope: dict) -> str:
    lines = envelope.get("plan") or []
    detail = envelope.get("detail")
    return "\n".join(str(x) for x in lines) + ("\n" + json.dumps(detail, ensure_ascii=False) if detail else "")


def _grid(rng) -> list:
    """COM 的 Value2 读回归一：单格是标量、区域是 tuple of tuples。

    判据要比较「写前 == 退后」，两边都走这个函数才不会因为形状不同假绿。
    """
    value = rng.Value2
    if value is None:
        return []
    if not isinstance(value, (tuple, list)):
        return [[value]]
    return [list(row) if isinstance(row, (tuple, list)) else [row] for row in value]


def main() -> int:
    ap = argparse.ArgumentParser()
    ap.add_argument("--keep", action="store_true")
    args = ap.parse_args()

    if not XLL.is_file():
        print("缺 xll：%s（先 dotnet build）" % XLL)
        return 1

    try:
        import pythoncom
        import win32com.client as win32
    except ImportError as exc:
        print("缺 pywin32：", exc)
        return 2

    if HANDSHAKE.exists():
        HANDSHAKE.unlink()

    pythoncom.CoInitialize()
    xl = None
    excel_pid = None

    # ADR-064 之后默认不弹面板，但 /pane 注入要有页面接消息：验前把 auto_open 打开，
    # 跑完还原（脚本验的是产品配置这条路，不是另开一个入口）。
    layout_guard = force_auto_open()
    layout_guard.__enter__()

    try:
        xl = win32.DispatchEx("Excel.Application")
        try:
            import win32process
            _, excel_pid = win32process.GetWindowThreadProcessId(xl.Hwnd)
        except Exception:
            excel_pid = None

        xl.Visible = True
        xl.DisplayAlerts = False
        try:
            xl.AutomationSecurity = 3
        except Exception:
            pass

        wb = xl.Workbooks.Add()

        # DispatchEx 起的是新实例，XLSTART 里的 XLAM 不一定赶在我们检查之前跑完；
        # 显式注册这一份 bin/Debug 的 xll，验的才是刚 build 出来的代码
        # （和 verify_excel_addin.py 同一口径）。
        registered = bool(xl.RegisterXLL(str(XLL)))
        check("xll_registered", registered, str(XLL))
        if not registered:
            return 1

        time.sleep(1.5)

        ws = wb.Worksheets(1)
        ws.Name = "数据"

        # 基准数据：A 列数字、B 列公式、C 列文本。手工把已知答案写死，后面才有得对。
        for r, (a, c) in enumerate([(10, "北京"), (20, "上海"), (30, "广州"), (40, "北京"), (50, "深圳")], start=1):
            ws.Cells(r, 1).Value = a
            ws.Cells(r, 3).Value = c
            ws.Cells(r, 2).Formula = "=A%d*2" % r

        # 条件格式 + 数据验证 + 定义名称，给 read_sheet_features 用
        ws.Range("A1:A5").FormatConditions.Add(1, 5, "40")   # xlCellValue, xlGreater
        ws.Range("C1:C5").Validation.Add(3, 1, 1, "北京,上海,广州,深圳")  # xlValidateList
        try:
            wb.Names.Add("单价列", "=数据!$A$1:$A$5")
        except Exception:
            pass

        port, token = wait_bridge()
        check("bridge_up", True, "port=%d" % port)

        # ── 1. 工具清单：新工具必须在，且 schema 能生成 ──
        req = urllib.request.Request(
            "http://127.0.0.1:%d/tools" % port, headers={"X-OfficeAI-Token": token})
        with _OPENER.open(req, timeout=30) as resp:
            tools = json.loads(resp.read().decode("utf-8"))["tools"]

        names = {t["function"]["name"] for t in tools}
        expected = {"load_guide", "select_range", "find_cells", "read_sheet_features",
                    "aggregate_range", "read_formats", "trace_precedents", "trace_dependents"}
        check("tools_list", expected <= names, "缺 " + ",".join(sorted(expected - names)) if not expected <= names else "%d 个" % len(names))

        # ── 1b. 技能：SKILL.md（front matter）与旧格式都必须被读出来 ──
        skill_dir = ROOT / "users" / "skills"
        made = []
        try:
            skill_dir.mkdir(parents=True, exist_ok=True)

            fm_file = skill_dir / "verify-skill.md"
            fm_file.write_text(
                "---\nname: 校验技能\ndescription: 验证 front matter 能读\n---\n\n"
                "这条只在验收时存在。\n", encoding="utf-8")
            made.append(fm_file)

            legacy_file = skill_dir / "verify-legacy.md"
            legacy_file.write_text("# 旧格式技能\n第一行当标题，其余当指令。\n", encoding="utf-8")
            made.append(legacy_file)

            dir_skill = skill_dir / "verify-dir"
            dir_skill.mkdir(exist_ok=True)
            (dir_skill / "SKILL.md").write_text(
                "---\nname: 目录式技能\n---\n\n从 <名字>/SKILL.md 读出来的。\n", encoding="utf-8")
            made.append(dir_skill / "SKILL.md")

            req = urllib.request.Request(
                "http://127.0.0.1:%d/skills" % port, headers={"X-OfficeAI-Token": token})
            with _OPENER.open(req, timeout=30) as resp:
                payload = json.loads(resp.read().decode("utf-8"))

            skills = payload.get("skills") or []
            by_name = {item.get("name"): item for item in skills}

            check("skill_frontmatter_loaded",
                  "校验技能" in by_name
                  and by_name["校验技能"].get("description") == "验证 front matter 能读",
                  "names=%s" % list(by_name))
            check("skill_legacy_loaded", "旧格式技能" in by_name, "names=%s" % list(by_name))
            check("skill_dir_loaded", "目录式技能" in by_name, "names=%s" % list(by_name))

            # 内置的 5 个必须还在（不能因为加了文件读取就把原来的弄丢）
            check("skill_builtin_kept",
                  {"表格体检", "生成汇总表", "统一格式", "补公式", "解释这张表"} <= set(by_name),
                  "names=%s" % list(by_name))
        finally:
            for item in made:
                try:
                    item.unlink()
                except OSError:
                    pass
            try:
                (skill_dir / "verify-dir").rmdir()
            except OSError:
                pass

        # ── 2. load_guide：正文要真的带出来 ──
        guide = call(port, token, "load_guide", {"guides": ["writing"]})
        body = text_of(guide)
        check("load_guide", guide.get("ok") and "fill_range" in body and len(body) > 1500,
              "len=%d" % len(body))

        # ── 2b. get_workbook_context：一眼看懂，且必须够快（它是"省步数"的前提） ──
        ctx_start = time.perf_counter()
        ctx = call(port, token, "get_workbook_context", {})
        ctx_ms = (time.perf_counter() - ctx_start) * 1000
        ctx_body = text_of(ctx)

        check("workbook_context",
              ctx.get("ok")
              and "活动工作表：数据" in ctx_body
              and "全部工作表" in ctx_body
              and "北京" in ctx_body          # 表头必须给出来（各表的列名）
              and "当前选区" in ctx_body,
              "%.0fms | %s" % (ctx_ms, ctx_body.replace("\n", " / ")[:160]))

        # 它自己变成慢工具就没意义了：单次调用超过 400ms 说明逐格摸了什么
        check("workbook_context_fast", ctx_ms < 400, "%.0fms" % ctx_ms)

        # ── 3. aggregate_range：与 COM 独立求和对账 ──
        agg = call(port, token, "aggregate_range", {"address": "A1:A5", "ops": ["sum", "avg", "distinct"]})
        expect_sum = float(xl.WorksheetFunction.Sum(ws.Range("A1:A5")))
        detail = agg.get("detail") or {}
        col = (detail.get("columns") or [{}])[0]
        got_sum = float(col.get("sum", -1))
        check("aggregate_sum", agg.get("ok") and abs(got_sum - expect_sum) < 1e-9,
              "tool=%s com=%s" % (got_sum, expect_sum))
        check("aggregate_distinct", str(col.get("distinct")) == "5", "distinct=%s" % col.get("distinct"))

        # top 值：C 列"北京"出现两次，应排第一
        top_agg = call(port, token, "aggregate_range", {"address": "C1:C5", "ops": ["distinct"], "top_values": 3})
        top_col = ((top_agg.get("detail") or {}).get("columns") or [{}])[0]
        tops = top_col.get("top") or []
        check("aggregate_top_values",
              bool(tops) and tops[0].get("value") == "北京" and tops[0].get("count") == 2,
              "top=%s" % json.dumps(tops, ensure_ascii=False))

        # ── 4. select_range：COM 读 Selection.Address 对账 ──
        sel = call(port, token, "select_range", {"address": "B2:C4"})
        time.sleep(0.3)
        check("select_range",
              sel.get("ok") and str(xl.Selection.Address).replace("$", "") == "B2:C4",
              "selection=%s" % xl.Selection.Address)

        # ── 4b. goto：答复里点链接走的就是这条路（POST /goto） ──
        #      不能用 UDF 验：Excel 在自定义函数运行期间不许改选区，函数返回 ok 但选区不动
        def goto(address):
            req = urllib.request.Request(
                "http://127.0.0.1:%d/goto" % port,
                data=json.dumps({"address": address}, ensure_ascii=False).encode("utf-8"),
                method="POST",
                headers={"Content-Type": "application/json; charset=utf-8", "X-OfficeAI-Token": token},
            )
            with _OPENER.open(req, timeout=60) as resp:
                return json.loads(resp.read().decode("utf-8"))

        nav = goto("C3")
        time.sleep(0.2)
        check("goto_navigates",
              nav.get("ok") and str(xl.Selection.Address).replace("$", "") == "C3",
              "%s -> selection=%s" % (nav.get("result"), xl.Selection.Address))

        nav2 = goto("数据!A2")
        time.sleep(0.2)
        check("goto_cross_sheet",
              nav2.get("ok") and str(xl.Selection.Address).replace("$", "") == "A2",
              "%s -> %s" % (nav2.get("result"), xl.Selection.Address))

        # 带空格的表名：'My Summary'!B2 这种写法要给引号
        nav3 = goto("数据!B1:C2")
        time.sleep(0.2)
        check("goto_range",
              nav3.get("ok") and str(xl.Selection.Address).replace("$", "") == "B1:C2",
              "%s -> %s" % (nav3.get("result"), xl.Selection.Address))

        # ── 5. find_cells：只出现两次的词，必须恰好两条 ──
        found = call(port, token, "find_cells", {"query": "北京", "sheet": "数据"})
        items = (found.get("detail") or {}).get("items") or []
        addrs = sorted(i["address"] for i in items)
        check("find_cells", found.get("ok") and addrs == ["C1", "C4"], "hits=%s" % addrs)

        # ── 5b. read_range 必须把公式带出来（不然模型会把公式当值覆盖） ──
        shown = call(port, token, "read_range", {"address": "A1:B2", "sheet": "数据"})
        shown_tsv = str((shown.get("detail") or {}).get("tsv") or "")
        check("read_shows_formula", "[=A1*2]" in shown_tsv and "[=A2*2]" in shown_tsv,
              shown_tsv.replace("\n", " / ")[:120])

        # ── 5c. 整列选中要收到数据区，不能把一百万行交给模型 ──
        xl.Worksheets("数据").Columns(1).Select()
        wide = call(port, token, "read_selection", {"max_rows": 10})
        wide_addr = str((wide.get("detail") or {}).get("address") or "")
        wide_note = str((wide.get("detail") or {}).get("note") or "")
        check("selection_clamped",
              wide_addr in ("A1:A5", "$A$1:$A$5") and "整列" in wide_note,
              "addr=%s note=%s" % (wide_addr, wide_note))

        # ── 5d. 覆盖非空**不再问人**：直接写进去，且 undo 能把原值退回来（ADR-049） ──
        # 判据三件，缺一条这条防线就是假的：
        #   ① 不带 confirm 也 ok —— 闸门真拆了
        #   ② 格子真变了 —— 不是"回 ok 但没写"
        #   ③ undo 之后值回到原样 —— "改错了能撤"不是口号
        # 原来这条叫 overwrite_blocked，钉的是旧行为（必须挡）；ADR-049 掉头后它得跟着掉头，
        # 否则测试会替已经撤掉的行为站岗。
        b1_before = str(ws.Range("B1").Formula)
        direct = call(port, token, "apply_ops", {
            "dry_run": False,
            "ops": [{"op": "set_values", "address": "B1", "values": [[999]]}],
        })
        time.sleep(0.2)
        b1_after = float(ws.Range("B1").Value)
        d_detail = direct.get("detail") or {}
        check("overwrite_no_confirm_needed",
              direct.get("ok") is True and b1_after == 999.0
              and [int(x) for x in (d_detail.get("overwrote") or [])] == [1]
              and bool(d_detail.get("journal")),
              "ok=%s B1=%r overwrote=%r journal=%r"
              % (direct.get("ok"), b1_after, d_detail.get("overwrote"), d_detail.get("journal")))

        undone = call(port, token, "undo", {"confirm": True})
        time.sleep(0.2)
        b1_restored = str(ws.Range("B1").Formula)
        check("overwrite_undo_restores_com_readback",
              undone.get("ok") is True and b1_restored == b1_before,
              "undo=%s B1=%r→%r"
              % (json.dumps(undone, ensure_ascii=False)[:400], b1_before, b1_restored))
        if b1_restored != b1_before:
            ws.Range("B1").Formula = b1_before   # 兜底还原：后面 fill_range 拿 B1 当源

        # ── 5e. 拆得没过头：销毁结构（删表）仍然必须确认，且表还在 ──
        # "全部不问"是误读。journal 撤不回来的那类（删表 / 删表行）必须留着闸门，
        # 不然"不确认 + 撤销"就变成"不确认 + 撤不了"。
        made = call(port, token, "apply_ops", {
            "dry_run": False,
            "ops": [{"op": "create_sheet", "name": "待删表"}],
        })
        sheets_before = int(xl.Worksheets.Count)
        del_blocked = call(port, token, "apply_ops", {
            "dry_run": False,
            "ops": [{"op": "delete_sheet", "sheet": "待删表"}],
        })
        time.sleep(0.2)
        still_there = int(xl.Worksheets.Count)
        check("destructive_still_needs_confirm",
              made.get("ok") is True and sheets_before > 0
              and del_blocked.get("ok") is False and del_blocked.get("code") == "need_confirm"
              and still_there == sheets_before,
              "made=%s code=%s sheets=%d→%d"
              % (made.get("ok"), del_blocked.get("code"), sheets_before, still_there))
        if still_there > sheets_before - 1:
            # 这一条只是清理现场，失败不该影响判定（表可能压根没建出来）
            try:
                xl.DisplayAlerts = False
                xl.Worksheets("待删表").Delete()
            except Exception:
                pass
            finally:
                xl.DisplayAlerts = True

        # ── 6. fill_range：整列铺公式，COM 读末尾格必须已经是位移后的公式 ──
        # 不再传 confirm：覆盖 B1:B5（其中 B1 有内容）现在直接执行，ADR-049
        fill = call(port, token, "apply_ops", {
            "dry_run": False,
            "ops": [{"op": "fill_range", "source": "B1", "target": "B1:B5"}],
        })
        time.sleep(0.3)
        tail_formula = str(ws.Cells(5, 2).Formula)
        check("fill_range", fill.get("ok") and tail_formula == "=A5*2",
              "B5=%s detail=%s" % (tail_formula, json.dumps(fill.get("detail"), ensure_ascii=False)))

        # ── 6b. 便捷工具：write_range / set_formula 折成一条 op 走 apply_ops ──
        # 这两个工具的 confirm 字段已经删掉（绑定器拒收未知字段），再传就是 invalid_args
        wr = call(port, token, "write_range", {
            "address": "E1:E2", "values": [[111], [222]], "dry_run": False})
        time.sleep(0.2)
        check("write_range", wr.get("ok") and float(ws.Cells(1, 5).Value) == 111,
              "E1=%s detail=%s" % (ws.Cells(1, 5).Value, json.dumps(wr.get("detail"), ensure_ascii=False)[:120]))

        sf = call(port, token, "set_formula", {
            "address": "F1", "formulas": [["=E1+E2"]], "dry_run": False})
        time.sleep(0.2)
        check("set_formula", sf.get("ok") and str(ws.Cells(1, 6).Formula) == "=E1+E2",
              "F1=%s detail=%s" % (ws.Cells(1, 6).Formula, json.dumps(sf.get("detail"), ensure_ascii=False)[:120]))

        # ── 6c. export_pdf：COM 的 ExportAsFixedFormat 一行就能出文件 ──
        pdf = call(port, token, "export_pdf", {"file_name": "verify-bridge.pdf"})
        pdf_path = (pdf.get("detail") or {}).get("path") or ""
        check("export_pdf", pdf.get("ok") and Path(pdf_path).is_file() and Path(pdf_path).stat().st_size > 1000,
              pdf_path)


        # ── 6d. export_sheet：单表导出，当前工作簿不能被改名存走 ──
        book_before = str(xl.ActiveWorkbook.Name)
        one = call(port, token, "export_sheet", {"sheet": "数据", "file_name": "verify-one", "format": "xlsx"})
        one_path = (one.get("detail") or {}).get("path") or ""
        check("export_sheet",
              one.get("ok") and Path(one_path).is_file() and Path(one_path).stat().st_size > 1000,
              one_path)
        check("export_sheet_keeps_book", str(xl.ActiveWorkbook.Name) == book_before,
              "before=%s after=%s" % (book_before, xl.ActiveWorkbook.Name))

        # ── 6e. 同一批里 建表 + 写内容 + 调列宽：必须一次成功 ──
        # 这是"建表另起一批白花一轮"的根因：规划跑在批前状态上，新表那时还不存在。
        # 判据用 COM 独立读回，不看工具自己回的 ok。
        combo = call(port, token, "apply_ops", {
            "ops": [
                {"op": "create_sheet", "name": "同批建表"},
                {"op": "set_values", "address": "同批建表!A1:B2",
                 "values": [["k", "v"], ["甲", 1]]},
                {"op": "set_col_width", "sheet": "同批建表", "columns": [1, 2], "width": 14},
                {"op": "freeze_panes", "sheet": "同批建表", "rows": 1, "cols": 0},
            ],
        })
        time.sleep(0.3)
        inline_sheet = None
        try:
            inline_sheet = xl.Sheets("同批建表")
            inline_values = (str(inline_sheet.Cells(1, 1).Value), inline_sheet.Cells(2, 2).Value)
            inline_width = float(inline_sheet.Columns(1).ColumnWidth)
        except Exception as exc:  # noqa: BLE001
            inline_values, inline_width = ("", None), 0.0
            print("     读取同批建表失败：%s" % exc)

        check("create_sheet_inline",
              combo.get("ok") and inline_values[0] == "k" and float(inline_values[1] or 0) == 1,
              json.dumps(combo.get("detail"), ensure_ascii=False)[:220])
        check("create_sheet_inline_width", abs(inline_width - 14) < 0.6, "width=%.2f" % inline_width)

        # 新表的空地址必须被拦住：新表 UsedRange 只有 A1，写进去就是错地方
        blank = call(port, token, "apply_ops", {
            "ops": [
                {"op": "create_sheet", "name": "同批建表2"},
                {"op": "set_values", "sheet": "同批建表2", "values": [["x"]]},
            ],
        })
        check("create_sheet_inline_needs_address",
              not blank.get("ok") and blank.get("code") == "invalid_args",
              "code=%s" % blank.get("code"))

        # ── 8a. P0-4 失败详情：近似 op 名 + hints 与 COM 读到的真实表名对账 ──
        typo = call(port, token, "apply_ops", {
            "ops": [{"op": "set_col_widht", "columns": [1], "width": 12}],
        })
        typo_hints = (typo.get("detail") or {}).get("hints") or {}
        typo_near = typo_hints.get("did_you_mean") or []
        check("preflight_typo_did_you_mean",
              not typo.get("ok") and typo.get("code") == "invalid_args"
              and bool(typo_near) and typo_near[0] == "set_col_width",
              "code=%s near=%r" % (typo.get("code"), typo_near[:2]))

        missing_sheet = call(port, token, "apply_ops", {
            "dry_run": True,
            "ops": [{"op": "set_values", "sheet": "没有这张表", "address": "A1", "values": [["x"]]}],
        })
        ms_failures = ((missing_sheet.get("detail") or {}).get("failures") or [])
        ms_first = ms_failures[0] if ms_failures else {}
        ms_avail = ms_first.get("available") or {}
        com_sheets = [str(xl.Worksheets(i).Name) for i in range(1, int(xl.Worksheets.Count) + 1)]
        check("failure_available_sheets_matches_com",
              bool(com_sheets) and set(ms_avail.get("sheets") or []) == set(com_sheets),
              "hints=%r com=%r" % (ms_avail.get("sheets"), com_sheets))
        check("failure_valid_range_and_usage",
              "A1" in (ms_first.get("valid_range") or {}).get("address", "")
              and (ms_first.get("usage") or {}).get("guide") == "writing"
              and any(f.get("name") == "address"
                      for f in ((ms_first.get("usage") or {}).get("fields") or [])),
              json.dumps(ms_first, ensure_ascii=False)[:180])

        xl.DisplayAlerts = False
        for name in ("同批建表2", "同批建表"):
            try:
                xl.Sheets(name).Delete()
            except Exception:
                pass

        misc = call(port, token, "apply_ops", {
            "dry_run": False,
            "confirm": True,
            "ops": [
                {"op": "set_row_height", "at": 1, "count": 1, "height": 24},
                {"op": "set_note", "address": "C1", "text": "第一个城市"},
                {"op": "set_rows_hidden", "at": 5, "count": 1, "hidden": True},
            ],
        })
        time.sleep(0.3)
        row_height = float(ws.Rows(1).RowHeight)
        note = str(ws.Range("C1").Comment.Text()) if ws.Range("C1").Comment is not None else ""
        hidden = bool(ws.Rows(5).Hidden)
        check("op_row_height", abs(row_height - 24) < 0.6, "height=%.2f" % row_height)
        check("op_note", "第一个城市" in note, "note=%r" % note)
        check("op_hidden_row", hidden, "hidden=%s" % hidden)

        # ── 8. read_sheet_features：必须读出刚才设的条件格式 / 验证 / 名称 ──
        feats = call(port, token, "read_sheet_features", {"sheet": "数据"})
        fdetail = feats.get("detail") or {}
        check("features_conditions", len(fdetail.get("conditional_formats") or []) >= 1,
              "conditions=%d" % len(fdetail.get("conditional_formats") or []))
        check("features_validation", len(fdetail.get("validations") or []) >= 1,
              "validations=%d" % len(fdetail.get("validations") or []))
        check("features_names", any(n.get("name") == "单价列" for n in (fdetail.get("defined_names") or [])),
              "names=%s" % [n.get("name") for n in (fdetail.get("defined_names") or [])])
        check("features_hidden_row", bool(fdetail.get("hidden_rows")), "hidden=%s" % fdetail.get("hidden_rows"))

        # ── 8b. 写进去的公式算错了，apply_ops 必须自己发现并说出来 ──
        bad = call(port, token, "apply_ops", {
            "dry_run": False, "confirm": True,
            "ops": [{"op": "set_formulas", "address": "J1", "formulas": [["=1/0"]]}],
        })
        bad_errors = (bad.get("detail") or {}).get("formula_errors") or []
        check("write_error_detected",
              bool(bad_errors) and "#DIV/0!" in json.dumps(bad_errors, ensure_ascii=False),
              json.dumps(bad_errors, ensure_ascii=False)[:160])
        ws.Range("J1").ClearContents()

        # ── 9. trace_dependents：B 列公式引用 A 列，改 A5 要能列出来 ──
        deps = call(port, token, "trace_dependents", {"address": "A5", "sheet": "数据"})
        dep_items = (deps.get("detail") or {}).get("items") or []
        check("trace_dependents", deps.get("ok") and any(i.get("address") == "B5" for i in dep_items),
              "items=%s" % [i.get("address") for i in dep_items])

        # ── 10. 命令行：子进程读同一张表，证明对外通道能独立工作 ──
        cli = subprocess.run(
            [str(CLI), "read", "A1:C2", "--sheet", "数据"],
            capture_output=True, text=True, encoding="utf-8", timeout=90,
            env={**os.environ, "OFFICEAI_CLI_TEST": "1"})
        check("cli_read", cli.stdout.find("北京") >= 0 and cli.returncode == 0,
              "rc=%s out=%r err=%r" % (cli.returncode, cli.stdout[:80], cli.stderr[:80]))

        # ── 11. MCP：握手 + 列工具（本地生成，不需要 Excel） ──
        mcp_input = "\n".join([
            json.dumps({"jsonrpc": "2.0", "id": 1, "method": "initialize", "params": {}}),
            json.dumps({"jsonrpc": "2.0", "id": 2, "method": "tools/list", "params": {}}),
        ]) + "\n"
        mcp = subprocess.run([str(CLI), "mcp"], input=mcp_input, capture_output=True,
                             text=True, encoding="utf-8", timeout=60)
        mcp_lines = [json.loads(line) for line in mcp.stdout.splitlines() if line.strip()]
        ok_init = mcp_lines and mcp_lines[0].get("result", {}).get("serverInfo", {}).get("name") == "officeai"
        ok_tools = len(mcp_lines) > 1 and len(mcp_lines[1].get("result", {}).get("tools") or []) >= 20
        check("mcp_initialize", bool(ok_init), mcp.stdout[:120])
        check("mcp_tools_list", ok_tools, "count=%d" % (len(mcp_lines[1]["result"]["tools"]) if ok_tools else -1))

        # ── 12. 撤销：把刚才那批改回去（journal 记的是改动前值） ──
        undo = call(port, token, "apply_ops", {"dry_run": True, "ops": []})
        check("dry_run_guard", not undo.get("ok"), "空 ops 必须被拒：" + str(undo.get("code")))

        # ── 12b. undo 工具：写 → 撤 → COM 读回原值 ──
        # 写一个原本空的格子，这样不需要覆盖确认；撤销后应该回到空
        ws.Range("K1").ClearContents()
        time.sleep(0.2)

        wrote = call(port, token, "apply_ops", {
            "ops": [{"op": "set_cell", "address": "K1", "value": "临时写的"}],
        })
        task = (wrote.get("detail") or {}).get("journal")
        time.sleep(0.2)
        check("undo_write_first",
              wrote.get("ok") and bool(task) and str(ws.Range("K1").Value) == "临时写的",
              "journal=%r K1=%r" % (task, ws.Range("K1").Value))

        # 预览：一个字不改
        preview = call(port, token, "undo", {})
        time.sleep(0.2)
        check("undo_preview_no_change",
              preview.get("ok") and str(ws.Range("K1").Value) == "临时写的",
              "K1=%r detail=%s" % (ws.Range("K1").Value,
                                   json.dumps(preview.get("detail"), ensure_ascii=False)[:140]))

        restored = call(port, token, "undo", {"confirm": True})
        time.sleep(0.2)
        check("undo_applied",
              restored.get("ok") and ws.Range("K1").Value in (None, ""),
              "K1=%r detail=%s" % (ws.Range("K1").Value,
                                   json.dumps(restored.get("detail"), ensure_ascii=False)[:140]))

        missing = call(port, token, "undo", {"task_id": "pane-19990101-000000:99", "confirm": True})
        check("undo_unknown_task", not missing.get("ok") and missing.get("code") == "invalid_args",
              "code=%s" % missing.get("code"))

        # ── 13. 查修闭环：check_workbook 的 suggest 原样提交 → COM 读回列宽 → 再 check ──
        # 造脏：把 M 列压到 3 字符宽，写一段长中文，必然报 col_too_narrow_probable
        ws.Range("M1").Value = "这是一个很长很长的中文表头用来触发列宽不足的提醒"
        ws.Columns(13).ColumnWidth = 3
        time.sleep(0.2)

        cw = call(port, token, "check_workbook", {"sheet": ws.Name})
        cw_detail = cw.get("detail") or {}
        narrow = [i for i in (cw_detail.get("warnings") or [])
                  if i.get("rule") == "col_too_narrow_probable"]
        suggests = [i["suggest"] for i in narrow if isinstance(i.get("suggest"), dict)]

        check("check_suggest_present",
              cw.get("ok") is True and len(narrow) >= 1 and len(suggests) == len(narrow),
              "fixable=%s warnings=%s" % (cw_detail.get("fixable"),
                                          json.dumps(cw_detail.get("warnings"), ensure_ascii=False)[:200]))
        check("check_rules_single_source",
              "col_too_narrow_probable" in (cw_detail.get("rules") or []),
              "rules=%s" % (cw_detail.get("rules"),))

        if suggests:
            # 不经任何改写，整批原样塞进 ops[]
            applied = call(port, token, "apply_ops", {"ops": suggests})
            time.sleep(0.2)
            col, want = suggests[0]["columns"][0], float(suggests[0]["width"])
            got = float(ws.Columns(col).ColumnWidth)
            check("suggest_applied_com_readback",
                  applied.get("ok") is True and abs(got - want) < 0.6,
                  "col=%s want=%s got=%s detail=%s" % (col, want, got,
                      json.dumps(applied.get("detail"), ensure_ascii=False)[:140]))

            again = call(port, token, "check_workbook", {"sheet": ws.Name})
            again_rules = {i.get("rule") for i in ((again.get("detail") or {}).get("warnings") or [])}
            check("suggest_check_cleared", "col_too_narrow_probable" not in again_rules,
                  "rules=%s" % sorted(again_rules))
        else:
            check("suggest_applied_com_readback", False, "没拿到 suggest，跳过")
            check("suggest_check_cleared", False, "没拿到 suggest，跳过")

        # ── 18. P2 / ADR-043：新 check 规则 + 外链三工具 + find_cells 精筛 ──
        # 一律 COM 独立读回对账；工具自称成功不算数。
        import zipfile

        p2_rules = {"missing_sheet_ref", "broken_defined_name", "chart_range_off_data"}
        tmpdir = Path(os.environ.get("TEMP", ".")) / ("officeai_p2_%d" % int(time.time()))
        tmpdir.mkdir(parents=True, exist_ok=True)

        # 18a 干净簿：正常定义名称 + 源范围正确的图表 + 数据，三条新规则零误报
        clean = xl.Workbooks.Add()
        cs = clean.Worksheets(1)
        cs.Name = "干净"
        for r in range(1, 11):
            cs.Cells(r, 1).Value = r * 10
        clean.Names.Add("正常名称", "=干净!$A$1:$A$10")
        cco = cs.ChartObjects().Add(300, 20, 300, 160)
        cco.Chart.ChartType = 51                       # xlColumnClustered
        cco.Chart.SetSourceData(cs.Range("A1:A10"))  # 与数据同范围，不该报
        cs.Activate()
        clean_res = call(port, token, "check_workbook", {})
        clean_detail = clean_res.get("detail") or {}
        clean_hit = {i.get("rule") for i in (clean_detail.get("errors") or [])}
        clean_hit |= {i.get("rule") for i in (clean_detail.get("warnings") or [])}
        check("p2_clean_no_false_positive",
              clean_res.get("ok") is True and not (clean_hit & p2_rules),
              "unexpected=%s" % sorted(clean_hit & p2_rules))

        # 18b 三种脏各自报出（每一种都先用 COM 确认脏真的造出来了）
        dirty = xl.Workbooks.Add()
        ds = dirty.Worksheets(1)
        ds.Name = "脏表"
        for r in range(1, 11):
            ds.Cells(r, 1).Value = r * 10

        victim = dirty.Worksheets.Add()
        victim.Name = "将被删"
        victim.Range("A1").Value = 7
        ds.Range("B1").Formula = "='将被删'!A1"
        victim.Delete()
        ref_after = str(ds.Range("B1").Formula)
        check("p2_missing_ref_com_setup", "#REF!" in ref_after, "formula=%s" % ref_after)

        dirty.Names.Add("断的名称", "='没这张表'!$B$2")
        name_ref = str(dirty.Names.Item("断的名称").RefersTo)
        check("p2_broken_name_com_setup", "没这张表" in name_ref, "refers=%s" % name_ref)

        ds.Activate()
        dco = ds.ChartObjects().Add(300, 20, 300, 160)
        dco.Chart.ChartType = 51
        dco.Chart.SetSourceData(ds.Range("A1:A5"))   # 数据已到 A10
        series_formula = str(dco.Chart.SeriesCollection(1).Formula)
        check("p2_chart_off_com_setup", "$A$1:$A$5" in series_formula,
              "series=%s" % series_formula)

        ds.Activate()
        dres = call(port, token, "check_workbook", {})
        dirty_rules = {i.get("rule") for i in ((dres.get("detail") or {}).get("errors") or [])}
        for rule in sorted(p2_rules):
            check("p2_reports_" + rule, rule in dirty_rules, "rules=%s" % sorted(dirty_rules))

        # 18c 外链三工具：源簿必须关闭（探测：同实例打开时 UpdateLink 报「方法无效」）
        src_path = tmpdir / "src.xlsx"
        src_book = xl.Workbooks.Add()
        src_book.Worksheets(1).Range("A1").Value = 42
        src_book.SaveAs(str(src_path), FileFormat=51)
        src_book.Close(SaveChanges=False)

        link_book = xl.Workbooks.Add()
        ls = link_book.Worksheets(1)
        ls.Name = "外链"
        ls.Range("B1").Formula = "='%s\\[src.xlsx]Sheet1'!$A$1" % tmpdir
        ls.Activate()
        com_sources = link_book.LinkSources(1)
        check("p2_link_com_setup",
              bool(com_sources) and float(ls.Range("B1").Value) == 42.0,
              "sources=%s value=%s" % (com_sources, ls.Range("B1").Value))

        link_path = tmpdir / "main.xlsx"
        link_book.SaveAs(str(link_path), FileFormat=51)
        with zipfile.ZipFile(link_path) as zf:
            ext_before = [n for n in zf.namelist() if "externallink" in n.lower()]
        check("p2_link_parts_before_break", bool(ext_before), "parts=%s" % ext_before)

        rl = call(port, token, "read_links", {})
        rl_detail = rl.get("detail") or {}
        rl_links = rl_detail.get("links") or []
        check("p2_read_links",
              rl.get("ok") is True and rl_detail.get("count") == 1
              and len(rl_links) == 1 and rl_links[0].get("path") == str(com_sources[0]),
              "detail=%s" % json.dumps(rl_detail, ensure_ascii=False)[:200])

        # 第二个独立 Excel 实例改源值，避免同实例打开时 Excel 自动把主簿也刷了
        xl2 = win32.DispatchEx("Excel.Application")
        xl2.Visible = False
        xl2.DisplayAlerts = False
        try:
            s2 = xl2.Workbooks.Open(str(src_path))
            s2.Worksheets(1).Range("A1").Value = 777
            s2.Save()
            s2.Close(SaveChanges=False)
        finally:
            xl2.Quit()

        before_update = float(ls.Range("B1").Value)
        ul = call(port, token, "update_links", {})
        after_update = float(ls.Range("B1").Value)
        check("p2_update_links_com_readback",
              ul.get("ok") is True and before_update == 42.0 and after_update == 777.0,
              "before=%s after=%s detail=%s" % (before_update, after_update, ul.get("detail")))

        bl0 = call(port, token, "break_links", {})
        check("p2_break_links_needs_confirm",
              bl0.get("ok") is False and bl0.get("code") == "need_confirm"
              and str(ls.Range("B1").Formula).startswith("="),
              "code=%s formula=%s" % (bl0.get("code"), ls.Range("B1").Formula))

        bl = call(port, token, "break_links", {"confirm": True})
        formula_after = str(ls.Range("B1").Formula)
        has_formula_after = bool(ls.Range("B1").HasFormula)
        value_after = float(ls.Range("B1").Value)
        sources_after = link_book.LinkSources(1)
        check("p2_break_links_com_readback",
              bl.get("ok") is True and not has_formula_after
              and value_after == 777.0 and not sources_after,
              "formula=%s has_formula=%s value=%s sources=%s"
              % (formula_after, has_formula_after, value_after, sources_after))

        link_book.Save()
        with zipfile.ZipFile(link_path) as zf:
            ext_after = [n for n in zf.namelist() if "externallink" in n.lower()]
        check("p2_break_links_removes_parts", not ext_after, "parts=%s" % ext_after)

        # 18d find_cells：五类格子各一个，且故意把「类型」表设成非活动表
        # （03 章记过：某些 Range 属性在非活动表上批量读会整块返回空）
        type_book = xl.Workbooks.Add()
        ts = type_book.Worksheets(1)
        ts.Name = "类型"
        ts.Range("A1").Formula = "=1+1"        # formula
        ts.Range("A2").Formula = "=NA()"       # error
        ts.Range("A3").Value = 3.5             # number
        ts.Range("A4").Value = "纯文本"         # text
        ts.Range("A6").Value = 0               # 撑开 UsedRange，A5 才是扫描区内的空格
        other = type_book.Worksheets.Add()
        other.Name = "别的活动表"
        other.Activate()

        for where, want in {
            "formula": {"A1"},
            "error": {"A2"},
            "number": {"A3", "A6"},
            "text": {"A4"},
            "empty": {"A5"},
        }.items():
            res = call(port, token, "find_cells", {"sheet": "类型", "where": where})
            items = (res.get("detail") or {}).get("items") or []
            got = {i.get("address") for i in items}
            check("p2_where_" + where,
                  res.get("ok") is True and got == want,
                  "want=%s got=%s" % (sorted(want), sorted(got)))

        st = call(port, token, "find_cells", {"sheet": "类型", "stats": True})
        sd = st.get("detail") or {}
        cnt = sd.get("counts") or {}
        check("p2_stats_no_items",
              st.get("ok") is True and sd.get("mode") == "stats"
              and (sd.get("items") or []) == [],
              "items=%s" % (sd.get("items"),))
        check("p2_stats_counts_sum",
              sum(int(v) for v in cnt.values()) == int(sd.get("scanned_cells") or 0)
              and cnt.get("formula") == 1 and cnt.get("error") == 1
              and cnt.get("number") == 2 and cnt.get("text") == 1
              and cnt.get("empty") == 1,
              "counts=%s scanned=%s" % (cnt, sd.get("scanned_cells")))
        check("p2_stats_no_cell_content",
              "纯文本" not in json.dumps(st, ensure_ascii=False),
              "envelope=%s" % json.dumps(st, ensure_ascii=False)[:160])

        # ── 19. composer 选区 chip 的宿主侧数据源（ADR-051）──
        # 页面显示的 a1 / 表头名不是宿主自称：拿 COM 的 Selection.Address 对账，
        # 并量两件容易错的事：点列头的一百万行要收窄、单格不该挂 chip。
        chip_sheet = type_book.Worksheets.Add()
        chip_sheet.Name = "选区验收"
        chip_sheet.Range("A1").Value = "金额"
        chip_sheet.Range("B1").Value = "月份"
        chip_sheet.Range("A2").Value = 12
        chip_sheet.Range("B2").Value = "一月"
        chip_sheet.Activate()

        chip_sheet.Range("A1:B2").Select()
        com_addr = str(xl.Selection.Address).replace("$", "")
        s1 = get(port, token, "/selection")
        check("chip_selection_block_com_readback",
              s1.get("a1") == com_addr == "A1:B2"
              and s1.get("rows") == 2 and s1.get("cols") == 2
              and s1.get("has") is True and s1.get("clamped") is False,
              "host=%s com=%s rows=%s cols=%s" % (s1.get("a1"), com_addr,
                                                   s1.get("rows"), s1.get("cols")))

        chip_sheet.Range("A:A").Select()          # 点列头：A1:A1048576
        s2 = get(port, token, "/selection")
        check("chip_selection_whole_column_clamped",
              s2.get("clamped") is True and s2.get("a1") == "A1:A2"
              and "1048576" not in str(s2.get("a1")),
              "a1=%s clamped=%s" % (s2.get("a1"), s2.get("clamped")))
        check("chip_selection_column_header_name",
              s2.get("column_names") == ["金额"],
              "names=%s" % (s2.get("column_names"),))
        check("chip_selection_sheet_name",
              s2.get("sheet") == "选区验收" and s2.get("host") == "excel",
              "sheet=%s host=%s" % (s2.get("sheet"), s2.get("host")))

        chip_sheet.Range("A1").Select()           # 单格：不挂 chip
        s3 = get(port, token, "/selection")
        check("chip_selection_single_cell_hidden",
              s3.get("has") is False and s3.get("a1") == "A1",
              "has=%s a1=%s" % (s3.get("has"), s3.get("a1")))

        # ── 20. 回滚（ADR-054）：跨轮也能退，凭据在盘上 ──
        # 判据三条，全用 COM 读回单元格值：退完必须逐字回到写之前；
        # 退过一次就作废；没有凭据不许造点（挂点不动的按钮比不挂更糟）。
        # op 名与字段照 OpCatalog 真源（set_values + address），别手写第二份词表。
        rb_sheet = xl.Worksheets.Add()
        rb_sheet.Name = "回滚验收"
        rb_sheet.Range("A1:C2").Value2 = (("甲", "乙", "丙"), ("1", "2", "3"))
        rb_before = _grid(rb_sheet.Range("A1:C2"))

        w1 = call(port, token, "apply_ops", {
            "ops": [{"op": "set_values", "sheet": "回滚验收", "address": "A1:C2",
                     "values": [["甲改", "乙改", "丙改"], ["11", "22", "33"]]}],
        })
        d1 = w1.get("detail") or {}
        task1 = d1.get("journal")
        check("rollback_write_has_journal",
              isinstance(task1, str) and ":" in task1,
              "journal=%r" % task1)
        check("rollback_write_really_written",
              _grid(rb_sheet.Range("A1:C2")) != rb_before,
              "com=%s" % _grid(rb_sheet.Range("A1:C2")))

        prep = post(port, token, "/rollback",
                    {"turn": 0, "prepare": True, "ids": [task1]})
        check("rollback_prepare_records_point", prep.get("ok") is True,
              "resp=%s" % json.dumps(prep, ensure_ascii=False)[:140])

        done = post(port, token, "/rollback", {"turn": 0})
        check("rollback_done_ok", done.get("ok") is True,
              "resp=%s" % json.dumps(done, ensure_ascii=False)[:160])
        check("rollback_com_values_restored",
              _grid(rb_sheet.Range("A1:C2")) == rb_before,
              "com=%s expect=%s" % (_grid(rb_sheet.Range("A1:C2")), rb_before))

        again = post(port, token, "/rollback", {"turn": 0})
        check("rollback_consumed_after_use", again.get("ok") is False,
              "resp=%s" % json.dumps(again, ensure_ascii=False)[:120])

        zero = post(port, token, "/rollback", {"turn": 9, "prepare": True, "ids": []})
        check("rollback_needs_reversible_batch", zero.get("ok") is not True,
              "resp=%s" % json.dumps(zero, ensure_ascii=False)[:120])

        # ── 21. WebMessage 真通道注入（ADR-054 收尾）──
        # POST /pane 让页面执行 window.chrome.webview.postMessage(...)，不绕开 OnWebMessage、
        # 不另写分支实现。判据一律独立读回落盘文件 / jsonl，不看宿主自称。
        att_root = ROOT / "users" / "attachments"
        before_dirs = ({p.name for p in att_root.iterdir() if p.is_dir()}
                       if att_root.exists() else set())
        marker_text = "Excel 的 WebMessage 注入通道验过了：这行字必须能从盘上读回来。"
        bad = post(port, token, "/pane", {"text": "没有 type 不该被派发"})
        check("pane_inject_requires_type", bad.get("ok") is not True,
              "resp=%s" % json.dumps(bad, ensure_ascii=False)[:120])
        inj_attach = post(port, token, "/pane", {
            "type": "attach", "name": "wv2-inject-excel.txt", "text": marker_text,
        })
        check("pane_inject_attach_dispatched",
              inj_attach.get("ok") is True and inj_attach.get("type") == "attach",
              "resp=%s" % json.dumps(inj_attach, ensure_ascii=False)[:120])

        new_att = None
        for _ in range(60):
            dirs = ({p.name for p in att_root.iterdir() if p.is_dir()}
                    if att_root.exists() else set())
            for name in sorted(dirs - before_dirs):
                f = att_root / name / "extracted.txt"
                try:
                    if f.exists() and f.read_text(encoding="utf-8") == marker_text:
                        new_att = att_root / name
                        break
                except OSError:
                    pass
            if new_att:
                break
            time.sleep(0.1)
        check("pane_inject_attach_file_readback", new_att is not None,
              "new_dirs=%s" % sorted(({p.name for p in att_root.iterdir() if p.is_dir()}
                                      if att_root.exists() else set()) - before_dirs))

        chats_dir = ROOT / "users" / "chats"
        before_rows: dict[str, int] = {}
        if chats_dir.exists():
            for p in chats_dir.glob("*.jsonl"):
                before_rows[p.name] = len(p.read_text(encoding="utf-8").splitlines())

        injected_meta = {
            "scope": {"host": "excel", "a1": "B2:D9", "rows": 8, "cols": 3},
            "attachments": [{"id": "att-inject", "name": "wv2-inject-excel.txt"}],
        }
        question = "只回一句：收到"
        inj_chat = post(port, token, "/pane", {
            "type": "chat", "text": question, "meta": injected_meta,
        })
        check("pane_inject_chat_dispatched", inj_chat.get("ok") is True,
              "resp=%s" % json.dumps(inj_chat, ensure_ascii=False)[:120])

        landed = None
        for _ in range(200):
            for p in chats_dir.glob("*.jsonl"):
                for line in p.read_text(encoding="utf-8").splitlines()[before_rows.get(p.name, 0):]:
                    try:
                        row = json.loads(line)
                    except json.JSONDecodeError:
                        continue
                    if row.get("role") == "user" and question in str(row.get("text", "")):
                        landed = row
                        break
                if landed:
                    break
            if landed:
                break
            time.sleep(0.1)
        check("pane_inject_chat_row_landed", landed is not None,
              "chats=%s" % [p.name for p in chats_dir.glob("*.jsonl")][:6])
        if landed:
            check("pane_inject_chat_meta_readback",
                  landed.get("meta") == injected_meta,
                  "meta=%s" % json.dumps(landed.get("meta"), ensure_ascii=False)[:180])
            check("pane_inject_chat_meta_not_in_text",
                  "B2:D9" not in str(landed.get("text", "")),
                  "text=%r" % str(landed.get("text", ""))[:80])

        # 注入 attach_remove（ADR-056）：附件 chip 的 × 必须真删落盘目录，判据看盘不看自称
        if new_att:
            rm = post(port, token, "/pane", {"type": "attach_remove", "id": new_att.name})
            check("pane_inject_attach_remove_dispatched", rm.get("ok") is True,
                  "resp=%s" % json.dumps(rm, ensure_ascii=False)[:140])
            for _ in range(60):
                if not new_att.exists():
                    break
                time.sleep(0.1)
            check("pane_inject_attach_remove_file_gone", not new_att.exists(),
                  "dir=%s exists=%s" % (new_att.name, new_att.exists()))

        if new_att and new_att.exists():
            try:
                for f in new_att.iterdir():
                    f.unlink()
                new_att.rmdir()
            except OSError:
                pass

        # ── 22. 换侧通道（ADR-061）──
        # 判据不看回包说了什么，看宿主自己落的 move_pane：里面的 result 是**读回来**的停靠码，
        # 不是"我以为设成了什么"。曾经这里永远 unsupported——Core 用 pane.GetType() 反射找
        # DockPosition，而 RCW 的类型是 System.__ComObject，压根没有那个属性。
        def diag_rows(after: int) -> list:
            if not DIAG.is_file():
                return []
            rows = []
            with io.open(DIAG, encoding="utf-8") as fh:
                for n, line in enumerate(fh):
                    if n < after or not line.strip():
                        continue
                    try:
                        rows.append(json.loads(line))
                    except ValueError:
                        pass
            return rows

        def diag_count() -> int:
            if not DIAG.is_file():
                return 0
            with io.open(DIAG, encoding="utf-8") as fh:
                return sum(1 for _ in fh)

        layout = ROOT / "users" / "pane-layout.json"

        def saved_side() -> str:
            try:
                return json.loads(layout.read_text(encoding="utf-8")).get("side")
            except Exception:  # noqa: BLE001 - 文件不在就是默认右侧
                return None

        before_side = saved_side()

        def move_and_wait(side: str) -> dict:
            mark = diag_count()
            post(port, token, "/pane", {"type": "pane_side", "side": side})
            deadline = time.time() + 20
            while time.time() < deadline:
                for row in diag_rows(mark):
                    if row.get("event") == "move_pane" and row.get("to") == side:
                        return row
                time.sleep(0.1)
            return {}

        left_row = move_and_wait("left")
        check("pane_side_left_logged", bool(left_row),
              "日志里没有 move_pane to=left：页面→宿主这条通道没走通")
        check("pane_side_left_supported", left_row.get("result") == "left",
              "result=%s pane_type=%s restrict=%s"
              % (left_row.get("result"), left_row.get("pane_type"), left_row.get("restrict")))
        # 读回对账：side_now 也是强类型读出来的值，和 result 声明的一致才算真挪过去了
        check("pane_side_left_readback",
              left_row.get("side_now") == "left" and saved_side() == "left",
              "side_now=%s saved=%s" % (left_row.get("side_now"), saved_side()))

        right_row = move_and_wait("right")
        check("pane_side_right_supported", right_row.get("result") == "right",
              "result=%s restrict=%s" % (right_row.get("result"), right_row.get("restrict")))
        check("pane_side_right_readback",
              right_row.get("side_now") == "right" and saved_side() == "right",
              "side_now=%s saved=%s" % (right_row.get("side_now"), saved_side()))

        # 别把自己的实验留给用户：偏好必须回到他原来那一侧
        if before_side is not None and saved_side() != before_side:
            post(port, token, "/pane",
                 {"type": "pane_side", "side": before_side or "right"})
            time.sleep(0.6)
        check("pane_side_pref_restored", saved_side() in (before_side, "right"),
              "before=%s after=%s" % (before_side, saved_side()))

    finally:
        try:
            if not args.keep and xl is not None:
                xl.DisplayAlerts = False
                xl.Quit()
        except Exception:
            pass

        if excel_pid and not args.keep:
            # Quit 之后 xll 还要几秒才释放；不清理会让下一次 build 直接失败
            time.sleep(4)
            try:
                subprocess.run(["taskkill", "/PID", str(excel_pid), "/F"], capture_output=True, timeout=20)
            except Exception:
                pass

        # 还原用户的 pane-layout.json（含 side 偏好那几条实验留下的痕迹）
        layout_guard.__exit__(None, None, None)

    RESULT.parent.mkdir(parents=True, exist_ok=True)
    RESULT.write_text(json.dumps({"failed": _failed, "passed": len(_failed) == 0}, ensure_ascii=False, indent=2),
                      encoding="utf-8")

    print()
    print("ALL EXCEL CHECKS PASSED" if not _failed else "FAILED %d: %s" % (len(_failed), ", ".join(_failed)))
    return 0 if not _failed else 1


if __name__ == "__main__":
    sys.exit(main())
