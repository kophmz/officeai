# -*- coding: utf-8 -*-
"""P1 自动验收：在真实 Excel 里加载 OfficeAI.ExcelAddIn 的 xll，验证
CTP + WebView2 + WebMessage、Core 资产被调用、以及「读选区 → 回答」链路。

本机没有配置 API key，默认在 loopback 起一个 **mock /chat/completions 端点**：
请求体里必须出现选区数据（独立校准），回答是固定中文串。这样整条链路
不花钱、不依赖网络也能自动判定。**这不是真实模型验收**。

用法：
    python tools\\devtools\\verify_excel_addin.py                 # mock 链路（默认）
    python tools\\devtools\\verify_excel_addin.py --reset-log     # 清空 JSONL 再跑
    python tools\\devtools\\verify_excel_addin.py --real           # 用 model.env / 环境变量验真实端点
"""
from __future__ import annotations

import argparse
import json
import os
import subprocess
import sys
import threading
import time
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path

from pane_layout import force_auto_open

ROOT = Path(__file__).resolve().parents[2]
XLL = ROOT / "src/OfficeAI.ExcelAddIn/bin/Debug/net472/OfficeAI.ExcelAddIn-AddIn64.xll"
LOG = ROOT / "logs/excel-addin-probe.jsonl"
RESULT = ROOT / "logs/verify_excel_addin_result.json"
MOCK_CONFIG = ROOT / "logs/probe-model.json"

# check_workbook 的校准用表（由主流程建、跑完随工作簿一起丢弃）
# 5 条真实改表场景，对应 verify_chat 的核心用例。
# 刻意各用独立格/独立属性：一条失败不掩盖下一条，对账也互不干扰。
SCENARIO = [
    "在 A10 写入 100",
    "把 A10 的字体加粗",
    "在 B10 写入公式 =A10*2",
    "把 A10 和 B10 的数字格式设为 0.00",
    "给 A10 和 B10 加一圈外边框",
]

CHECK_DIRTY = "__check_dirty"
CHECK_CLEAN = "__check_clean"

try:
    import pythoncom
    import win32com.client as win32
except ImportError as exc:
    print("缺 pywin32：", exc)
    sys.exit(2)


class MockHandler(BaseHTTPRequestHandler):
    def do_POST(self):  # noqa: N802 (BaseHTTPRequestHandler 的接口名)
        length = int(self.headers.get("Content-Length", 0))
        body = self.rfile.read(length).decode("utf-8", "replace")
        self.server.last_body = body
        reply = {
            "id": "mock-1",
            "object": "chat.completion",
            "model": "mock-model",
            "choices": [{
                "index": 0,
                "message": {"role": "assistant", "content": "已读到选区：北京 上海 广州"},
                "finish_reason": "stop",
            }],
            "usage": {"prompt_tokens": 10, "completion_tokens": 8},
        }
        data = json.dumps(reply, ensure_ascii=False).encode("utf-8")
        self.send_response(200)
        self.send_header("Content-Type", "application/json; charset=utf-8")
        self.send_header("Content-Length", str(len(data)))
        self.end_headers()
        self.wfile.write(data)

    def log_message(self, *args):
        pass


def line_count() -> int:
    if not LOG.exists():
        return 0
    return len(LOG.read_text(encoding="utf-8", errors="replace").splitlines())


def tail(start: int) -> list:
    if not LOG.exists():
        return []
    rows = []
    for line in LOG.read_text(encoding="utf-8", errors="replace").splitlines()[start:]:
        if not line.strip():
            continue
        try:
            rows.append(json.loads(line))
        except Exception:
            pass
    return rows


def wait_rows(start: int, pred, timeout: float) -> list:
    end = time.time() + timeout
    while time.time() < end:
        rows = tail(start)
        if pred(rows):
            return rows
        time.sleep(0.25)
    return tail(start)


def ev(rows: list, name: str) -> list:
    return [r for r in rows if r.get("event") == name]


def screenshot() -> str:
    try:
        from PIL import ImageGrab

        time.sleep(0.6)
        out = ROOT / "logs/pane-excel-addin.png"
        ImageGrab.grab().save(out)
        return str(out)
    except Exception as exc:
        return "skipped: %s" % exc


def _pid_alive(pid: int) -> bool:
    """这个 PID 还在不在。用于等 Excel 真正退出，避免下一次构建撞在 xll 被占用上。"""
    try:
        out = subprocess.run(["tasklist", "/FI", "PID eq %d" % pid, "/NH"],
                             capture_output=True, text=True, check=False)
        return str(pid) in (out.stdout or "")
    except Exception:
        return False


def main() -> int:
    ap = argparse.ArgumentParser()
    ap.add_argument("--reset-log", action="store_true")
    ap.add_argument("--no-screenshot", action="store_true")
    ap.add_argument("--page", default="probe", choices=["probe", "app", "scenario"],
                    help="probe = 探针页跑自动化判据；app = 对话页（用户真正用的那个）")
    ap.add_argument("--autotest", default="",
                    help="配合 --page app：页面加载后自动发这句，用结果验证对话页链路")
    ap.add_argument("--real", action="store_true",
                    help="不起 mock；用 model.env / 环境变量里的真实模型端点")
    args = ap.parse_args()

    if args.reset_log and LOG.exists():
        LOG.unlink()

    case = {"xll": str(XLL), "real_model": args.real, "notes": []}
    if not XLL.is_file():
        print("缺 xll：%s（先 dotnet build）" % XLL)
        return 1

    server = None
    if args.real:
        # 真实模式：清掉可能残留的 mock 配置，让加载项走 ModelConfig.FromEnvironment()。
        if MOCK_CONFIG.exists():
            MOCK_CONFIG.unlink()
    else:
        server = ThreadingHTTPServer(("127.0.0.1", 0), MockHandler)
        server.last_body = ""
        threading.Thread(target=server.serve_forever, daemon=True).start()
        endpoint = "http://127.0.0.1:%d" % server.server_address[1]
        MOCK_CONFIG.write_text(json.dumps({"base_url": endpoint, "model": "mock-model"}),
                               encoding="utf-8")
        case["mock_endpoint"] = endpoint

    start = line_count()
    # 验收跑探针页；用户默认加载的是对话页 app.html。
    # 必须在启动 Excel 之前设好——Excel 进程继承这里的环境。
    env_page = args.page
    os.environ["OFFICEAI_PAGE"] = args.page

    # 清掉上一轮的历史：指代测试必须从"没有上下文"开始，否则测的是旧记忆
    try:
        (ROOT / "users/chat-history.json").unlink()
    except OSError:
        pass
    if args.page == "scenario" and not args.autotest:
        args.autotest = "|".join(SCENARIO)
    if args.autotest:
        os.environ["OFFICEAI_AUTOTEST"] = args.autotest

    pythoncom.CoInitialize()
    xl = wb = ws = None
    excel_pid = None

    # ADR-064 之后默认不弹面板；本脚本验的是面板本身，验前把 auto_open 打开，跑完还原
    layout_guard = force_auto_open()
    layout_guard.__enter__()

    try:
        xl = win32.DispatchEx("Excel.Application")

        # 记住自己启动的这个实例的 PID：Quit() 之后 Excel 要好几秒才真正退出，
        # 期间 xll 被占用，下一次 dotnet build 会直接失败（DNA882946527）。
        # DispatchEx 拿到的必定是独立实例，按 PID 清理不会误杀用户自己的 Excel。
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
        ws = wb.Worksheets(1)
        ws.Name = "main"
        # 选区数据放 D1:F2，避开 UDF 用的 A1/B1 与哨兵 C1。
        ws.Range("D1:F2").Value = (("北京", "上海", "广州"), ("10", "20", "30"))

        # 两张检查表，给 check_workbook 做独立校准：
        # dirty = 六类问题各埋一处（表头横向合并不算问题，用它验证"不误报"）；
        # clean = 完全正常，检查结果必须是零问题。
        dirty = wb.Worksheets.Add()
        dirty.Name = CHECK_DIRTY
        dirty.Range("A1:C1").Merge()
        dirty.Range("A1").Value = "检查用表"
        dirty.Range("A2").Value = "#REF!"            # 手打的文本，走字符串比较
        dirty.Range("A3").Value = "=1/0"             # 真错误值，走 Value2 错误码映射
        dirty.Range("B3").Value = "待定"              # placeholder_left
        # 统一用 NumberFormatLocal：NumberFormat 在中文 Excel 下会拒绝 "0.00" 这种串
        dirty.Range("C2").Value = "1"
        dirty.Range("C2").NumberFormatLocal = "0.00"
        dirty.Range("C3").Value = "2"
        dirty.Range("C3").NumberFormatLocal = "0.0000"   # 与 C2 不同 -> inconsistent_format
        dirty.Range("D2").Value = "这是一段很长很长很长的中文内容用来触发列宽告警"
        dirty.Columns("D").ColumnWidth = 3           # col_too_narrow_probable
        dirty.Range("E2").Value = "甲"
        dirty.Range("E2").Font.Bold = True
        dirty.Range("E3").Value = "乙"               # E 列加粗不一致 -> inconsistent_visual_format
        dirty.Range("F2:F3").Merge()                 # 跨行且在数据区 -> merged_in_table

        filter_test = wb.Worksheets.Add()
        filter_test.Name = "__filter_test"
        filter_test.Range("A1:B4").Value = (("甲", "5"), ("乙", "20"), ("丙", "8"), ("丁", "30"))

        pivot_src = wb.Worksheets.Add()
        pivot_src.Name = "__pivot_src"
        pivot_src.Range("A1:B4").Value = (("项目", "工程量"), ("甲", 10), ("乙", 20), ("甲", 30))

        clean = wb.Worksheets.Add()
        clean.Name = CHECK_CLEAN
        clean.Range("A1:C3").Value = (("名称", "数量", "单价"), ("甲", "1", "2.5"), ("乙", "3", "4.5"))
        clean.Columns("A:C").ColumnWidth = 14

        ws.Activate()
        ws.Range("D1:F2").Select()

        case["register_xll"] = bool(xl.RegisterXLL(str(XLL)))

        # ── 对话页模式：只验"用户真正用的那条路" ──
        if args.page in ("app", "scenario"):
            got = wait_rows(
                start,
                lambda rs: any(r.get("event") == "autotest_done" for r in rs),
                240.0,
            )
            done = ev(got, "autotest_done")

            if not args.no_screenshot:
                # 截图抓的是全屏：不把 Excel 提到前台，拍到的就是桌面
                try:
                    xl.Visible = True
                    xl.ActiveWindow.Activate()
                    time.sleep(0.8)
                except Exception:
                    pass
                case["screenshot"] = screenshot()

            if args.page == "app":
                # 两轮的判据：第二轮说的是"刚才那个格子正下方"，
                # **没有历史模型不可能知道是 H5**
                h5 = str(ws.Range("H5").Value2).strip()
                h6 = str(ws.Range("H6").Value2).strip()

                case["app"] = {
                    "replied": len(done) > 0,
                    "tool_calls": int((done[0].get("tool_calls") if done else 0) or 0) >= 1,
                    # 全部用 COM 读回，不看页面自己怎么显示
                    "first_turn": h5 == "一",
                    "second_turn": h6 == "二",
                }
                case["app_detail"] = {
                    "h5": h5,
                    "h6": h6,
                    "tool_calls": (done[0].get("tool_calls") if done else None),
                }

                case["pass"] = all(case["app"].values())
                print("  %-8s %s %s" % ("app", "PASS" if case["pass"] else "FAIL",
                                        {k: v for k, v in case["app"].items() if not v} or ""),
                      flush=True)
                print("  H5=%r  H6=%r  工具=%s" % (h5, h6, case["app_detail"]["tool_calls"]),
                      flush=True)
                RESULT.write_text(json.dumps(case, ensure_ascii=False, indent=2), encoding="utf-8")
                return 0 if case["pass"] else 1

            # ── 场景模式：5 条真实改表，逐项用 COM 对账 ──
            # 公式值要先重算：写入 =A10*2 之后 Value2 可能还是空，不是模型没写
            try:
                xl.Calculation = -4105   # xlCalculationAutomatic
                xl.CalculateFull()
            except Exception:
                pass

            a10 = ws.Range("A10")
            b10 = ws.Range("B10")

            def near(value, expect):
                try:
                    return abs(float(value) - expect) < 1e-6
                except (TypeError, ValueError):
                    return False

            case["scenario"] = {
                "all_replied": len(done) > 0,
                "value": near(a10.Value2, 100),
                "bold": bool(a10.Font.Bold),
                "formula": str(b10.Formula).replace(" ", "").upper() == "=A10*2",
                "formula_value": near(b10.Value2, 200),
                "number_format": "0.00" in str(a10.NumberFormatLocal),
                # 上边框：xlNone = -4142
                "outside_border": int(a10.Borders(9).LineStyle) != -4142,
            }
            case["scenario_detail"] = {
                "a10": a10.Value2, "b10_formula": str(b10.Formula),
                "a10_format": str(a10.NumberFormatLocal),
                "a10_bold": bool(a10.Font.Bold),
                "border": int(a10.Borders(9).LineStyle),
                "b10_value": b10.Value2,
                "tool_calls": (done[0].get("tool_calls") if done else None),
            }

            case["pass"] = all(case["scenario"].values())
            print("  %-9s %s %s" % ("scenario", "PASS" if case["pass"] else "FAIL",
                                     {k: v for k, v in case["scenario"].items() if not v} or ""),
                  flush=True)
            print("  A10=%r B10=%r 格式=%r 工具=%s"
                  % (a10.Value2, str(b10.Formula), str(a10.NumberFormatLocal),
                     case["scenario_detail"]["tool_calls"]), flush=True)
            RESULT.write_text(json.dumps(case, ensure_ascii=False, indent=2), encoding="utf-8")
            return 0 if case["pass"] else 1

        needed = ("core_probe_result", "chat_probe_result", "error_ui_shown")
        rows = wait_rows(
            start,
            lambda rs: all(any(r.get("event") == name for r in rs) for name in needed),
            40.0,
        )

        # 1) 宿主能力
        page = ev(rows, "page_ready")
        case["host"] = {
            "auto_open": len(ev(rows, "auto_open")) > 0,
            "ctp_created": len(ev(rows, "ctp_created")) > 0,
            "webview2_ready": len(ev(rows, "webview2_ready")) > 0,
            "page_ready": len(page) > 0,
            "navigation_ok": any(r.get("is_success") for r in ev(rows, "navigation_completed")),
            "href_ok": any(str(r.get("href", "")).startswith("https://appassets.local/") for r in page),
            "register_xll_ok": case["register_xll"] is True,
            "ribbon_loaded": len(ev(rows, "ribbon_get_custom_ui")) > 0,
        }

        # 2) Core 资产：Prompts / CoreJson / Journal / CoreLog
        cp = ev(rows, "core_probe_result")
        c = cp[0] if cp else {}
        case["core"] = {
            "result_logged": len(cp) > 0,
            "eight_rules": c.get("has_eight_rules") is True,
            "context_joined": c.get("has_context") is True,
            "snake_case": c.get("snake_case") is True,
            "journal_records": c.get("journal_records") == 2,
            "undo_ops": c.get("undo_ops") == 2,
            "undo_reverse": c.get("undo_reverse_address") == "A2",
            "core_log_written": c.get("core_log_written") is True,
        }
        core_logs = sorted((ROOT / "logs").glob("core-*.log"))
        case["core"]["core_log_file_has_entry"] = any(
            "CoreProbe" in p.read_text(encoding="utf-8", errors="replace") for p in core_logs
        )

        # 3) 「读选区 → 回答」链路
        ch = ev(rows, "chat_probe_result")
        m = ch[0] if ch else {}
        reply = str(m.get("reply", ""))
        source = str(m.get("source", ""))
        elapsed = int(m.get("elapsed_ms", 0) or 0)
        tool_calls = int(m.get("tool_calls", 0) or 0)
        steps = int(m.get("steps", 0) or 0)

        # 真实模式的核心判据是 **模型自己决定调工具**（P2 与 P1 的分水岭）：
        # P1 是把 TSV 塞进提示词，模型不调工具也能答对，那种"通过"没有意义。
        # mock 端点不会回 tool_calls，所以只要求链路通、答复非空。
        case["chat"] = {
            "result_logged": len(ch) > 0,
            "ok": m.get("ok") is True,
            "not_skipped": m.get("skipped") is not True,
            "reply_ok": len(reply) > 0,
            # 模型真的调了 read_selection 之类的工具，而不是凭空作答
            "tool_calls_used": tool_calls >= 1 if args.real else tool_calls == 0,
            # 回复里出现了选区数据，说明工具结果真的进了上下文（不是只报了地址）
            "reply_has_selection": ("北京" in reply) if args.real else True,
            "source_expected": source in ("loopback_mock", "configured"),
            # mock 模式下模型不调工具，所以请求体里不会有选区数据；
            # 改为验证 **function schema 真的传给了端点**（P2 的关键证据）。
            "mock_saw_tools": True if args.real
            else ("read_selection" in getattr(server, "last_body", "")
                  and '"tools"' in getattr(server, "last_body", "")),
            "elapsed_ok": 0 < elapsed < 20000,
        }
        case["chat_detail"] = {
            "reply": reply, "tool_calls": tool_calls, "steps": steps,
            "source": source, "elapsed_ms": elapsed, "model": m.get("model"),
            "code": m.get("code"),
        }

        # 8) apply_ops：预演不改动 / 真实改动 / 覆盖要确认 / 形状不符要拒 / journal 留痕
        op = ev(rows, "ops_probe_result")
        o = op[0] if op else {}

        def part(name):
            return o.get(name) or {}

        def _first_failure_code(payload):
            fails = (payload.get("detail") or {}).get("failures") or []
            return fails[0].get("code") if fails else None

        com_a1 = str(ws.Range("A1").Value2)
        journal_dir = ROOT / "users"
        journal_hit = False
        if journal_dir.is_dir():
            for p in sorted(journal_dir.glob("journal-*.jsonl")):
                try:
                    if "set_values" in p.read_text(encoding="utf-8", errors="replace"):
                        journal_hit = True
                        break
                except OSError:
                    pass

        case["ops"] = {
            "dry_ran": part("dry").get("ok") is True,
            "dry_flagged": (part("dry").get("detail") or {}).get("dry_run") is True,
            # 预演之后就立刻读 A1：dry_run 承诺不改动，就必须真的空着
            "dry_left_untouched": str(o.get("dry_left_a1", "")).strip() == "",
            "real_ran": part("real").get("ok") is True,
            "real_applied": int((part("real").get("detail") or {}).get("applied_ops", 0) or 0) == 1,
            # ADR-049：覆盖已有内容直接写（原来这里断言必须先 need_confirm）。
            # 判据改成"放行了 + 回包认了这次覆盖"，两件都要：只看 ok 会被"什么都没写"骗过。
            "overwrite_direct": (part("overwrite_direct").get("ok") is True
                                 and [int(x) for x in
                                      ((part("overwrite_direct").get("detail") or {}).get("overwrote") or [])] == [1]),
            # 数据 2×2 而 address 是 3×3 -> 必须 invalid_args，不能按左上角铺开
            # atomic 下"某条 op 规划失败"整批拒绝，外层码是 need_fix；
            # 具体原因必须落在 detail.failures[0].code = invalid_args 才算判对
            "shape_rejected": (part("shape_mismatch").get("ok") is False
                               and _first_failure_code(part("shape_mismatch")) == "invalid_args"),
            # COM 独立读回：最终值应是那次覆写写进去的
            "com_value_match": com_a1 == "戊",
            "journal_written": journal_hit,
        }
        case["ops_detail"] = {
            "com_a1": com_a1,
            "dry_left_a1": o.get("dry_left_a1"),
            "real_applied": (part("real").get("detail") or {}).get("applied_ops"),
            "journal": (part("real").get("detail") or {}).get("journal"),
            "overwrote": (part("overwrite_direct").get("detail") or {}).get("overwrote"),
            "shape_code": part("shape_mismatch").get("code"),
        }

        # 8b) 后三个 op 直测：条件格式 / 筛选 / 透视表
        o2rows = ev(rows, "ops2_probe_result")
        o2 = o2rows[0] if o2rows else {}

        def part2(name):
            return o2.get(name) or {}

        try:
            condition_count = int(ws.Range("A10").FormatConditions.Count)
        except Exception:
            condition_count = -1

        case["ops2"] = {
            "conditional_ran": part2("conditional").get("ok") is True,
            "conditional_applied": condition_count >= 1,
            "filter_ran": part2("filter").get("ok") is True,
            "filter_applied": bool(filter_test.AutoFilterMode),
            "pivot_ran": part2("pivot").get("ok") is True,
            "pivot_created": int(ws.PivotTables().Count) >= 1,
            # 列名写错必须被拒：不预检就会建出一张少字段的表，而日志一片成功
            "pivot_rejects_bad_field": part2("pivot_bad_field").get("ok") is False,
        }
        case["ops2_detail"] = {
            "conditions": condition_count,
            "pivot_tables": int(ws.PivotTables().Count),
            "pivot_message": part2("pivot").get("message"),
            "bad_field_code": part2("pivot_bad_field").get("code"),
        }

        # 9) 写场景：模型自己用 apply_ops 改表
        #
        # 这是 P3 的分水岭：工具能写，和模型会用工具写，是两件事。
        # 判据是 COM 独立读回的 H1 —— 模型说自己"已经写入"完全不算数。
        wr = ev(rows, "write_probe_result")
        w = wr[0] if wr else {}
        h1_value = str(w.get("h1_value", "")).strip()

        case["write"] = {
            "ran": len(wr) > 0,
            "not_skipped": w.get("skipped") is not True,
            "model_ok": w.get("ok") is True if args.real else True,
            # mock 端点不调工具，所以工具调用与写入只在真实模式下要求
            "tool_calls": (int(w.get("tool_calls", 0) or 0) >= 1) if args.real else True,
            "h1_written": (h1_value == "测试通过") if args.real else True,
        }
        case["write_detail"] = {
            "h1_value": h1_value,
            "tool_calls": w.get("tool_calls"),
            "steps": w.get("steps"),
            "elapsed_ms": w.get("elapsed_ms"),
            "reply": (w.get("reply") or "")[:120],
        }

        # 4) UDF：COM 独立读回
        ws.Range("A1").Formula = "=OA_INFO()"
        ws.Range("B1").Formula = "=OA_CORE()"
        xl.Calculate()
        info = str(ws.Range("A1").Value)
        core_value = str(ws.Range("B1").Value)
        case["udf"] = {
            "oa_info": info.startswith("OfficeAI.ExcelAddIn|net472|"),
            "oa_core": core_value.startswith("core:") and core_value.endswith(":ok"),
            "oa_info_value": info,
            "oa_core_value": core_value,
        }

        # 5) 异常兜底 + Excel 存活
        ce = ev(rows, "caught_exception")
        eu = ev(rows, "error_ui_shown")
        ws.Range("C1").Value = "alive"
        alive = ws.Range("C1").Value == "alive" and str(xl.Name) == "Microsoft Excel"
        case["safety"] = {
            "caught": len(ce) >= 1,
            "stack_logged": any("P1 骨架故意异常" in r.get("stack", "") for r in ce),
            "error_shown_once": len(eu) == 1,
            "excel_alive": alive,
        }

        # 6) 工具层直调 + COM 独立对账
        #
        # 这一组不经过模型：模型的答复可能是碰巧对的，工具读得对不对只能用 COM 读回来比。
        # 三个对齐点：格子值、地址、数字格式；外加列宽（字符数，容差 0.2 应对四舍五入）。
        tp = ev(rows, "tool_probe_result")
        t = tp[0] if tp else {}

        def detail_of(name):
            return ((t.get(name) or {}).get("detail") or {})

        meta_cells = detail_of("get_cell_meta").get("cells") or []
        layout_cols = detail_of("get_layout").get("columns") or []

        def same(a, b):
            try:
                return abs(float(a) - float(b)) < 1e-9
            except (TypeError, ValueError):
                return str(a).strip() == str(b).strip()

        com_d1 = ws.Range("D1").Value2
        com_f2 = ws.Range("F2").Value2
        com_addr = str(ws.Range("D1:F2").Address)
        com_fmt = str(ws.Range("D1").NumberFormatLocal)
        com_width_d = round(float(ws.Range("D1").EntireColumn.ColumnWidth), 1)

        by_addr = {c.get("address"): c for c in meta_cells}
        tool_d_width = float(({c.get("letter"): c for c in layout_cols}.get("D") or {}).get("width_chars", -1))

        case["tool"] = {
            "all_ok": bool(t) and all(
                (t.get(n) or {}).get("ok") is True
                for n in ("read_used_range", "read_range", "get_cell_meta", "get_layout")),
            "cells_cover_region": sorted(by_addr) == ["D1", "D2", "E1", "E2", "F1", "F2"],
            "values_match": same((by_addr.get("D1") or {}).get("value"), com_d1)
                             and same((by_addr.get("F2") or {}).get("value"), com_f2),
            "address_match": str(detail_of("get_cell_meta").get("address", "")) == com_addr,
            "number_format_match": str((by_addr.get("D1") or {}).get("number_format_local")) == com_fmt,
            "tsv_has_data": "北京" in str(detail_of("read_range").get("tsv", "")),
            # 列数 = min(max_cols, 已用区域列数)：此刻已用区域只是 D1:F2（UDF 还没写入），
            # 所以不能写死 10 —— 判据要跟着 detail.cols 走，否则测的是数据布局而不是工具。
            "layout_cols": 0 < len(layout_cols) == min(10, int(detail_of("get_layout").get("cols", 0) or 0)),
            "width_match": abs(tool_d_width - com_width_d) < 0.2,
        }
        case["tool_detail"] = {
            "com_d1": com_d1, "com_f2": com_f2, "com_address": com_addr,
            "com_number_format": com_fmt, "com_width_d": com_width_d,
            "tool_d1": (by_addr.get("D1") or {}).get("value"),
            "tool_width_d": tool_d_width,
            "cells": len(meta_cells), "columns": len(layout_cols),
        }

        # 7) check_workbook：六条判据全要命中 + 干净表零误报
        #
        # 两半都要验：只验"能报出来"会放过假阳性，而误报会让用户不敢信检查结果。
        dirty_counts = detail_of("check_dirty").get("counts") or {}
        clean_detail = detail_of("check_clean")
        clean_errors = clean_detail.get("errors") or []
        clean_warnings = clean_detail.get("warnings") or []

        def hit(rule):
            return int(dirty_counts.get(rule, 0) or 0) >= 1

        case["check"] = {
            "dirty_ran": (t.get("check_dirty") or {}).get("ok") is True,
            "clean_ran": (t.get("check_clean") or {}).get("ok") is True,
            "formula_error": hit("formula_error"),
            "placeholder_left": hit("placeholder_left"),
            "merged_in_table": hit("merged_in_table"),
            "inconsistent_format": hit("inconsistent_format"),
            "inconsistent_visual_format": hit("inconsistent_visual_format"),
            "col_too_narrow": hit("col_too_narrow_probable"),
            "clean_no_errors": len(clean_errors) == 0,
            "clean_no_warnings": len(clean_warnings) == 0,
        }
        case["check_detail"] = {
            "dirty_counts": dirty_counts,
            "clean_errors": len(clean_errors),
            "clean_warnings": len(clean_warnings),
            # 格式没设上时这两条判据必然报不出来，把实际值留下便于定位
            "c2_format": str(dirty.Range("C2").NumberFormatLocal),
            "c3_format": str(dirty.Range("C3").NumberFormatLocal),
            "e2_bold": bool(dirty.Range("E2").Font.Bold),
            "e3_bold": bool(dirty.Range("E3").Font.Bold),
        }

        if not args.no_screenshot:
            case["screenshot"] = screenshot()

        case["event_count"] = len(rows)
        gates = (case["host"], case["core"], case["chat"], case["tool"], case["check"],
                 case["ops"], case["ops2"], case["write"], case["udf"], case["safety"])
        case["pass"] = all(all(v.values()) for v in gates)
        for name, gate in zip(("host", "core", "chat", "tool", "check", "ops", "ops2",
                               "write", "udf", "safety"), gates):
            bad = {k: v for k, v in gate.items() if not v}
            print("  %-7s %s %s" % (name, "PASS" if not bad else "FAIL", bad if bad else ""),
                  flush=True)
        print("  => %s" % ("PASS" if case["pass"] else "FAIL"), flush=True)
    except Exception as exc:
        case["notes"].append("异常：%s: %s" % (type(exc).__name__, exc))
        case["pass"] = False
        print("  FAIL", exc, flush=True)
    finally:
        try:
            if wb is not None:
                wb.Close(SaveChanges=False)
        except Exception:
            pass
        try:
            if xl is not None:
                xl.Quit()
            if excel_pid:
                # 等它自己退；超时再按 PID 精确结束（只可能是本脚本启动的那一个）
                for _ in range(20):
                    if not _pid_alive(excel_pid):
                        break
                    time.sleep(0.25)
                if _pid_alive(excel_pid):
                    subprocess.run(["taskkill", "/F", "/PID", str(excel_pid)],
                                   capture_output=True, check=False)
        except Exception:
            pass
        ws = wb = xl = None
        if server is not None:
            try:
                server.shutdown()
                server.server_close()
            except Exception:
                pass
        if not args.real:
            try:
                MOCK_CONFIG.unlink()
            except Exception:
                pass
        try:
            pythoncom.CoUninitialize()
        except Exception:
            pass

        layout_guard.__exit__(None, None, None)

    RESULT.parent.mkdir(parents=True, exist_ok=True)
    RESULT.write_text(json.dumps(case, ensure_ascii=False, indent=2), encoding="utf-8")
    print("结果写入 %s" % RESULT, flush=True)
    return 0 if case.get("pass") else 1


if __name__ == "__main__":
    sys.exit(main())
