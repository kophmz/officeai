#!/usr/bin/env python3
"""量"一句话任务要几步"（真机 + 真模型）。压步数时的唯一硬指标。

为什么要有这个脚本：窗格里的对话只能靠人点，而"改完提示词到底降了没有"是每次动
提示词都要量的东西。`POST /chat` 把同一条链路（RunChatCoreAsync）开放给脚本，
所以这里量的数字和用户点出来的是同一份，不是另写一条路径自说自话。

用法：
    python measure_steps.py           # 建夹具 + 跑 1 次
    python measure_steps.py -n 3      # 同一意图跑 3 次（每次重置夹具）
    python measure_steps.py --keep    # 跑完不关 Excel

判据怎么读（ADR-045 归因后）：
    主路径 direct      固定为 get_workbook_context → load_guide → apply_ops → check_workbook。
    查修补充轮          check 报出可修复 warning → 模型补一轮 apply_ops → 再 check，多 2 步。
    **只比主路径步数**：4 步和 6 步会在同一份提示词下交替出现，把 6 步当"改坏了"是误判。
    tool_ms 通常只占 3%；model_ms 才是大头 —— 想快只能减步数。
轨迹分类与归因探针共用 `step_trace.py`，不在两个脚本里各写一份判据。
"""

from __future__ import annotations

import argparse
import http.client
import json
import os
import sys
import time

from step_trace import classify_round, describe

ROOT = os.path.dirname(os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
BRIDGE = os.path.join(ROOT, "users", "bridge.json")
HISTORY = os.path.join(ROOT, "users", "chat-history.json")
PROBE_LOG = os.path.join(ROOT, "logs", "excel-addin-probe.jsonl")
FIXTURE = os.path.join(ROOT, "logs", "step-fixture.xlsx")
XLL = os.path.join(ROOT, "src", "OfficeAI.ExcelAddIn", "bin", "Debug", "net472",
                   "OfficeAI.ExcelAddIn-AddIn64.xll")

INTENT = "把工作簿里每张表的名称、表头列名和行数汇总到一张新表「总览」里，表头写：表名、列名、行数。"

# 7 张表，41 行（表头 + 40 行），和当初实测 12 步那本工作簿同构
SHEETS = [
    ("机械人工汇总表", ["名称", "单位", "数量", "单价", "合价"]),
    ("费用汇总表", ["费用项目", "计算基数", "费率", "金额"]),
    ("未计价材料统计表", ["序号", "材料名称", "单位", "数量", "供货方"]),
    ("乙供主材汇总表", ["序号", "材料名称", "规格", "单位", "数量", "备注"]),
    ("甲供设备汇总表", ["序号", "设备名称", "规格型号", "单位", "数量", "单价"]),
    ("建筑工程概算表", ["序号", "项目名称", "单位", "数量", "单价", "合价"]),
    ("安装工程概算表", ["序号", "项目名称", "单位", "数量", "单价", "合价"]),
]


def bridge() -> tuple[int, str]:
    with open(BRIDGE, encoding="utf-8") as fh:
        cfg = json.load(fh)
    return int(cfg["port"]), cfg["token"]


def req(method: str, path: str, body: dict | None = None, timeout: int = 300) -> dict:
    port, token = bridge()
    conn = http.client.HTTPConnection("127.0.0.1", port, timeout=timeout)
    try:
        headers = {"X-OfficeAI-Token": token}
        payload = None
        if body is not None:
            headers["Content-Type"] = "application/json"
            payload = json.dumps(body, ensure_ascii=False).encode("utf-8")
        conn.request(method, path, body=payload, headers=headers)
        resp = conn.getresponse()
        raw = resp.read()
        return json.loads(raw) if raw else {}
    finally:
        conn.close()


def ping_ok() -> bool:
    try:
        port, _ = bridge()
        conn = http.client.HTTPConnection("127.0.0.1", port, timeout=3)
        conn.request("GET", "/ping")
        return conn.getresponse().status == 200
    except Exception:
        return False


def ensure_excel():
    """没开就自己起一个（DispatchEx = 独立实例，不会抢用户正在用的那个）。

    **必须显式 RegisterXLL**：DispatchEx 起的是新实例，XLSTART 里的 xlam 不一定
    赶在我们检查之前跑完 Workbook_Open；显式注册这一份 bin/Debug 的 xll，
    验的才是刚 build 出来的代码（和 verify_excel_ops.py 同一口径）。
    """
    if ping_ok():
        print("  加载项已就绪，复用当前 Excel")
        import win32com.client
        return win32com.client.GetActiveObject("Excel.Application")

    import pythoncom
    import win32com.client

    pythoncom.CoInitialize()

    print("  启动 Excel 并注册刚 build 的 xll …")
    xl = win32com.client.DispatchEx("Excel.Application")
    xl.Visible = True
    xl.DisplayAlerts = False
    try:
        xl.AutomationSecurity = 3
    except Exception:
        pass

    if not xl.RegisterXLL(str(XLL)):
        raise RuntimeError("RegisterXLL 失败：" + str(XLL))

    for _ in range(60):
        if ping_ok():
            print("  加载项就绪")
            return xl
        time.sleep(1)

    raise RuntimeError("60 秒内没等到 18766：看 日志里有没有 auto_open / bridge_start")


def build_fixture(xl) -> None:
    """重建夹具工作簿：7 张中文表，每张 41 行。跑多少次都从同一个起点出发。"""
    if os.path.exists(FIXTURE):
        try:
            os.remove(FIXTURE)
        except OSError:
            pass

    for book in list(xl.Workbooks):
        if book.Name == os.path.basename(FIXTURE):
            book.Close(SaveChanges=False)

    book = xl.Workbooks.Add()
    while book.Worksheets.Count < len(SHEETS):
        book.Worksheets.Add(After=book.Worksheets(book.Worksheets.Count))
    while book.Worksheets.Count > len(SHEETS):
        book.Worksheets(book.Worksheets.Count).Delete()

    for index, (name, headers) in enumerate(SHEETS, start=1):
        sheet = book.Worksheets(index)
        sheet.Name = name
        sheet.Range(sheet.Cells(1, 1), sheet.Cells(1, len(headers))).Value2 = headers

        rows = []
        for r in range(1, 41):
            values = [f"{name[:2]}{r:02d}", f"项目{r}", "m", r * 1.5, round(r * 12.5, 2)]
            while len(values) < len(headers):
                values.append(round(r * 1.2, 2))
            rows.append(values[: len(headers)])

        col = chr(ord("A") + len(headers) - 1)
        sheet.Range(f"A2:{col}41").Value2 = rows

    book.SaveAs(FIXTURE)

    # 起 DispatchEx 时 Excel 会自带一个空白 Book1：留着会让"这个工作簿"含糊，
    # 而且它的表也会出现在 list_sheets 里
    for other in list(xl.Workbooks):
        if other.Name != os.path.basename(FIXTURE):
            other.Close(SaveChanges=False)

    print(f"  夹具：{len(SHEETS)} 张表 → {FIXTURE}")


def reset_workbook(xl) -> None:
    """每次跑之前把「总览」删掉、历史清空——否则第二轮是"改现有表"，量出来的不是同一件事。"""
    try:
        book = xl.Workbooks(os.path.basename(FIXTURE))
    except Exception:
        return

    for sheet in list(book.Worksheets):
        if sheet.Name == "总览":
            sheet.Delete()
            break

    # 历史只带文字，但它会改变模型的上下文——量步数时必须干净
    if os.path.exists(HISTORY):
        with open(HISTORY, "w", encoding="utf-8") as fh:
            fh.write("[]")


def log_offset() -> int:
    if not os.path.exists(PROBE_LOG):
        return 0
    with open(PROBE_LOG, "rb") as fh:
        return len(fh.read())


def tools_since(offset: int) -> tuple[list[str], dict, list[list[str]]]:
    """读这次运行新写进来的 tool_log / chat_reply / apply_ops_plan（按字节偏移切）。

    plans 是每批 apply_ops 真实下发的 op 名，用来把「多出来的两步」说清楚——
    只看 steps 数字会把查修补充轮误判成提示词回退（ADR-045）。
    """
    if not os.path.exists(PROBE_LOG):
        return [], {}, []

    with open(PROBE_LOG, "rb") as fh:
        fh.seek(offset)
        raw = fh.read().decode("utf-8", "replace")

    calls, chat, plans = [], {}, []
    for line in raw.splitlines():
        line = line.strip()
        if not line:
            continue
        try:
            row = json.loads(line)
        except json.JSONDecodeError:
            continue
        if row.get("event") == "tool_log":
            calls.append(row.get("message", ""))
        elif row.get("event") == "apply_ops_plan":
            if row.get("dry_run") is False:
                plans.append(row.get("ops") or [])
        elif row.get("event") == "chat_reply":
            chat = row
    return calls, chat, plans


def run_once(index: int) -> dict:
    offset = log_offset()
    started = time.time()
    reply = req("POST", "/chat", {"message": INTENT}, timeout=600)
    elapsed = time.time() - started

    calls, chat, plans = tools_since(offset)
    trace = classify_round(calls, plans)
    steps = reply.get("steps")
    model_ms = reply.get("model_ms")
    tool_ms = reply.get("tool_ms")
    hit = reply.get("cache_hit_tokens")
    miss = reply.get("cache_miss_tokens")

    print(f"\n  ── 第 {index} 次 ──")
    print(f"  steps={steps}  elapsed={elapsed:.1f}s  model={model_ms}ms  tool={tool_ms}ms"
          + (f"  cache={hit}/{miss}" if hit is not None else ""))
    print(f"  答复：{str(reply.get('reply'))[:110]}")

    if calls:
        print("  调用序列：")
        for line in calls:
            print("     " + line)
    print(describe(index, trace, steps))

    return {
        "steps": steps,
        "trace": trace,
        "elapsed_ms": int(elapsed * 1000),
        "model_ms": model_ms,
        "tool_ms": tool_ms,
        "ok": reply.get("ok"),
        "reply": reply.get("reply"),
        "calls": calls,
    }


def main() -> int:
    ap = argparse.ArgumentParser()
    ap.add_argument("-n", "--times", type=int, default=1)
    ap.add_argument("--keep", action="store_true", help="跑完不关 Excel")
    args = ap.parse_args()

    xl = ensure_excel()
    build_fixture(xl)

    results = []
    for i in range(1, args.times + 1):
        reset_workbook(xl)
        results.append(run_once(i))

    print("\n" + "=" * 56)
    steps = [r["steps"] for r in results if r["steps"] is not None]
    if steps:
        print(f"步数：{steps}  平均 {sum(steps) / len(steps):.1f}")
        direct = [r["steps"] for r in results if r["trace"]["kind"] == "direct"]
        fix = [r["steps"] for r in results if r["trace"]["kind"] == "suggest_fix"]
        print(f"主路径（direct）：{direct or '本轮未出现'}   查修补充轮（suggest_fix）：{fix or '本轮未出现'}")
        print("同一夹具、同一意图：**只有主路径的步数**才是提示词质量的成绩单。")
        print("suggest_fix 是 check_workbook 报出可修复 warning → 模型补一轮修 → 再 check，")
        print("比主路径多 2 步，不代表回退；多出来的 op 见上面每一轮的「额外 op」（ADR-045）。")
        if not direct:
            print("本批没出现主路径（全是补充轮）：别用这一批判回退，加 -n 3 再测。")

    if not args.keep:
        print("关掉本次起的 Excel（夹具保留，下次复用）")
        try:
            xl.Quit()
        except Exception:
            pass

    return 0 if all(r["ok"] for r in results) else 1


if __name__ == "__main__":
    sys.exit(main())
