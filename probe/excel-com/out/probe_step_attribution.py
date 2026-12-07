#!/usr/bin/env python3
"""ADR-045 · Excel 步数基线复测归因探针（只读，真机 + 日志）。

回答一个问题：`measure_steps.py -n 3` 跑出的 4 / 6 步双稳态，多出来的两步从哪来？

不重复造「查修闭环」判据——那条 `verify_excel_ops.py` 77 条里已有
（check_suggest_present / suggest_applied_com_readback / suggest_check_cleared 全绿），
再写一份就是 06 章说的「一处判据两个调用方，迟早漂」。这里只做两件只读的事：

  1. 打开真实 7 表夹具跑一次 check_workbook(all=true)：确认零 issue、fixable=0
     （即补充轮不是新规则误报诱发的）；规则清单读回包里的 detail.rules 真源，
     不在 Python 侧手写第二份规则名；
  2. 把本轮 measure_steps 的日志轨迹按轮分类：6 步轮必须是「check 之后又有
     apply_ops」的查修补充轮，并打印那一批真实下发的 op 名。

分类逻辑来自 `tools/devtools/step_trace.py`（与 measure_steps.py 共用）。
不改任何产品代码；自己起的 Excel 在 finally 里 Quit。
"""
from __future__ import annotations

import http.client
import json
import re
import sys
import time
from pathlib import Path

ROOT = Path(__file__).resolve().parents[3]
BRIDGE = ROOT / "users" / "bridge.json"
FIXTURE = ROOT / "logs" / "step-fixture.xlsx"
LOG = ROOT / "logs" / "excel-addin-probe.jsonl"
XLL = ROOT / "src" / "OfficeAI.ExcelAddIn" / "bin" / "Debug" / "net472" / \
      "OfficeAI.ExcelAddIn-AddIn64.xll"

sys.path.insert(0, str(ROOT / "tools" / "devtools"))
from step_trace import (  # noqa: E402
    classify_round, describe, read_rows, rows_to_round, split_by_reply,
)

def cfg():
    d = json.loads(BRIDGE.read_text(encoding="utf-8"))
    return int(d["port"]), d["token"]


def post(path: str, body: dict, timeout: int = 120) -> dict:
    port, token = cfg()
    conn = http.client.HTTPConnection("127.0.0.1", port, timeout=timeout)
    try:
        conn.request("POST", path, body=json.dumps(body, ensure_ascii=False).encode("utf-8"),
                     headers={"X-OfficeAI-Token": token, "Content-Type": "application/json"})
        raw = conn.getresponse().read()
        return json.loads(raw) if raw else {}
    finally:
        conn.close()


def ping() -> bool:
    try:
        port, _ = cfg()
        conn = http.client.HTTPConnection("127.0.0.1", port, timeout=3)
        conn.request("GET", "/ping")
        return conn.getresponse().status == 200
    except Exception:
        return False


def rules_of(result: dict) -> dict:
    """check_workbook 回包里的 errors/warnings 按 rule 计数（真值，不手写名单）。"""
    out = {}
    detail = result.get("detail") or {}
    for bucket in ("errors", "warnings"):
        for issue in detail.get(bucket) or []:
            rule = issue.get("rule") or "?"
            out[rule] = out.get(rule, 0) + 1
    return out


def open_excel():
    import pythoncom
    import win32com.client
    pythoncom.CoInitialize()

    # 独立实例；Visible=False 且全程保持至少一个工作簿打开（只读夹具），
    # 避免 08 章的 /automation -Embedding 僵尸实例，也避免「无工作簿」状态卡主线程。
    print("  启动独立 Excel 并注册刚 build 的 xll")
    xl = win32com.client.DispatchEx("Excel.Application")
    xl.Visible = False
    xl.DisplayAlerts = False
    try:
        xl.AutomationSecurity = 3
    except Exception:
        pass
    if not xl.RegisterXLL(str(XLL)):
        raise RuntimeError("RegisterXLL 失败")
    for _ in range(60):
        if ping():
            break
        time.sleep(1)
    else:
        raise RuntimeError("60 秒内端点没起来")
    return xl


def trim_to_last_chat(rows: list[dict]) -> list[dict]:
    """把一段日志裁到「最后一次第 1 次工具调用」之后。

    日志是 append-only 的：两次 /chat 之间还有 verify_*_ops.py 的 tool_log /
    apply_ops_plan，按 chat_reply 切段会把这些历史噪声并进上一轮。
    每轮 /chat 的工具编号都从「第 1 次」重新起算，用它切最稳。
    """
    start = 0
    for i, row in enumerate(rows):
        if row.get("event") == "tool_log" and re.search(
                r"第\s*1\s*次", row.get("message") or ""):
            start = i
    return rows[start:]


def classify_last_runs(n: int = 3) -> list[dict]:
    """切出日志里最近 n 轮 /chat，返回分类结果（只描述事实，不内嵌规则名）。"""
    # 只分类成功轮：/chat 超时那轮 steps=None（僵尸实例假失败），不该混进基线归因
    rounds = [r for r in split_by_reply(read_rows(LOG))
              if any(x.get("event") == "chat_reply" and x.get("steps") is not None
                     for x in r)][-n:]
    out = []
    for rows in rounds:
        calls, plans, chat = rows_to_round(trim_to_last_chat(rows))
        item = classify_round(calls, plans)
        item["steps"] = chat.get("steps")
        out.append(item)
    return out


def main() -> int:
    failures = []

    # ── 1. 真实 7 表夹具：新增三条规则零误报 ──────────────────────────────
    xl = open_excel()
    fixture = None
    try:
        fixture = xl.Workbooks.Open(str(FIXTURE), ReadOnly=True)
        clean = post("/tool", {"name": "check_workbook", "args": {"all": True}})
        detail = clean.get("detail") or {}
        counts = rules_of(clean)
        print("\n[1] 7 表夹具 check_workbook(all=true)：ok =", clean.get("ok"),
              " 规则计数 =", counts, " fixable =", detail.get("fixable"))
        # 规则清单只读 check 回包里的 detail.rules（CheckRules.ForJson 生成的真源），
        # 不在 Python 探针里手写第二份规则名。
        print("    detail.rules（真源）：", detail.get("rules"))
        if clean.get("ok") is not True:
            failures.append(f"check_workbook 没成功：{clean.get('code')} {clean.get('message')}")
        if counts:
            failures.append(f"干净夹具不该有任何 issue（含 ADR-043 新增三条）：{counts}")
        if not detail.get("rules"):
            failures.append("check 回包没带 detail.rules，规则清单真源断了")
    finally:
        if fixture is not None:
            try:
                fixture.Close(SaveChanges=False)
            except Exception:
                pass
        try:
            xl.Quit()
        except Exception:
            pass
        print("  关掉自己起的 Excel")

    # ── 2. 本轮 measure_steps 轨迹分类 ────────────────────────────────────
    runs = classify_last_runs(3)
    print("\n[2] 最近 3 轮轨迹分类（分类只按工具顺序，不认规则名）：")
    for i, item in enumerate(runs, start=1):
        print(describe(i, item, item["steps"]))

    if len(runs) < 3:
        failures.append("日志里不足 3 轮 /chat，先跑 measure_steps.py -n 3")
    else:
        main_steps = min(r["steps"] for r in runs if r["steps"] is not None)
        print(f"    本批主路径步数 = {main_steps}（取最小值，不写死 4）")
        for item in runs:
            want = "direct" if item["steps"] == main_steps else "suggest_fix"
            if item["kind"] != want:
                failures.append(
                    f"{item['steps']} 步轮分类应为 {want}，实际 {item['kind']}")
        # 判据敏感性：把补充轮的 plans 摘掉，分类必须失去 extra_ops。
        fixed = next((r for r in runs if r["kind"] == "suggest_fix"), None)
        if fixed is None:
            failures.append("本批没有出现补充轮，无法验证分类敏感性")
        else:
            blank = classify_round(
                ["调用 " + name for name in fixed["tools"]], [])
            print("    自证：摘掉 apply_ops_plan 后 kind =", blank["kind"],
                  " extra_ops =", blank["extra_ops"])
            if blank["kind"] != "direct":
                failures.append("分类没有真的依赖 apply_ops_plan，属于假判据")

        missing_check = classify_round(["调用 get_workbook_context（第 1 次）"], [])
        print("    自证：没有 check_workbook 的轨迹 →", missing_check["kind"])
        if missing_check["kind"] != "unknown":
            failures.append("轨迹断了却被当成主路径，会把真回退藏起来")

    print("\n" + "=" * 60)
    if failures:
        for f in failures:
            print("FAIL:", f)
        return 1
    print("归因判据全过：干净夹具零误报；多出的两步 = check 后按 suggest 补一轮写批再 check。")
    return 0


if __name__ == "__main__":
    sys.exit(main())
