"""ADR-045 · Excel 步数轨迹分类（measure_steps.py 与归因探针共用）。

背景：同一个夹具、同一份提示词，`measure_steps.py -n 3` 会同时跑出 4 步和 6 步。
6 步不是「提示词改坏了」，而是模型第一轮没把列宽一次设够，`check_workbook` 报出
`col_too_narrow_probable` 的 suggest，模型补一轮 `set_col_width` + 再 check。

这个模块**只做事实分类**，不内嵌任何规则名 / op 名单 / 基线数字：
  direct      —— 一轮里没有「check_workbook 之后又调用 apply_ops」
  suggest_fix —— 出现了补充轮（check → apply_ops → check）
  unknown     —— 这一轮没看到 check_workbook（工具改名 / 轨迹断了），不许静默当成主路径

判据只有「工具调用顺序」这一个事实；「补充轮修的是什么」从 apply_ops_plan 的
ops 真值打印出来给人看，别在这里写死。基线数字与判读规则写在 01 章 / ADR-045。
"""
from __future__ import annotations

import json
import re
from pathlib import Path

_TOOL_RE = re.compile(r"调用\s+([A-Za-z_][A-Za-z0-9_]*)")


def read_rows(path: Path, offset: int = 0) -> list[dict]:
    """按字节偏移读新增日志行（和 measure_steps.py 的 log_offset 同一口径）。"""
    if not path.exists():
        return []
    with path.open("rb") as fh:
        fh.seek(offset)
        raw = fh.read().decode("utf-8", "replace")
    rows = []
    for line in raw.splitlines():
        if not line.strip():
            continue
        try:
            rows.append(json.loads(line))
        except json.JSONDecodeError:
            continue
    return rows


def tool_names(calls: list[str]) -> list[str]:
    out = []
    for message in calls:
        m = _TOOL_RE.search(message or "")
        if m:
            out.append(m.group(1))
    return out


def classify_round(calls: list[str], plans: list[list[str]]) -> dict:
    """给一轮对话的 tool_log / apply_ops_plan 分类。

    plans 按时间顺序对应每一次 apply_ops 的 ops 名（来自 apply_ops_plan 事件）。
    """
    tools = tool_names(calls)
    first_check = tools.index("check_workbook") if "check_workbook" in tools else -1
    extra_ops: list[str] = []
    if first_check >= 0:
        # check 之后出现的每个 apply_ops 都算补充轮；把它们真实下发的 op 名带出来
        apply_positions = [i for i, name in enumerate(tools) if name == "apply_ops"]
        extra_batches = [i for i, pos in enumerate(apply_positions) if pos > first_check]
        for batch in extra_batches:
            if batch < len(plans):
                extra_ops.extend(plans[batch])

    # 没看到 check 就别猜：轨迹断了或工具改名，判成 direct 会把真回退藏起来
    kind = "unknown" if first_check < 0 else (
        "suggest_fix" if extra_ops else "direct")

    return {
        "tools": tools,
        "plans": plans,
        "extra_ops": extra_ops,
        "kind": kind,
    }


def split_by_reply(rows: list[dict]) -> list[list[dict]]:
    """把一段日志按 chat_reply 切成若干轮（每轮以 chat_reply 结尾）。"""
    rounds: list[list[dict]] = []
    current: list[dict] = []
    for row in rows:
        current.append(row)
        if row.get("event") == "chat_reply":
            rounds.append(current)
            current = []
    if current:
        rounds.append(current)
    return rounds


def rows_to_round(rows: list[dict]) -> tuple[list[str], list[list[str]], dict]:
    """一轮日志 → (calls, plans, chat_reply)。"""
    calls = [r.get("message", "") for r in rows if r.get("event") == "tool_log"]
    plans = [r.get("ops") or [] for r in rows if r.get("event") == "apply_ops_plan"]
    chat = next((r for r in rows if r.get("event") == "chat_reply"), {})
    return calls, plans, chat


def describe(step: int, result: dict, steps: int | None) -> str:
    """一行人读的判读结论。"""
    kind = result["kind"]
    label = {"direct": "主路径", "suggest_fix": "查修补充轮",
             "unknown": "未识别轨迹"}.get(kind, kind)
    extra = ("  额外 op=" + ",".join(result["extra_ops"])) if result["extra_ops"] else ""
    return (f"  第 {step} 次：{steps} 步 · {label}（{kind}）· "
            f"轨迹={' → '.join(result['tools'])}{extra}")
