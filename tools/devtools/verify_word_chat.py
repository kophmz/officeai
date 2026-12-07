#!/usr/bin/env python3
"""Word 侧一句话驱动的真机验收（POST /chat）。

问的是同一件事：**用户打一句话，文档真的变了吗**。
判据不只看 chat 回 ok，还要用 COM 独立读回那段文字——模型说得漂亮不算数。

前置：install.ps1 装好、模型 key 配好（users/model.env）。
用法：
    python verify_word_chat.py
    python verify_word_chat.py --keep
"""

from __future__ import annotations

import argparse
import http.client
import json
import sys
import time
from pathlib import Path

from pane_layout import force_auto_open

ROOT = Path(__file__).resolve().parents[2]
BRIDGE = ROOT / "users" / "word-bridge.json"
LOG = ROOT / "logs" / "word-addin-probe.jsonl"

INTENT = "把第 3 段改成「测试通过」。改完用 check_document 检查一遍，然后一句话说结果。"

_passes = 0
_failures: list[str] = []


def check(name: str, ok: bool, detail: str = "") -> None:
    global _passes
    if ok:
        _passes += 1
        print("  ok   " + name + ((" | " + detail) if detail else ""))
    else:
        _failures.append(name)
        print("  FAIL " + name + ((" | " + detail) if detail else ""))


def cfg() -> tuple[int, str]:
    with BRIDGE.open(encoding="utf-8") as fh:
        c = json.load(fh)
    return int(c["port"]), c["token"]


def post(path: str, payload: dict, timeout: int = 300) -> dict:
    port, token = cfg()
    conn = http.client.HTTPConnection("127.0.0.1", port, timeout=timeout)
    try:
        body = json.dumps(payload, ensure_ascii=False).encode("utf-8")
        conn.request("POST", path, body=body,
                     headers={"X-OfficeAI-Token": token, "Content-Type": "application/json"})
        raw = conn.getresponse().read()
        return json.loads(raw) if raw else {}
    finally:
        conn.close()


def ping() -> dict:
    try:
        port, _ = cfg()
        conn = http.client.HTTPConnection("127.0.0.1", port, timeout=3)
        conn.request("GET", "/ping")
        raw = conn.getresponse().read()
        return json.loads(raw) if raw else {}
    except Exception:
        return {}


def log_offset() -> int:
    return LOG.stat().st_size if LOG.exists() else 0


def events_since(start: int) -> list[dict]:
    if not LOG.exists():
        return []

    with LOG.open("rb") as fh:
        fh.seek(start)
        raw = fh.read().decode("utf-8", "replace")

    rows = []
    for line in raw.splitlines():
        line = line.strip()
        if not line:
            continue
        try:
            rows.append(json.loads(line))
        except json.JSONDecodeError:
            continue
    return rows


def main() -> int:
    ap = argparse.ArgumentParser()
    ap.add_argument("--keep", action="store_true")
    ap.add_argument("--timeout", type=int, default=240)
    args = ap.parse_args()

    import pythoncom
    import win32com.client

    pythoncom.CoInitialize()

    # 先记游标：只认**这一次**启动产生的 ctp_created。
    # 早先这里读的是"整个日志的最后 200 行"，会读到上一次跑留下的 ctp_created，
    # 循环立刻 break，而这次的面板其实还没建好 → /chat 吃一个"面板还没建好"。
    # 2026-11-09 偶发撞到一次（13:16 那次是过的，13:45 那次就抢跑了）。
    since = log_offset()

    # ADR-064 之后默认不弹面板；本脚本要面板就绪（/chat 走面板），验前打开开关，跑完还原
    layout_guard = force_auto_open()
    layout_guard.__enter__()

    print("起 Word…")
    app = win32com.client.DispatchEx("Word.Application")
    app.Visible = True
    app.DisplayAlerts = False
    doc = app.Documents.Add()

    # 4 段，第 3 段是空段（改它不需要确认，避免卡在 need_confirm 上验不出写入）
    doc.Content.Text = "第一段：引言\r第二段：背景\r\r第四段：结论"
    before = str(doc.Paragraphs(3).Range.Text).rstrip("\r\n\a ")

    try:
        # 等的是**面板建好**，不是桥起来：桥在 OnConnection 里就起，面板要等文档窗口。
        # 只等 ping 的话，/chat 会在面板出现之前打进来，直接吃一个"面板还没建好"。
        for _ in range(90):
            if any(r.get("event") == "ctp_created" and r.get("visible") is True
                   for r in events_since(since)):
                break
            time.sleep(1)

        check("bridge_up", ping().get("ok") is True, "18767 没起来")
        check("pane_ready",
              any(r.get("event") == "ctp_created" for r in events_since(since)),
              "面板没建出来：看 ctp_no_window / create_pane 日志")

        start = log_offset()
        began = time.time()
        reply = post("/chat", {"message": INTENT}, timeout=args.timeout)
        elapsed = time.time() - began

        ok = reply.get("ok") is True
        check("chat_ok", ok, json.dumps(reply, ensure_ascii=False)[:220])

        steps = reply.get("steps")
        calls = reply.get("tool_calls")
        check("chat_has_steps", isinstance(steps, int) and steps > 0, "steps=%s" % steps)
        check("chat_used_tools", isinstance(calls, int) and calls > 0, "tool_calls=%s" % calls)
        print("      steps=%s tool_calls=%s elapsed=%.1fs model=%sms tool=%sms"
              % (steps, calls, elapsed, reply.get("model_ms"), reply.get("tool_ms")))

        # **判据在这里**：COM 独立读回，不看模型怎么说
        after = str(doc.Paragraphs(3).Range.Text).rstrip("\r\n\a ")
        check("document_changed", after == "测试通过", "before=%r after=%r" % (before, after))
        check("paragraph_count_stable", doc.Paragraphs.Count == 4, "count=%s" % doc.Paragraphs.Count)

        # 提示词要求改完体检：调用序列里应该真的出现 check_document
        rows = events_since(start)
        logs = [r.get("message", "") for r in rows if r.get("event") == "tool_log"]
        joined = " | ".join(logs)
        check("called_apply_ops", "apply_ops" in joined, joined[:200])
        check("called_check_document", "check_document" in joined, joined[:200])

        errors = [r for r in rows if r.get("event") == "internal_error"]
        check("no_internal_errors", not errors,
              json.dumps(errors[:2], ensure_ascii=False) if errors else "")

        print("      答复：" + (reply.get("reply") or "")[:160].replace("\n", " "))
        print("      调用序列：")
        for line in logs:
            print("        " + line)
    finally:
        if not args.keep:
            print("关掉本次起的 Word")
            try:
                doc.Close(SaveChanges=False)
            except Exception:
                pass
            try:
                app.Quit()
            except Exception:
                pass

        layout_guard.__exit__(None, None, None)

    print("\n" + "=" * 56)
    total = _passes + len(_failures)
    if _failures:
        print("Word 一句话驱动验收：失败 %d / %d" % (len(_failures), total))
        for name in _failures:
            print("  - " + name)
        return 1

    print("Word 一句话驱动验收：全部通过（%d 项）" % total)
    return 0


if __name__ == "__main__":
    sys.exit(main())
