#!/usr/bin/env python3
"""量 Word 侧"一句话要几步"（真机 + 真模型）。

和 `measure_steps.py`（Excel 那份）是同一个指标、同一个意图，但夹具完全不同：
Excel 是 7 张表，Word 是 6 段文档。**没有合并成一个脚本**，是因为两者的夹具、
重置方式、桥端口都不一样，硬塞会变成一堆 if；等桥重构成一份之后再合。

用法：
    python measure_steps_word.py           # 跑 1 次
    python measure_steps_word.py -n 3      # 跑 3 次（每次重置文档）
    python measure_steps_word.py --keep    # 跑完不关 Word

判据：steps 越小越好。同一夹具同一意图，这个数字比上次高就是改坏了。
"""

from __future__ import annotations

import argparse
import http.client
import json
import sys
import time
from pathlib import Path

from pane_layout import force_auto_open_now

ROOT = Path(__file__).resolve().parents[2]
BRIDGE = ROOT / "users" / "word-bridge.json"
LOG = ROOT / "logs" / "word-addin-probe.jsonl"

INTENT = "把第 3 段改成「测试通过」。改完用 check_document 检查一遍，然后一句话说结果。"

# 6 段：标题 + 正文 + 空段（第 3 段留空，改它不需要确认，能量到"真写"）
BODY = ["第一章 总则", "第一节 适用范围", "", "第二节 职责分工", "正文段落一", "正文段落二"]


def bridge() -> tuple[int, str]:
    with BRIDGE.open(encoding="utf-8") as fh:
        cfg = json.load(fh)
    return int(cfg["port"]), cfg["token"]


def post(path: str, payload: dict, timeout: int = 300) -> dict:
    port, token = bridge()
    conn = http.client.HTTPConnection("127.0.0.1", port, timeout=timeout)
    try:
        body = json.dumps(payload, ensure_ascii=False).encode("utf-8")
        conn.request("POST", path, body=body,
                     headers={"X-OfficeAI-Token": token, "Content-Type": "application/json"})
        raw = conn.getresponse().read()
        return json.loads(raw) if raw else {}
    finally:
        conn.close()


def ping() -> bool:
    try:
        port, _ = bridge()
        conn = http.client.HTTPConnection("127.0.0.1", port, timeout=3)
        conn.request("GET", "/ping")
        return conn.getresponse().status == 200
    except Exception:
        return False


def pane_ready() -> bool:
    if not LOG.exists():
        return False

    for line in LOG.read_text(encoding="utf-8", errors="replace").splitlines()[-200:]:
        try:
            row = json.loads(line)
        except json.JSONDecodeError:
            continue
        if row.get("event") == "ctp_created" and row.get("visible") is True:
            return True

    return False


def log_offset() -> int:
    return LOG.stat().st_size if LOG.exists() else 0


def calls_since(start: int) -> tuple[list[str], dict]:
    if not LOG.exists():
        return [], {}

    with LOG.open("rb") as fh:
        fh.seek(start)
        raw = fh.read().decode("utf-8", "replace")

    calls, chat = [], {}
    for line in raw.splitlines():
        try:
            row = json.loads(line)
        except json.JSONDecodeError:
            continue
        if row.get("event") == "tool_log":
            calls.append(row.get("message", ""))
        elif row.get("event") == "chat_reply":
            chat = row
    return calls, chat


def main() -> int:
    ap = argparse.ArgumentParser()
    ap.add_argument("-n", "--times", type=int, default=1)
    ap.add_argument("--keep", action="store_true")
    args = ap.parse_args()

    import pythoncom
    import win32com.client

    pythoncom.CoInitialize()

    if ping():
        print("  加载项已就绪，复用当前 Word")
        app = win32com.client.GetActiveObject("Word.Application")
    else:
        # ADR-064 之后默认不弹面板；本脚本要面板就绪才能量 /chat，起之前把开关打开
        force_auto_open_now()

        print("  启动 Word…")
        app = win32com.client.DispatchEx("Word.Application")
        app.Visible = True
        app.DisplayAlerts = False

    for _ in range(60):
        if pane_ready():
            break
        time.sleep(1)

    if not pane_ready():
        print("  面板没建出来，量不了：看 logs/word-addin-probe.jsonl 里的 ctp_* 事件")
        print("  （面板被收起时点 Ribbon「打开面板」再跑。）")
        return 1

    results = []
    for i in range(1, args.times + 1):
        doc = app.Documents.Add()
        doc.Content.Text = "\r".join(BODY)

        offset = log_offset()
        started = time.time()
        reply = post("/chat", {"message": INTENT}, timeout=300)
        elapsed = time.time() - started

        calls, _ = calls_since(offset)
        steps = reply.get("steps")

        print("\n  ── 第 %d 次 ──" % i)
        print("  steps=%s  elapsed=%.1fs  model=%sms  tool=%sms"
              % (steps, elapsed, reply.get("model_ms"), reply.get("tool_ms")))
        print("  答复：%s" % str(reply.get("reply"))[:110])
        if calls:
            print("  调用序列：")
            for line in calls:
                print("     " + line)

        results.append({"steps": steps, "ok": reply.get("ok"), "elapsed": elapsed})
        doc.Close(SaveChanges=False)

    print("\n" + "=" * 56)
    steps = [r["steps"] for r in results if r["steps"] is not None]
    if steps:
        print("步数：%s  平均 %.1f" % (steps, sum(steps) / len(steps)))
        print("同一夹具、同一意图：这个数字就是提示词质量的成绩单，比上次高就是改坏了。")

    if not args.keep:
        print("关掉本次起的 Word")
        try:
            app.Quit()
        except Exception:
            pass

    return 0 if all(r["ok"] for r in results) else 1


if __name__ == "__main__":
    sys.exit(main())
