#!/usr/bin/env python3
"""Word 加载项的验收：面板到底出来没有、页面有没有 ready。

判据全部来自加载项自己写的 JSONL（`logs/word-addin-probe.jsonl`），
文档名再用 COM 独立读一次对账——**不看窗格截图**，截图只能证明"有块白色区域"。

前置：`src/OfficeAI.WordAddIn/install.ps1`（要管理员，见 ADR-027）。
用法：
    python verify_word_addin.py             # 起 Word、开一个空文档、验完关掉
    python verify_word_addin.py --keep      # 跑完不关 Word，自己看一眼面板
"""

from __future__ import annotations

import argparse
import json
import os
import sys
import time
from pathlib import Path

from pane_layout import force_auto_open

ROOT = Path(__file__).resolve().parents[2]
LOG = ROOT / "logs" / "word-addin-probe.jsonl"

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


def offset() -> int:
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


def first(rows: list[dict], name: str, **match) -> dict | None:
    for row in rows:
        if row.get("event") != name:
            continue
        if all(row.get(k) == v for k, v in match.items()):
            return row
    return None


def uia():
    """UI Automation 句柄（缺失时返回 None，由判据报红，不静默跳过）。

    Ribbon 的「打开面板」只能从**界面上点**才算验过：加载项自己说 visible=true 不算数
    （ADR-037）。而面板是 WebView2，里面是 DOM，除了 UIA 没有别的外部读法。
    """
    try:
        import uiautomation as auto
    except ImportError:
        return None

    auto.SetGlobalSearchTimeout(4)
    return auto


def main() -> int:
    ap = argparse.ArgumentParser()
    ap.add_argument("--keep", action="store_true", help="跑完不关 Word")
    ap.add_argument("--timeout", type=int, default=40)
    args = ap.parse_args()

    import pythoncom
    import win32com.client

    pythoncom.CoInitialize()
    start = offset()

    # ADR-064 之后默认不弹面板；本脚本验的是面板本身，验前把 auto_open 打开，跑完还原
    layout_guard = force_auto_open()
    layout_guard.__enter__()

    print("起 Word…")
    app = win32com.client.DispatchEx("Word.Application")
    app.Visible = True
    app.DisplayAlerts = False
    doc = app.Documents.Add()

    try:
        for _ in range(args.timeout):
            rows = events_since(start)
            if first(rows, "page_ready") and first(rows, "ctp_created"):
                break
            time.sleep(1)

        rows = events_since(start)

        check("word_started", True, "Word " + str(app.Version))
        check("addin_connected", first(rows, "on_connection") is not None,
              "没有 on_connection：加载项没装或 LoadBehavior 不是 3")

        factory = first(rows, "ctp_factory_available")
        check("ctp_factory", factory is not None and factory.get("has_factory") is True,
              "ICTPFactory 没拿到（COMAddIn.Object 那条路不通是已知的，必须靠回调）")

        ctp = first(rows, "ctp_created")
        check("pane_created", ctp is not None and ctp.get("visible") is True,
              "面板没建出来：看 ctp_no_window / create_pane 的日志")
        if ctp:
            check("pane_width", int(ctp.get("width") or 0) >= 300, "width=%s" % ctp.get("width"))

        web = first(rows, "webview2_ready")
        web_dir = (web or {}).get("web_dir") or ""
        check("webview2_ready", bool(web), web_dir)
        check("web_assets", bool(web_dir) and (Path(web_dir) / "app.html").is_file(), web_dir)

        page = first(rows, "page_ready")
        check("page_ready", page is not None, "页面没报到：看 navigation_completed.is_success")

        # ADR-061：Word **支持**左停靠（真机 result=left，restrict=None），握手只报当前侧，
        # **不许再发 `pane_side_movable=false`** —— 那会让页面把「移到左侧」藏起来，
        # 而它本来能用。这里读的是宿主自己落的日志，不是代码里的常量。
        hello = first(rows, "host_hello")
        check("host_hello_reports_side",
              hello is not None and hello.get("pane_side") in ("right", "left")
              and hello.get("pane_side_movable") is not False,
              "hello=%s" % json.dumps(hello, ensure_ascii=False) if hello else "没有 host_hello 日志")

        # COM 独立读回：日志里的文档名必须和 Word 真正打开的文档一致
        ctx = first(rows, "doc_context")
        actual = doc.Name
        check("doc_context_matches_com", ctx is not None and ctx.get("name") == actual,
              "log=%s com=%s" % ((ctx or {}).get("name"), actual))

        # ── Ribbon 的「打开面板」（ADR-062）：面板收起后**唯一**的重开入口 ──
        # 判据走用户路径，不读加载项自述：
        #   UIA 点面板里的「收起 AI 面板」→ 面板在 UIA 树里消失
        #   → 点功能区「打开面板」→ 面板回来（页面的 Document 节点重新出现）
        # 顺带用日志确认回调**真的进了 IDispatch**（找不到回调时 Word 不报错、只是没反应）。
        ribbon_xml = first(rows, "ribbon_get_custom_ui")
        check("ribbon_get_custom_ui", ribbon_xml is not None,
              "Word 没来取 Ribbon XML：按钮不会出现（看 on_connection 是否成功）")

        auto = uia()
        check("uia_available", auto is not None,
              "缺 uiautomation：python -m pip install uiautomation")

        if auto is not None:
            ribbon_btn = None
            has_ribbon = False
            try:
                word = auto.WindowControl(searchDepth=1, ClassName="OpusApp")
                word.SetActive()
                time.sleep(0.6)
                ribbon_btn = word.ButtonControl(Name="打开面板")
                has_ribbon = (ribbon_btn.Exists(3)
                              and ribbon_btn.IsEnabled and not ribbon_btn.IsOffscreen)
            except Exception as ex:
                check("uia_window", False, "%s: %s" % (type(ex).__name__, ex))

            check("ribbon_button_present", has_ribbon, "功能区里没有可点的「打开面板」")

            # 按钮不在时三条流程判据必须**显式报红**，不能因为"没法跑"就消失——
            # 否则红一条掩盖四条，总数还会缩水（自证时撞过）。
            flow_blocked = "没有可点的「打开面板」，流程无法验证"
            if not has_ribbon:
                check("pane_collapsed_by_uia", False, flow_blocked)
                check("ribbon_reopens_pane", False, flow_blocked)
                check("ribbon_callback_fired", False, flow_blocked)
            else:
                try:
                    mark = offset()
                    collapse = auto.ButtonControl(searchDepth=40, Name="收起 AI 面板")
                    if collapse.Exists(3):
                        collapse.GetInvokePattern().Invoke()
                        time.sleep(1.2)

                    # 独立读回：面板页面的根 Document 节点还在不在
                    pane_gone = not auto.DocumentControl(searchDepth=40, Name="OfficeAI").Exists(2)
                    check("pane_collapsed_by_uia", pane_gone,
                          "点了「收起 AI 面板」，面板页面仍在 UIA 树里")

                    if pane_gone:
                        ribbon_btn.GetInvokePattern().Invoke()
                        time.sleep(2.0)

                    check("ribbon_reopens_pane",
                          auto.DocumentControl(searchDepth=40, Name="OfficeAI").Exists(4),
                          "点了「打开面板」，面板没回来")

                    hit = first(events_since(mark), "ribbon_show_pane")
                    check("ribbon_callback_fired",
                          hit is not None and hit.get("visible") is True,
                          json.dumps(hit, ensure_ascii=False) if hit
                          else "没有 ribbon_show_pane 日志：回调没进 IDispatch（ClassInterface 必须是 AutoDispatch）")
                except Exception as ex:  # UIA 半路炸掉也要留红，别把异常吞成绿
                    check("uia_flow", False, "%s: %s" % (type(ex).__name__, ex))

        errors = [r for r in events_since(start) if r.get("event") == "internal_error"]
        check("no_internal_errors", not errors,
              json.dumps(errors[:2], ensure_ascii=False) if errors else "")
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
        print("Word 加载项验收：失败 %d / %d" % (len(_failures), total))
        for name in _failures:
            print("  - " + name)
        return 1

    print("Word 加载项验收：全部通过（%d 项）" % total)
    return 0


if __name__ == "__main__":
    sys.exit(main())
