#!/usr/bin/env python3
"""启动行为（ADR-064）的真机验收：打开 Office 时面板**默认不弹**，点 Ribbon 才出来。

为什么单开一个脚本：这条判据在别的脚本里验不了——
`verify_*_addin.py` / `verify_*_ops.py` 为了验面板本身，开工前会把 auto_open 打开
（见 `pane_layout.py`），它们验的是"开关开着时面板正常"，不是出厂状态。

三条判据，全部**外部读回**，不信加载项自称：
  1. `startup_hidden`：启动后主窗口下没有可见的 CTP 帧（420 宽、同时有
     NetUINativeHWNDHost 与 MsoWorkPane 的那层），并且日志里本次 `ctp_created.visible == false`；
  2. `ribbon_opens`  ：从**界面上**点 Ribbon「打开面板」（UIA 的 InvokePattern）之后，
     CTP 帧真的出现、页面真的加载（`webview2_ready` + `page_ready`）；
  3. `switch_roundtrip`：`POST /pane {"type":"pane_auto_open"}`（与页面点开关**同一条**
     WebMessage 路径）能写盘并被下一次启动读到——真值在 `users/pane-layout.json`。

脚本自带备份/还原 pane-layout.json；跑之前请关掉自己在用的 Excel / Word。

用法：
    python tools\\devtools\\verify_pane_startup.py
    python tools\\devtools\\verify_pane_startup.py --host word
    python tools\\devtools\\verify_pane_startup.py --keep
"""
from __future__ import annotations

import argparse
import http.client
import json
import subprocess
import sys
import time
from pathlib import Path

import win32con
import win32gui

from pane_layout import LAYOUT, ROOT

XLL = ROOT / "src/OfficeAI.ExcelAddIn/bin/Debug/net472/OfficeAI.ExcelAddIn-AddIn64.xll"
EXCEL_BRIDGE = ROOT / "users/bridge.json"
WORD_BRIDGE = ROOT / "users/word-bridge.json"
EXCEL_LOG = ROOT / "logs/excel-addin-probe.jsonl"
WORD_LOG = ROOT / "logs/word-addin-probe.jsonl"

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


def log_offset(path: Path) -> int:
    return path.stat().st_size if path.exists() else 0


def events_since(path: Path, offset: int) -> list[dict]:
    if not path.exists():
        return []

    out = []
    with path.open("rb") as fh:
        fh.seek(offset)
        for raw in fh:
            try:
                out.append(json.loads(raw.decode("utf-8")))
            except Exception:  # noqa: BLE001 - 半行（正在写）直接跳过
                pass
    return out


# ---------------------------------------------------------------- 窗口判据


def children(hwnd: int) -> list[int]:
    out, child = [], win32gui.GetWindow(hwnd, win32con.GW_CHILD)
    while child:
        out.append(child)
        child = win32gui.GetWindow(child, win32con.GW_HWNDNEXT)
    return out


def visible_ctp_frames(main: int) -> list[str]:
    """主窗口下可见的 CTP 帧。认「同时有 NetUINativeHWNDHost 与 MsoWorkPane 直接子窗口」那层，
    不认 MsoCommandBarDock——那个类名 Word 有、Excel 是 EXCEL2（ADR-063 踩过）。"""
    found: list[str] = []

    def walk(hwnd: int, depth: int) -> None:
        if depth > 8:
            return
        for child in children(hwnd):
            if win32gui.GetClassName(child) == "MsoWorkPane":
                parent = win32gui.GetParent(child)
                siblings = {win32gui.GetClassName(x) for x in children(parent)} if parent else set()
                if "NetUINativeHWNDHost" in siblings:
                    rect = win32gui.GetWindowRect(parent)
                    width = rect[2] - rect[0]
                    if win32gui.IsWindowVisible(parent) and width >= 300:
                        found.append("frame=%s w=%d rect=%s" % (parent, width, rect))
            walk(child, depth + 1)

    walk(main, 0)
    return found


def root_window(hwnd: int, cls: str) -> int:
    while hwnd:
        if win32gui.GetClassName(hwnd) == cls:
            return hwnd
        hwnd = win32gui.GetParent(hwnd)
    return 0


def pid_of(hwnd: int) -> int:
    import win32process

    try:
        _, pid = win32process.GetWindowThreadProcessId(hwnd)
        return int(pid)
    except Exception:  # noqa: BLE001
        return 0


def kill_own(pid: int) -> None:
    """Quit 之后按住自己起的那个 PID 补一刀。

    Office 的 COM 加载项/xll 常让进程在 Quit 后仍然活着（`/automation -Embedding` 的隐藏实例），
    它会一直占着 18766/18767 和 net472 的 dll——下一轮 build 报 MSB3026、/chat 卡 60 秒
    （ADR-045 一轮撞三次）。只按自己拿到的 PID 动手，绝不按进程名杀（可能是用户正在编辑的窗口）。
    """
    if not pid:
        return

    subprocess.run(["taskkill", "/PID", str(pid), "/F"], capture_output=True, check=False)


def click_ribbon(name: str) -> bool:
    """在 Ribbon 上点那颗「打开面板」。这是**唯一的界面入口**（ADR-062）——
    加载项自报 visible 不算数，只能从界面点。"""
    try:
        import uiautomation as auto
    except ImportError:
        print("  缺 uiautomation：pip install uiautomation")
        return False

    auto.SetGlobalSearchTimeout(8)
    btn = auto.ButtonControl(Name=name)
    if not btn.Exists(2, 1):
        return False

    # ButtonControl 没有 Invoke()，必须走 InvokePattern（不移动鼠标）
    btn.GetInvokePattern().Invoke()
    return True


# ---------------------------------------------------------------- 端口护栏


def ensure_port_free(port: int, label: str) -> bool:
    """端口被占就直说，绝不擅自 kill（ADR-056：可能打着旧进程，判据会集体对错的窗口）。

    判据复用 `verify_word_ops.port_owner`——同一件事不许写两份（那边已经踩过 GBK 解码）。
    """
    from verify_word_ops import port_owner

    owner = port_owner(port)
    if not owner:
        return True

    print("  %s 被 PID %s 占着（多半是上次崩掉的验收 %s）。" % (port, owner, label))
    print("  先关掉它再跑；确认是验收实例后可手动 Stop-Process -Id %s。" % owner)
    return False


# ---------------------------------------------------------------- 开关往返


def pane_switch(bridge: Path, on: bool) -> dict:
    cfg = json.loads(bridge.read_text(encoding="utf-8"))
    conn = http.client.HTTPConnection("127.0.0.1", int(cfg["port"]), timeout=15)
    conn.request("POST", "/pane", json.dumps({"type": "pane_auto_open", "on": on}).encode("utf-8"),
                 {"Content-Type": "application/json", "X-OfficeAI-Token": cfg["token"]})
    raw = conn.getresponse().read()
    conn.close()
    return json.loads(raw) if raw else {}


def read_layout() -> dict:
    try:
        return json.loads(LAYOUT.read_text(encoding="utf-8"))
    except Exception:  # noqa: BLE001
        return {}


# ---------------------------------------------------------------- 一个宿主一遍


def verify(host: str, app, main_cls: str, log: Path, since: int) -> bool:
    main = root_window(int(app.ActiveWindow.Hwnd if host == "word" else app.Hwnd), main_cls)

    frames = []
    for _ in range(20):
        frames = visible_ctp_frames(main)
        if frames:
            break
        time.sleep(0.5)

    check("%s_startup_hidden" % host, not frames, "frames=%s" % frames)

    rows = events_since(log, since)
    created = [r for r in rows if r.get("event") in ("ctp_created",)]
    check("%s_log_ctp_created" % host, bool(created), "rows=%d" % len(rows))
    if created:
        check("%s_log_created_hidden" % host, created[-1].get("visible") is False,
              "visible=%s" % created[-1].get("visible"))

    clicked = click_ribbon("打开面板")
    check("%s_ribbon_click" % host, clicked, "UIA 点不到「打开面板」")

    shown = []
    for _ in range(20):
        time.sleep(0.5)
        shown = visible_ctp_frames(main)
        if shown:
            break
    check("%s_ribbon_opens" % host, bool(shown), "frames=%s" % shown)

    rows = events_since(log, since)
    check("%s_page_loaded" % host,
          any(r.get("event") == "webview2_ready" for r in rows)
          and any(r.get("event") == "page_ready" for r in rows),
          "webview2_ready/page_ready 缺一")

    return bool(shown)


def main() -> int:
    ap = argparse.ArgumentParser()
    ap.add_argument("--host", choices=["word", "excel", "both"], default="both")
    ap.add_argument("--keep", action="store_true")
    args = ap.parse_args()

    import pythoncom
    import win32com.client

    pythoncom.CoInitialize()

    if not XLL.is_file():
        print("缺 xll：%s（先 dotnet build）" % XLL)
        return 1

    original = LAYOUT.read_bytes() if LAYOUT.is_file() else None

    # 出厂状态：auto_open 不写（缺键 = 关）。这里显式去掉它，验的才是"新装/未开开关"那一刻。
    LAYOUT.parent.mkdir(parents=True, exist_ok=True)
    layout = read_layout()
    layout.pop("auto_open", None)
    LAYOUT.write_text(json.dumps(layout, ensure_ascii=False, indent=2), encoding="utf-8")
    print("已置为出厂状态：%s" % LAYOUT.read_text(encoding="utf-8"))

    try:
        if args.host in ("word", "both"):
            print("\n=== word ===")
            if not ensure_port_free(18767, "Word"):
                return 2

            since = log_offset(WORD_LOG)
            app = win32com.client.DispatchEx("Word.Application")
            app.Visible = True
            app.DisplayAlerts = False
            doc = app.Documents.Add()
            doc.Content.Text = "第一段：启动行为验收\r第二段：正文"
            word_pid = 0
            time.sleep(6)
            word_pid = pid_of(root_window(int(app.ActiveWindow.Hwnd), "OpusApp"))

            try:
                opened = verify("word", app, "OpusApp", WORD_LOG, since)

                if opened:
                    # 开关往返：写开 → 读盘 → 写关 → 读盘（与页面点开关同一条路）
                    pane_switch(WORD_BRIDGE, True)
                    time.sleep(0.6)
                    check("word_switch_on", read_layout().get("auto_open") is True,
                          json.dumps(read_layout(), ensure_ascii=False))

                    pane_switch(WORD_BRIDGE, False)
                    time.sleep(0.6)
                    check("word_switch_off", read_layout().get("auto_open") is False,
                          json.dumps(read_layout(), ensure_ascii=False))
            finally:
                if not args.keep:
                    try:
                        doc.Close(SaveChanges=False)
                    except Exception:  # noqa: BLE001
                        pass
                    try:
                        app.Quit()
                    except Exception:  # noqa: BLE001
                        pass
                    time.sleep(3)
                    kill_own(word_pid)

        if args.host in ("excel", "both"):
            print("\n=== excel ===")
            if not ensure_port_free(18766, "Excel"):
                return 2

            since = log_offset(EXCEL_LOG)
            xl = win32com.client.DispatchEx("Excel.Application")
            xl.Visible = True
            xl.DisplayAlerts = False
            wb = xl.Workbooks.Add()
            xl.RegisterXLL(str(XLL))
            time.sleep(7)
            excel_pid = pid_of(root_window(int(xl.Hwnd), "XLMAIN"))

            try:
                opened = verify("excel", xl, "XLMAIN", EXCEL_LOG, since)

                if opened:
                    pane_switch(EXCEL_BRIDGE, True)
                    time.sleep(0.6)
                    check("excel_switch_on", read_layout().get("auto_open") is True,
                          json.dumps(read_layout(), ensure_ascii=False))

                    pane_switch(EXCEL_BRIDGE, False)
                    time.sleep(0.6)
                    check("excel_switch_off", read_layout().get("auto_open") is False,
                          json.dumps(read_layout(), ensure_ascii=False))
            finally:
                if not args.keep:
                    try:
                        wb.Close(SaveChanges=False)
                    except Exception:  # noqa: BLE001
                        pass
                    try:
                        xl.Quit()
                    except Exception:  # noqa: BLE001
                        pass
                    time.sleep(3)
                    kill_own(excel_pid)
    finally:
        if original is None:
            LAYOUT.unlink(missing_ok=True)
        else:
            LAYOUT.write_bytes(original)
        print("\n已还原 pane-layout.json")

    print()
    total = _passes + len(_failures)
    print("启动行为验收：%d/%d 通过" % (_passes, total))
    for name in _failures:
        print("  - " + name)

    return 0 if not _failures else 1


if __name__ == "__main__":
    sys.exit(main())
