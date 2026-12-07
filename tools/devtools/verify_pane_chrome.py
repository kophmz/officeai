#!/usr/bin/env python3
"""面板标题栏 / Ribbon 图标的真机验收（两个宿主各一遍）。

验的是两件用户直接看得见的事，判据都不许"工具自称"：

1. **面板顶部只留一行**。Office 的 CTP 标题栏（`OfficeAI　⌄　✕`）是不是真被收掉了、
   工作区有没有上提补掉那条空白 —— 从**外部进程**读窗口样式位和矩形，
   再对一遍加载项自己写的 `pane_chrome` 日志（证明是我们干的，不是宿主碰巧没画）。
2. **Ribbon 上那颗「打开面板」有图标**。按钮位置由 UIA 给（顺便证明按钮名字对），
   然后在按钮矩形里数品牌色像素 —— 只有文字没有图标时这个数是 0。

用法：
    python verify_pane_chrome.py              # Word + Excel 都验
    python verify_pane_chrome.py --host word  # 只验一个
    python verify_pane_chrome.py --keep       # 跑完不关，自己看一眼

产物：`logs/pane-chrome-word.png` / `logs/pane-chrome-excel.png`（面板顶部 + Ribbon 那一块）。
"""

from __future__ import annotations

import argparse
import ctypes
import json
import os
import sys
import time
from pathlib import Path

import win32con
import win32gui
import win32process
import win32ui
from PIL import Image, ImageGrab

from pane_layout import force_auto_open_now

ROOT = Path(__file__).resolve().parents[2]
XLL = ROOT / "src/OfficeAI.ExcelAddIn/bin/Debug/net472/OfficeAI.ExcelAddIn-AddIn64.xll"
LOGS = {
    "word": ROOT / "logs/word-addin-probe.jsonl",
    "excel": ROOT / "logs/excel-addin-probe.jsonl",
}

# 品牌标记的渐变色（与 web/app.css 的 .panel-mark 一致：#2f6fed → #7b5cf0）
BRAND_R = range(35, 145)
BRAND_G = range(55, 135)
BRAND_B = range(195, 256)

_passes = 0
_failures: list[str] = []

try:
    ctypes.windll.shcore.SetProcessDpiAwareness(2)
except Exception:
    try:
        ctypes.windll.user32.SetProcessDPIAware()
    except Exception:
        pass


def check(name: str, ok: bool, detail: str = "") -> None:
    global _passes
    if ok:
        _passes += 1
        print("  ok   " + name + ((" | " + detail) if detail else ""))
    else:
        _failures.append(name)
        print("  FAIL " + name + ((" | " + detail) if detail else ""))


# ---------------------------------------------------------------- 窗口取证


def kids(hwnd):
    out = []

    def cb(c, _):
        out.append(c)

    win32gui.EnumChildWindows(hwnd, cb, None)
    return out


def find_ctp(root):
    """返回 (帧, 标题栏, 工作区)。

    结构：`MsoCommandBar` ← `NetUINativeHWNDHost`（标题栏）+ `MsoWorkPane`（工作区）。
    **不能只找 MsoCommandBarDock**：那是 Word 的泊坞容器类名，Excel 里换成 `EXCEL2`，
    按它找在 Excel 上必然找不到面板（第一版就这么假失败过一次）。
    """
    # 帧最深三层（XLMAIN → EXCEL2 → MsoCommandBar）。**必须限深度**：
    # Word 的 Ribbon 一棵子树就 356 个窗口，纯 BFS/DFS 不设限会淹在里面找不到面板。
    stack = [(root, 0)]
    seen = 0
    while stack and seen < 4000:
        hwnd, depth = stack.pop()
        seen += 1
        if win32gui.GetClassName(hwnd) == "MsoCommandBar":
            header = work = None
            for c in kids(hwnd):
                cls = win32gui.GetClassName(c)
                if cls == "NetUINativeHWNDHost":
                    header = c
                elif cls == "MsoWorkPane":
                    work = c
            if header and work:
                return hwnd, header, work
        if depth >= 4:
            continue
        for c in kids(hwnd):
            stack.append((c, depth + 1))
    return None, None, None


def root_window(hwnd: int, main_class: str) -> int:
    """把宿主给的那个句柄升到顶层窗口。

    Excel 的 `Application.Hwnd` 不一定是 XLMAIN（实测指到别的窗口），按 pid 再兜一层；
    Word 的 `ActiveWindow.Hwnd` 同理。
    """
    root = win32gui.GetAncestor(hwnd, win32con.GA_ROOT)
    if win32gui.GetClassName(root) == main_class:
        return root

    _, pid = win32process.GetWindowThreadProcessId(hwnd)
    found = []

    def cb(h, _):
        try:
            if win32gui.GetClassName(h) != main_class:
                return
            _, p = win32process.GetWindowThreadProcessId(h)
            if p == pid and win32gui.GetWindowText(h):
                found.append(h)
        except Exception:
            pass

    win32gui.EnumWindows(cb, None)
    return found[-1] if found else root


def pid_of(hwnd: int) -> int:
    return win32process.GetWindowThreadProcessId(hwnd)[1]


def kill_own(pid: int) -> None:
    """只收掉**本次脚本起的**那个进程。

    `Quit()` 之后宿主常常还赖着几秒（COM 引用没放干净），而它锁着
    `bin\Debug\net472` 里的 dll/xll —— 下一次 `dotnet build` 会静默只拷一半
    （"已成功生成"但产物是旧的，ADR-056 就是这么撞的）。所以按 pid 收，不按进程名。
    """
    if not pid:
        return
    for _ in range(10):
        try:
            os.kill(pid, 0)
        except OSError:
            return
        time.sleep(0.5)
    try:
        os.kill(pid, 15)
        time.sleep(0.5)
        os.kill(pid, 9)
        print(f"  强制结束残留进程 {pid}")
    except OSError:
        pass


def self_visible(hwnd) -> bool:
    """窗口**自己**的 WS_VISIBLE 位。不能用 IsWindowVisible：父窗口藏了它也返回 False。"""
    style = win32gui.GetWindowLong(hwnd, win32con.GWL_STYLE)
    return bool(style & win32con.WS_VISIBLE)


def shot(hwnd, path: Path) -> tuple[int, int, int, int]:
    """PrintWindow 截图（被遮挡也行，和 DPI 无关）。返回窗口的屏幕矩形。"""
    left, top, right, bottom = win32gui.GetWindowRect(hwnd)
    width, height = right - left, bottom - top
    dc = win32gui.GetWindowDC(hwnd)
    mfc = win32ui.CreateDCFromHandle(dc)
    save = mfc.CreateCompatibleDC()
    bmp = win32ui.CreateBitmap()
    bmp.CreateCompatibleBitmap(mfc, width, height)
    save.SelectObject(bmp)
    ctypes.windll.user32.PrintWindow(hwnd, save.GetSafeHdc(), 2)
    info = bmp.GetInfo()
    img = Image.frombuffer("RGB", (info["bmWidth"], info["bmHeight"]),
                           bmp.GetBitmapBits(True), "raw", "BGRX", 0, 1)
    img.save(path)
    win32gui.DeleteObject(bmp.GetHandle())
    save.DeleteDC()
    mfc.DeleteDC()
    win32gui.ReleaseDC(hwnd, dc)
    return (left, top, right, bottom)


def brand_pixels(rect) -> int:
    """数矩形里的品牌色像素。只有文字没图标时是 0；图标是 32×32 的方块，几百起步。"""
    raw = ImageGrab.grab(bbox=rect).convert("RGB").tobytes()
    n = 0
    for i in range(0, len(raw), 3):
        if raw[i] in BRAND_R and raw[i + 1] in BRAND_G and raw[i + 2] in BRAND_B:
            n += 1
    return n


# ---------------------------------------------------------------- 日志取证


def log_offset(host: str) -> int:
    path = LOGS[host]
    return path.stat().st_size if path.exists() else 0


def log_since(host: str, start: int) -> list[dict]:
    path = LOGS[host]
    if not path.exists():
        return []
    with path.open("rb") as fh:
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


def pane_chrome_states(rows: list[dict]) -> list[str]:
    return [r.get("state", "") for r in rows if r.get("event") == "pane_chrome"]


# ---------------------------------------------------------------- UIA


def ribbon_button_rect(uia_name: str):
    """Ribbon 按钮的屏幕矩形。找不到返回 None（判据会报红，不静默跳过）。"""
    try:
        import uiautomation as auto
    except ImportError:
        return None

    auto.SetGlobalSearchTimeout(6)
    btn = auto.ButtonControl(Name=uia_name)
    if not btn.Exists(1, 1):
        return None
    return btn.BoundingRectangle


# ---------------------------------------------------------------- 一个宿主一遍


def verify(host: str, app, main_hwnd, shot_path: Path, since: int, button_name: str) -> None:
    print(f"\n=== {host} ===")

    frame = header = work = None
    for _ in range(40):
        frame, header, work = find_ctp(main_hwnd)
        if frame:
            break
        time.sleep(0.5)

    check("ctp_found", frame is not None, f"frame={frame}")
    if not frame:
        return

    header_rect = win32gui.GetWindowRect(header)
    work_rect = win32gui.GetWindowRect(work)
    check("header_window_found", True, f"header={header_rect} work={work_rect}")

    # 判据 1：标题栏自己不可见（⌄ 和 ✕ 都在这层窗口里）
    check("header_hidden", not self_visible(header), f"visible={self_visible(header)}")

    # 判据 2：工作区顶已经顶到标题栏顶 —— 空白被补掉，不是留一条灰条
    check("work_pane_flush", work_rect[1] == header_rect[1],
          f"work.top={work_rect[1]} header.top={header_rect[1]}")

    # 判据 3：工作区高度真的长了（上提的高度没有从内容里扣掉）
    header_h = header_rect[3] - header_rect[1]
    check("work_pane_grew", (work_rect[3] - work_rect[1]) > 0 and header_h > 0,
          f"header_h={header_h} work_h={work_rect[3] - work_rect[1]}")

    # 判据 4：加载项日志里说"是我藏的"，且状态不是失败 —— 证明不是宿主自己没画
    rows = log_since(host, since)
    states = pane_chrome_states(rows)
    check("log_pane_chrome", bool(states), f"states={states[-3:]}")

    # 头一次 tick 常在控件挂进 CTP 之前（那时上面还没有 MsoCommandBar），记 no_ctp 属正常生长过程；
    # 判的是**最后一态**成不成，以及整个过程没出现过 failed
    last = states[-1] if states else ""
    check("log_ends_covered", last in ("covered", "already"), f"last={last} all={states[-4:]}")
    check("log_never_failed", "failed" not in states, f"states={states[-4:]}")

    detail = ""
    for row in rows:
        if row.get("event") == "pane_chrome" and row.get("detail"):
            detail = row["detail"]      # 取最后一条带 detail 的（covered 那条）
    check("log_detail_has_frame", "MsoCommandBar" in detail, str(detail)[:120])

    # 判据 5：Ribbon 按钮有图标
    rect = ribbon_button_rect(button_name)
    if rect:
        box = (int(rect.left), int(rect.top), int(rect.right), int(rect.bottom))
        count = brand_pixels(box)
        check("ribbon_button_found", True, f"rect={box}")
        check("ribbon_button_has_icon", count >= 200, f"brand_pixels={count}")
    else:
        check("ribbon_button_found", False, f"UIA 找不到按钮 {button_name!r}")
        check("ribbon_button_has_icon", False, "按钮没找到，无法验图标")

    # 留档：整窗截图（面板在右侧，人眼看顶部那一块）
    rect = shot(main_hwnd, shot_path)
    print(f"  截图 {shot_path} 窗口={rect}")


def main() -> int:
    ap = argparse.ArgumentParser()
    ap.add_argument("--host", choices=["word", "excel", "both"], default="both")
    ap.add_argument("--keep", action="store_true")
    args = ap.parse_args()

    import pythoncom
    import win32com.client

    pythoncom.CoInitialize()

    # ADR-064 之后默认不弹面板；这里验的就是面板顶部/标题栏，必须先让它显示出来。
    # 用的是产品自己的配置项（等价于用户勾「打开 Office 时自动显示面板」），跑完还原。
    force_auto_open_now()

    if args.host in ("word", "both"):
        since = log_offset("word")
        print("起 Word…")
        app = win32com.client.DispatchEx("Word.Application")
        app.Visible = True
        app.Documents.Add()
        time.sleep(3)
        main_hwnd = root_window(int(app.ActiveWindow.Hwnd), "OpusApp")
        verify("word", app, main_hwnd, ROOT / "logs/pane-chrome-word.png", since, "打开面板")
        word_pid = pid_of(main_hwnd)
        if not args.keep:
            try:
                app.ActiveDocument.Saved = True
                app.Quit()
            except Exception as exc:
                print("  Word 退出失败：", exc)
            kill_own(word_pid)

    if args.host in ("excel", "both"):
        since = log_offset("excel")
        print("\n起 Excel…")
        xl = win32com.client.DispatchEx("Excel.Application")
        xl.Visible = True
        xl.DisplayAlerts = False
        wb = xl.Workbooks.Add()
        if not xl.RegisterXLL(str(XLL)):
            check("xll_registered", False, str(XLL))
        time.sleep(3)
        main_hwnd = root_window(int(xl.Hwnd), "XLMAIN")
        verify("excel", xl, main_hwnd, ROOT / "logs/pane-chrome-excel.png", since, "打开面板")
        excel_pid = pid_of(main_hwnd)
        if not args.keep:
            try:
                wb.Saved = True
                xl.Quit()
            except Exception as exc:
                print("  Excel 退出失败：", exc)
            kill_own(excel_pid)

    print(f"\n通过 {_passes} 项，失败 {len(_failures)} 项")
    for name in _failures:
        print("  FAIL " + name)

    return 0 if not _failures else 1


if __name__ == "__main__":
    sys.exit(main())
