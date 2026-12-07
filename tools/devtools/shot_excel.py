"""把 Excel 提到前台并截图。

为什么不用 WScript.Shell.AppActivate：沙箱拦它。
为什么用 PrintWindow 而不是 ImageGrab + 窗口坐标：屏幕缩放不是 100% 时，
GetWindowRect 给物理像素、ImageGrab 按逻辑像素截，会把窗口右半边裁掉
（表现为"窗格只露出一条"）。PrintWindow 把窗口画到自己的 DC 上，
跟屏幕坐标和 DPI 都没关系，窗口被遮挡也能截。
"""

import ctypes
import sys
import time

import win32api
import win32con
import win32gui
import win32process
import win32ui
from PIL import Image, ImageGrab

try:
    ctypes.windll.shcore.SetProcessDpiAwareness(2)
except Exception:
    try:
        ctypes.windll.user32.SetProcessDPIAware()
    except Exception:
        pass


def find_excel() -> int:
    """按窗口类名 XLMAIN 找 Excel 主窗口。"""
    found = []

    def collect(hwnd, _):
        if not win32gui.IsWindowVisible(hwnd):
            return
        if win32gui.GetClassName(hwnd) == "XLMAIN":
            found.append(hwnd)

    win32gui.EnumWindows(collect, None)
    return found[0] if found else 0


def force_foreground(hwnd: int) -> bool:
    try:
        win32gui.ShowWindow(hwnd, win32con.SW_RESTORE)
    except Exception:
        pass

    fg = win32gui.GetForegroundWindow()
    if fg == hwnd:
        return True

    ctypes.windll.user32.keybd_event(win32con.VK_MENU, 0, 0, 0)
    ctypes.windll.user32.keybd_event(win32con.VK_MENU, 0, win32con.KEYEVENTF_KEYUP, 0)

    try:
        target_thread = win32process.GetWindowThreadProcessId(hwnd)[0]
        fg_thread = win32process.GetWindowThreadProcessId(fg)[0]
        mine = win32api.GetCurrentThreadId()

        for other in {target_thread, fg_thread}:
            if other and other != mine:
                win32process.AttachThreadInput(mine, other, True)

        win32gui.SetForegroundWindow(hwnd)

        for other in {target_thread, fg_thread}:
            if other and other != mine:
                win32process.AttachThreadInput(mine, other, False)
    except Exception as e:
        print("foreground warning:", e)

    time.sleep(1.0)
    return win32gui.GetForegroundWindow() == hwnd


def capture_window(hwnd: int, path: str) -> bool:
    """PrintWindow(PW_RENDERFULLCONTENT=2)。返回 False 表示需要调用方回退。"""
    left, top, right, bottom = win32gui.GetWindowRect(hwnd)
    width, height = right - left, bottom - top
    if width <= 0 or height <= 0:
        return False

    hwnd_dc = win32gui.GetWindowDC(hwnd)
    mfc_dc = win32ui.CreateDCFromHandle(hwnd_dc)
    save_dc = mfc_dc.CreateCompatibleDC()
    bitmap = win32ui.CreateBitmap()

    try:
        bitmap.CreateCompatibleBitmap(mfc_dc, width, height)
        save_dc.SelectObject(bitmap)

        # 这个 pywin32 版本没有 win32gui.PrintWindow，直接走 user32
        if not ctypes.windll.user32.PrintWindow(hwnd, save_dc.GetSafeHdc(), 2):
            return False

        info = bitmap.GetInfo()
        bits = bitmap.GetBitmapBits(True)
        image = Image.frombuffer(
            "RGB", (info["bmWidth"], info["bmHeight"]), bits, "raw", "BGRX", 0, 1)

        # 全黑说明没抓到（某些 GPU 组合会这样），交给调用方回退
        if image.convert("L").getextrema()[1] == 0:
            return False

        image.save(path)
        return True
    finally:
        save_dc.DeleteDC()
        mfc_dc.DeleteDC()
        win32gui.ReleaseDC(hwnd, hwnd_dc)
        win32gui.DeleteObject(bitmap.GetHandle())


if __name__ == "__main__":
    out = sys.argv[1] if len(sys.argv) > 1 else "shot.png"

    hwnd = find_excel()
    if not hwnd:
        print("NO_EXCEL_WINDOW")
        sys.exit(2)

    ok = force_foreground(hwnd)
    print("hwnd=%d foreground=%s title=%r" % (hwnd, ok, win32gui.GetWindowText(hwnd)))

    if capture_window(hwnd, out):
        print("saved(PrintWindow):", out)
    else:
        left, top, right, bottom = win32gui.GetWindowRect(hwnd)
        ImageGrab.grab(bbox=(left, top, right, bottom), all_screens=True).save(out)
        print("saved(ImageGrab):", out)
