"""验收夹具：临时把 `users/pane-layout.json` 的 auto_open 打开（ADR-064）。

为什么需要它：2026-11-27 起产品默认**不**在启动时弹出面板，而真机脚本验的是
面板本身（CTP 窗口、UIA 里的页面、`/pane` 注入的 WebMessage 通道）——
不打开面板就没有页面接消息，判据会集体对空。

这里改的是**产品自己的配置文件**，不是给验收另开一条入口：
脚本跑的是和用户点 ⋯ 菜单勾「打开 Office 时自动显示面板」完全同一条路，
结束时把文件逐字节还原（包括"原来根本没有这个文件"的情况）。

用法（在起宿主之前进，`finally` 里出）：

    guard = force_auto_open()
    guard.__enter__()
    try:
        ...
    finally:
        guard.__exit__(None, None, None)
"""

from __future__ import annotations

import atexit
import contextlib
import json
from pathlib import Path

ROOT = Path(__file__).resolve().parents[2]
LAYOUT = ROOT / "users" / "pane-layout.json"


@contextlib.contextmanager
def force_auto_open():
    original = LAYOUT.read_bytes() if LAYOUT.is_file() else None

    try:
        LAYOUT.parent.mkdir(parents=True, exist_ok=True)

        data = {}
        if original:
            try:
                parsed = json.loads(original.decode("utf-8"))
                if isinstance(parsed, dict):
                    data = parsed
            except (ValueError, UnicodeDecodeError):
                data = {}

        data["auto_open"] = True
        LAYOUT.write_text(json.dumps(data, ensure_ascii=False, indent=2), encoding="utf-8")

        yield
    finally:
        if original is None:
            LAYOUT.unlink(missing_ok=True)
        else:
            LAYOUT.write_bytes(original)


def force_auto_open_now():
    """不在 `with` 里用的版本：立刻打开，返回 `restore()`；同时注册 atexit 兜底。

    给那些 main 里没有整体 try/finally 的脚本用——异常退出时至少 atexit 会把文件还原，
    不至于把用户的「启动不弹面板」永久改掉。
    """
    guard = force_auto_open()
    guard.__enter__()

    done = {"value": False}

    def restore() -> None:
        if done["value"]:
            return
        done["value"] = True
        guard.__exit__(None, None, None)

    atexit.register(restore)
    return restore
