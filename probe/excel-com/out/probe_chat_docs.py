"""ADR-048 真机取证：对话会话必须按**工作簿**分开。

判据（全部用文件独立读回，不信面板自述）：
  1. 两个已保存的工作簿各聊一句 -> users/chat-index.json 出现两个不同的 chatId
  2. 两个 chatId 各自一个 chats/<id>.jsonl，A 的文件里没有 B 的提问
  3. 切回 A 再聊一句 -> A 的文件增长，B 的文件字节数不变

跑完关掉自己起的 Excel（DisplayAlerts=False，不动用户文档）。
"""
import json
import os
import sys
import time
import urllib.request
import pythoncom
import win32com.client as win32
from pathlib import Path

ROOT = Path(__file__).resolve().parents[3]
XLL = ROOT / "src/OfficeAI.ExcelAddIn/bin/Debug/net472/OfficeAI.ExcelAddIn-AddIn64.xll"
INDEX = ROOT / "users" / "chat-index.json"
CHATS = ROOT / "users" / "chats"
HANDSHAKE = ROOT / "users" / "bridge.json"
TMP = ROOT / "probe" / "excel-com" / "out" / "chat-docs"

# 127.0.0.1 必须直连：环境里的 http_proxy 会把它当外网转发，回 502
OPENER = urllib.request.build_opener(urllib.request.ProxyHandler({}))


FAILED = 0


def check(name, ok, detail=""):
    global FAILED
    if not ok:
        FAILED += 1
    print(("  ok   " if ok else "  FAIL ") + name + ((" | " + detail) if detail else ""))
    return ok


def wait_bridge(timeout=120.0):
    """等一个**能用**的端口 + token。

    bridge.json 会被加载项重写（RegisterXLL / 首次 AutoOpen / SaveAs 各可能写一次），
    后写的 token 不一定属于占着端口的那一个实例。所以把每次读到的 (port, token)
    都记下来，逐个用 /tools 验——ping 只证明端口活着，验 token 才算数。
    """
    seen = []
    last = None
    deadline = time.time() + timeout

    while time.time() < deadline:
        try:
            data = json.loads(HANDSHAKE.read_text(encoding="utf-8"))
            pair = (int(data["port"]), data["token"])
            if pair not in seen:
                seen.append(pair)
        except Exception as exc:  # noqa: BLE001
            last = exc

        for port, token in seen:
            try:
                req = urllib.request.Request(
                    "http://127.0.0.1:%d/tools" % port,
                    headers={"X-OfficeAI-Token": token},
                )
                with OPENER.open(req, timeout=3) as r:
                    if json.loads(r.read()).get("ok"):
                        return port, token
            except Exception as exc:  # noqa: BLE001
                last = exc

        time.sleep(0.5)

    raise RuntimeError("等不到能用的对外接口：" + str(last))



def read_pair():
    try:
        d = json.loads(HANDSHAKE.read_text(encoding="utf-8"))
        return (int(d["port"]), d["token"])
    except Exception:  # noqa: BLE001
        return None


def tools_ok(pair):
    if not pair:
        return False
    try:
        req = urllib.request.Request(
            "http://127.0.0.1:%d/tools" % pair[0],
            headers={"X-OfficeAI-Token": pair[1]},
        )
        with OPENER.open(req, timeout=3) as r:
            return bool(json.loads(r.read()).get("ok"))
    except Exception:  # noqa: BLE001
        return False


def pick_working(pairs, timeout=60.0):
    seen = [x for x in pairs if x]
    deadline = time.time() + timeout
    while time.time() < deadline:
        for pair in list(seen):
            if tools_ok(pair):
                return pair
        time.sleep(0.5)
        fresh = read_pair()
        if fresh and fresh not in seen:
            seen.append(fresh)
    raise RuntimeError("没有可用的握手：%r" % (seen,))


def chat(port, token, text):
    """发一句话。401 说明 bridge.json 被另一个加载项实例覆盖过，重读一次再试。"""
    body = json.dumps({"message": text}).encode("utf-8")

    for attempt in range(2):
        req = urllib.request.Request(
            "http://127.0.0.1:%d/chat" % port,
            data=body,
            headers={"Content-Type": "application/json", "X-OfficeAI-Token": token},
        )
        try:
            with OPENER.open(req, timeout=240) as r:
                data = json.loads(r.read())
        except urllib.error.HTTPError as exc:
            data = json.loads(exc.read())

        if data.get("code") != "unauthorized" or attempt == 1:
            return data

        fresh = json.loads(HANDSHAKE.read_text(encoding="utf-8"))
        port, token = int(fresh["port"]), fresh["token"]

    return data


def chat_files():
    return {p.name: p for p in CHATS.glob("*.jsonl")} if CHATS.exists() else {}


def main():
    TMP.mkdir(parents=True, exist_ok=True)
    before = set(chat_files())

    if HANDSHAKE.exists():
        HANDSHAKE.unlink()

    pythoncom.CoInitialize()
    xl = win32.DispatchEx("Excel.Application")
    xl.Visible = True
    xl.DisplayAlerts = False
    try:
        xl.AutomationSecurity = 3
    except Exception:
        pass

    wb_a = wb_b = None
    excel_pid = None
    try:
        try:
            import win32process
            _, excel_pid = win32process.GetWindowThreadProcessId(xl.Hwnd)
        except Exception:
            excel_pid = None

        wb_a = xl.Workbooks.Add()

        # DispatchEx 是新实例，XLSTART 的 XLAM 不一定先跑完；
        # 显式注册刚 build 的这份，验的才是这次的代码
        if not bool(xl.RegisterXLL(str(XLL))):
            raise RuntimeError("RegisterXLL 失败：" + str(XLL))
        time.sleep(1.5)

        # SaveAs 会让加载项重写 bridge.json，而端点内存里还是旧 token。
        # 前后各记一份，用 /tools 挑出真正能用的那个。
        pre = read_pair()

        wb_a.SaveAs(str(TMP / "docA.xlsx"))
        wb_b = xl.Workbooks.Add()
        wb_b.SaveAs(str(TMP / "docB.xlsx"))

        wb_a.Activate()
        port, token = pick_working([pre, read_pair()])
        print("端点就绪 port=%d" % port)

        a = chat(port, token, "只回答一句：这是A。不要修改任何单元格。")
        print("A 第一轮:", json.dumps(a, ensure_ascii=False)[:500])

        wb_b.Activate()
        b = chat(port, token, "只回答一句：这是B。不要修改任何单元格。")
        print("B 第一轮:", json.dumps(b, ensure_ascii=False)[:500])

        index = json.loads(INDEX.read_text(encoding="utf-8"))
        mapping = index.get("chat_id_by_path") or {}
        key_a = str((TMP / "docA.xlsx")).lower().replace("/", "\\")
        key_b = str((TMP / "docB.xlsx")).lower().replace("/", "\\")
        id_a, id_b = mapping.get(key_a), mapping.get(key_b)

        print("index keys:", list(mapping)[-4:])
        check("index_has_two_docs", bool(id_a) and bool(id_b), "a=%r b=%r" % (id_a, id_b))
        check("index_ids_differ", bool(id_a and id_b and id_a != id_b))

        path_a, path_b = CHATS / (id_a + ".jsonl"), CHATS / (id_b + ".jsonl")
        check("chat_file_a_exists", path_a.exists(), str(path_a))
        check("chat_file_b_exists", path_b.exists(), str(path_b))

        text_a = path_a.read_text(encoding="utf-8") if path_a.exists() else ""
        text_b = path_b.read_text(encoding="utf-8") if path_b.exists() else ""
        check("a_file_has_a_only", "这是A" in text_a and "这是B" not in text_a)
        check("b_file_has_b_only", "这是B" in text_b and "这是A" not in text_b)

        size_b_before = path_b.stat().st_size if path_b.exists() else -1
        size_a_before = path_a.stat().st_size if path_a.exists() else -1

        wb_a.Activate()
        c = chat(port, token, "只回答一句：A第二次。不要修改任何单元格。")
        print("A 第二轮:", json.dumps(c, ensure_ascii=False)[:500])

        size_a_after = path_a.stat().st_size if path_a.exists() else -1
        size_b_after = path_b.stat().st_size if path_b.exists() else -1

        check("a_file_grew", size_a_after > size_a_before, "%d -> %d" % (size_a_before, size_a_after))
        check("b_file_untouched", size_b_after == size_b_before, "%d -> %d" % (size_b_before, size_b_after))

        text_a2 = path_a.read_text(encoding="utf-8") if path_a.exists() else ""
        check("a_file_still_no_b", "这是B" not in text_a2)

        after = set(chat_files())
        new_files = sorted(after - before)
        print("新增会话文件:", new_files)
        check("new_chat_files_at_least_two", len(new_files) >= 2, str(new_files))
    finally:
        for wb in (wb_a, wb_b):
            try:
                if wb is not None:
                    wb.Close(SaveChanges=False)
            except Exception:
                pass
        try:
            xl.Quit()
        except Exception:
            pass

        # Quit 之后面板/WebView2 偶尔还挂着进程，端口不放会毁掉下一轮
        # （probe 日志里的 endpoint_listen_failed 就是它造成的）
        time.sleep(1.5)
        if excel_pid:
            os.system("taskkill /PID %d /F >nul 2>&1" % excel_pid)
        try:
            xl = None
        except Exception:
            pass


if __name__ == "__main__":
    main()
    print("FAILED =", FAILED)
    sys.exit(1 if FAILED else 0)
