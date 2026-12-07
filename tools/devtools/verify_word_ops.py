#!/usr/bin/env python3
"""Word 写批（word_apply_ops）的真机验收。

判据一律 **COM 独立读回 vs 工具自己的回执** 两边比：
工具说"改了第 3 段"，就一定要 `doc.Paragraphs(3).Range.Text` 读出来是那个样子。
**工具自称成功不算数**（项目红线）。

前置：install.ps1 装好，Word 已注册；脚本自己起 Word 并开一个空白文档。
用法：
    python verify_word_ops.py
    python verify_word_ops.py --keep      # 跑完不关 Word
"""

from __future__ import annotations

import argparse
import http.client
import json
import re
import subprocess
import sys
import time
from pathlib import Path

from pane_layout import force_auto_open

ROOT = Path(__file__).resolve().parents[2]
BRIDGE = ROOT / "users" / "word-bridge.json"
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


def bridge() -> tuple[int, str]:
    with BRIDGE.open(encoding="utf-8") as fh:
        cfg = json.load(fh)
    return int(cfg["port"]), cfg["token"]


def call(name: str, args: dict, timeout: int = 60) -> dict:
    port, token = bridge()
    conn = http.client.HTTPConnection("127.0.0.1", port, timeout=timeout)
    try:
        body = json.dumps({"name": name, "args": args}, ensure_ascii=False).encode("utf-8")
        conn.request("POST", "/tool", body=body,
                     headers={"X-OfficeAI-Token": token, "Content-Type": "application/json"})
        raw = conn.getresponse().read()
        return json.loads(raw) if raw else {}
    finally:
        conn.close()


def ping() -> dict:
    try:
        port, _ = bridge()
        conn = http.client.HTTPConnection("127.0.0.1", port, timeout=3)
        conn.request("GET", "/ping")
        raw = conn.getresponse().read()
        return json.loads(raw) if raw else {}
    except Exception:
        return {}


def _pane_ready(since: int = 0) -> bool:
    """面板建好没有：只看**本次运行**（since 之后的字节）里的 ctp_created.visible。

    早先读的是"整个文件最后 200 行"，会读到上一次跑留下的 ctp_created，
    于是判定"已经好了"而这次其实还在建 —— 后面第一个工具调用就吃"面板还没建好"。
    """
    if not LOG.exists():
        return False

    with LOG.open("rb") as fh:
        fh.seek(since)
        raw = fh.read().decode("utf-8", "replace")

    for line in raw.splitlines():
        try:
            row = json.loads(line)
        except json.JSONDecodeError:
            continue
        if row.get("event") == "ctp_created" and row.get("visible") is True:
            return True

    return False


def text_of(doc, n: int) -> str:
    """COM 独立读回：第 n 段的正文（去掉段落标记）。"""
    return str(doc.Paragraphs(n).Range.Text).rstrip("\r\n\a ")


def port_owner(port: int) -> int:
    """谁在监听这个端口（返回 PID，没人监听返回 0）。只用系统自带 netstat，不引第三方。"""
    try:
        # 中文 Windows 的 netstat 输出是 GBK，别用 text=True（会按 UTF-8 解崩）
        raw = subprocess.run(["netstat", "-ano", "-p", "TCP"],
                             capture_output=True, timeout=20).stdout or b""
    except Exception:
        return 0
    out = raw.decode("gbk", errors="ignore")
    for line in out.splitlines():
        parts = line.split()
        if len(parts) >= 5 and parts[3].upper() == "LISTENING" and parts[1].endswith(":" + str(port)):
            try:
                return int(parts[4])
            except ValueError:
                return 0
    return 0


def main() -> int:
    ap = argparse.ArgumentParser()
    ap.add_argument("--keep", action="store_true")
    ap.add_argument("--force-restart", action="store_true",
                    help="端口被上次崩掉的 Word 占着时，先 taskkill 再跑（只在你确认那是验收实例时用）")
    args = ap.parse_args()

    # 18767 是固定端口。上一轮崩掉的 Word 会一直占着它，新实例绑不上，
    # 于是 COM 驱动的是新文档、工具请求却打到旧进程——判据会集体对着错的文档说话
    # （症状：read_document 读到的段数/文档名对不上，insert_toc 集合不存在）。
    # 先探一次，占着就直说是谁占的，绝不擅自 kill（那可能是用户正在编辑的 Word）。
    stale = port_owner(18767)
    if stale:
        if args.force_restart:
            print("18767 被 PID %s 占着，按 --force-restart 先清掉" % stale)
            subprocess.run(["taskkill", "/PID", str(stale), "/F"], capture_output=True)
            time.sleep(3)
        else:
            print("18767 被 PID %s 占着（多半是上次崩掉的验收 Word）。" % stale)
            print("先关掉那个 Word 再跑；确认它是验收实例后可加 --force-restart。")
            return 2

    import pythoncom
    import win32com.client

    pythoncom.CoInitialize()

    start_marker = time.strftime("%Y-%m-%dT%H:%M:%S", time.gmtime())

    # 日志游标：只认**本次**启动产生的 ctp_created（理由见 _pane_ready 的注释）
    since = LOG.stat().st_size if LOG.exists() else 0

    # ADR-064 之后默认不弹面板；本脚本要验的就是面板/write 通道，验前把开关打开，跑完还原
    layout_guard = force_auto_open()
    layout_guard.__enter__()

    print("起 Word…")
    app = win32com.client.DispatchEx("Word.Application")
    app.Visible = True
    app.DisplayAlerts = False
    doc = app.Documents.Add()

    # 前置内容：4 段，第 2 段有正文（用来验覆盖要确认）。
    # 一次写整篇再分段——逐段写会在第 2 段越界（新建文档只有 1 段）。
    lines = ["第一段：标题", "第二段：正文内容", "", "第四段：结尾"]
    doc.Content.Text = "\r".join(lines)

    try:
        # 等的是**面板建好**：桥在 OnConnection 里就起，面板要等 ActiveDocument。
        # 只等 ping 的话，工具会在面板出现之前打进来，吃一个"面板还没建好"。
        for _ in range(90):
            if _pane_ready(since):
                break
            time.sleep(1)

        check("bridge_up", ping().get("ok") is True, "18767 没起来：面板/加载项没就绪")
        check("pane_ready", _pane_ready(since), "面板没建出来：看 ctp_no_window / create_pane 日志")

        listing = call("list_comments", {})
        check("tools_work", listing.get("ok") is True, json.dumps(listing, ensure_ascii=False)[:120])

        # ── 1. read_document 与 COM 对账 ──
        read = call("read_document", {})
        detail = read.get("detail") or {}
        check("read_document_count", detail.get("paragraphs_total") == doc.Paragraphs.Count,
              "tool=%s com=%s" % (detail.get("paragraphs_total"), doc.Paragraphs.Count))
        check("read_document_name", detail.get("name") == doc.Name,
              "tool=%s com=%s" % (detail.get("name"), doc.Name))

        # ── 2. dry_run 必须一个字都不改 ──
        before = text_of(doc, 3)
        dry = call("word_apply_ops", {
            "dry_run": True,
            "ops": [{"op": "set_paragraph_text", "paragraph": 3, "text": "预演不该写进去"}],
        })
        check("dry_run_ok", dry.get("ok") is True, json.dumps(dry.get("detail"), ensure_ascii=False)[:160])
        check("dry_run_no_change", text_of(doc, 3) == before, "COM 读回被改了：%r" % text_of(doc, 3))

        # ── 3. 写空段：直接执行 ──
        write = call("word_apply_ops", {
            "ops": [{"op": "set_paragraph_text", "paragraph": 3, "text": "第三段：已改写"}],
        })
        journal = (write.get("detail") or {}).get("journal")
        check("journal_written", isinstance(journal, str) and ":" in journal and not journal.startswith("failed"),
              "detail.journal=%r（撤销靠它，没落盘就等于谎报可撤销）" % journal)

        check("set_text", write.get("ok") is True and text_of(doc, 3) == "第三段：已改写",
              "COM=%r detail=%s" % (text_of(doc, 3), json.dumps(write.get("detail"), ensure_ascii=False)[:120]))
        check("set_text_keeps_count", doc.Paragraphs.Count == 4, "段数变成 %s" % doc.Paragraphs.Count)

        # ── 4. 覆盖非空段：**不问，直接改**，且 undo 能把原文退回来（ADR-049） ──
        # 判据三件：① 不带 confirm 也 ok ② 正文真的变了 ③ undo 之后回到原文
        # 原来是 overwrite_blocked / overwrite_not_applied 两条，钉的是旧闸门；
        # 闸门拆掉后它们会替已经不存在的行为站岗，所以一起掉头。
        p2_before = text_of(doc, 2)
        direct = call("word_apply_ops", {
            "ops": [{"op": "set_paragraph_text", "paragraph": 2, "text": "第二段：直接覆盖"}],
        })
        d_detail = direct.get("detail") or {}
        check("overwrite_no_confirm_needed",
              direct.get("ok") is True and text_of(doc, 2) == "第二段：直接覆盖"
              and [int(x) for x in (d_detail.get("overwrote") or [])] == [1],
              "ok=%s COM=%r overwrote=%r"
              % (direct.get("ok"), text_of(doc, 2), d_detail.get("overwrote")))

        undone = call("undo", {"confirm": True})
        check("overwrite_undo_restores_com_readback",
              undone.get("ok") is True and text_of(doc, 2) == p2_before,
              "undo_ok=%s COM=%r（期望 %r）" % (undone.get("ok"), text_of(doc, 2), p2_before))
        if text_of(doc, 2) != p2_before:
            doc.Paragraphs(2).Range.Text = p2_before   # 兜底还原，后面的用例假设它是原文

        # ── 5. replace_text 走 Find，保住段内格式（这里只验文本对） ──
        rep = call("word_apply_ops", {
            "ops": [{"op": "replace_text", "paragraphs": [4], "find": "结尾", "replace": "收尾"}],
        })
        check("replace_text", rep.get("ok") is True and text_of(doc, 4) == "第四段：收尾",
              "COM=%r" % text_of(doc, 4))

        # ── 6. 样式 / 字体 / 段落格式 ──
        style = call("word_apply_ops", {
            "ops": [{"op": "set_style", "paragraph": 1, "style_built_in": "Heading1"}],
        })
        check("set_style", style.get("ok") is True,
              "COM style=%r" % str(doc.Paragraphs(1).Style.NameLocal))

        font = call("word_apply_ops", {
            "ops": [{"op": "set_font", "paragraph": 4, "font": {"bold": True, "size": 16, "color": "#FF0000"}}],
        })
        com_font = doc.Paragraphs(4).Range.Font
        check("set_font", font.get("ok") is True and int(com_font.Bold) != 0 and abs(float(com_font.Size) - 16) < 0.1,
              "bold=%s size=%s" % (com_font.Bold, com_font.Size))

        fmt = call("word_apply_ops", {
            "ops": [{"op": "set_paragraph_format", "paragraph": 4,
                     "format": {"alignment": "center", "space_after": 12}}],
        })
        com_fmt = doc.Paragraphs(4).Format
        check("set_paragraph_format",
              fmt.get("ok") is True and int(com_fmt.Alignment) == 1 and abs(float(com_fmt.SpaceAfter) - 12) < 0.5,
              "align=%s space_after=%s" % (com_fmt.Alignment, com_fmt.SpaceAfter))

        # ── 7. 结构性 op：插段 / 删段 ──
        count_before = doc.Paragraphs.Count
        ins = call("word_apply_ops", {
            "ops": [{"op": "insert_paragraph", "at": count_before + 1, "position": "after", "text": "新加的一段"}],
        })
        check("insert_paragraph",
              ins.get("ok") is True and doc.Paragraphs.Count == count_before + 1
              and text_of(doc, count_before + 1) == "新加的一段",
              "count=%s last=%r" % (doc.Paragraphs.Count, text_of(doc, doc.Paragraphs.Count)))

        count_before_del = doc.Paragraphs.Count
        dels = call("word_apply_ops", {
            "ops": [{"op": "delete_paragraphs", "from": 3, "to": 3}],
        })
        check("delete_paragraphs",
              dels.get("ok") is True and doc.Paragraphs.Count == count_before_del - 1,
              "count=%s (before %s)" % (doc.Paragraphs.Count, count_before_del))

        # ── 8. 表格 / 批注 ──
        tables_before = doc.Tables.Count
        tbl = call("word_apply_ops", {
            "ops": [{"op": "insert_table", "rows": 2, "columns": 2, "values": [["A", "B"], ["C", "D"]]}],
        })
        check("insert_table", tbl.get("ok") is True and doc.Tables.Count == tables_before + 1,
              "tables=%s" % doc.Tables.Count)
        if doc.Tables.Count > tables_before:
            table = doc.Tables(doc.Tables.Count)
            cell = str(table.Cell(2, 2).Range.Text).rstrip("\r\a ")
            check("insert_table_values", cell == "D", "cell(2,2)=%r" % cell)

        comments_before = doc.Comments.Count
        cmt = call("word_apply_ops", {
            "ops": [{"op": "add_comment", "paragraph": 1, "text": "这条是验收写的批注"}],
        })
        check("add_comment", cmt.get("ok") is True and doc.Comments.Count == comments_before + 1,
              "comments=%s" % doc.Comments.Count)

        if doc.Comments.Count > comments_before:
            last = doc.Comments(doc.Comments.Count)
            body = str(last.Range.Text)
            check("add_comment_text", "验收写的批注" in body, "text=%r" % body[:60])

        # ── 9. 该拒的要拒 ──
        out_of_range = call("word_apply_ops", {
            "ops": [{"op": "set_paragraph_text", "paragraph": 9999, "text": "x"}],
        })
        of_detail = out_of_range.get("detail") or {}
        of_failures = of_detail.get("failures") or []
        of_code = (of_failures[0].get("code") if of_failures else None)
        check("out_of_range", out_of_range.get("ok") is False and of_code == "invalid_range",
              "code=%s inner=%s" % (out_of_range.get("code"), of_code))

        structural_order = call("word_apply_ops", {
            "ops": [
                {"op": "insert_paragraph", "at": 1, "position": "before", "text": "x"},
                {"op": "set_paragraph_text", "paragraph": 2, "text": "y"},
            ],
        })
        check("structural_must_be_last",
              structural_order.get("ok") is False and structural_order.get("code") == "invalid_args",
              "code=%s" % structural_order.get("code"))

        newline = call("word_apply_ops", {
            "ops": [{"op": "set_paragraph_text", "paragraph": 4, "text": "两行\n文本"}],
        })
        nl_detail = newline.get("detail") or {}
        nl_failures = nl_detail.get("failures") or []
        nl_code = (nl_failures[0].get("code") if nl_failures else None)
        check("text_with_newline_rejected",
              newline.get("ok") is False and nl_code == "invalid_args",
              "code=%s inner=%s" % (newline.get("code"), nl_code))

        # ── 9a. P0-4 失败详情：valid_range 必须与 COM 读到的段数/表数一致 ──
        of_first = of_failures[0] if of_failures else {}
        of_range = of_first.get("valid_range") or {}
        of_usage = of_first.get("usage") or {}
        of_avail = of_first.get("available") or {}
        com_doc = app.ActiveDocument
        com_paragraphs = int(com_doc.Paragraphs.Count)
        com_tables = int(com_doc.Tables.Count)
        check("failure_valid_range_matches_com",
              of_range.get("paragraph") == "1..%d" % com_paragraphs
              and of_range.get("table") == "1..%d" % com_tables,
              "hints=%r com=%d/%d" % (of_range.get("paragraph"), com_paragraphs, com_tables))
        check("failure_usage_has_contract_fields",
              of_usage.get("guide") == "word_writing"
              and any(f.get("name") == "paragraph" and f.get("type") == "integer"
                      for f in (of_usage.get("fields") or [])),
              "guide=%r fields=%d" % (of_usage.get("guide"), len(of_usage.get("fields") or [])))
        check("failure_available_ops_from_catalog",
              "delete_table_column" in (of_avail.get("ops") or [])
              and "word_structure" in (of_avail.get("guides") or []),
              "ops=%d" % len(of_avail.get("ops") or []))
        check("failure_fix_and_submitted",
              bool(of_first.get("fix"))
              and (of_usage.get("submitted") or {}).get("paragraph") == 9999,
              json.dumps(of_first, ensure_ascii=False)[:180])

        typo = call("word_apply_ops", {
            "ops": [{"op": "set_paragraph_txt", "paragraph": 1, "text": "x"}],
        })
        typo_hints = (typo.get("detail") or {}).get("hints") or {}
        typo_near = typo_hints.get("did_you_mean") or []
        check("preflight_typo_did_you_mean",
              typo.get("ok") is False and typo.get("code") == "invalid_args"
              and bool(typo_near) and typo_near[0] == "set_paragraph_text",
              "code=%s near=%r" % (typo.get("code"), typo_near[:2]))
        check("preflight_typo_usage_has_hint",
              "available.ops" in ((typo_hints.get("usage") or {}).get("hint") or ""),
              json.dumps(typo_hints.get("usage"), ensure_ascii=False)[:160])

        since = start_marker
        fresh_errors = [r for r in read_log_tail() if r.get("event") == "internal_error"
                        and (r.get("ts") or "") >= since]
        check("no_internal_errors", not fresh_errors,
              json.dumps(fresh_errors[:2], ensure_ascii=False) if fresh_errors else "")

        # ── 9b. 目录 / 书签 / 刷新：真 COM 读回 + 查修闭环（ADR-038） ──
        toc_doc = app.Documents.Add()
        toc_doc.Content.Text = "\r".join([
            "第一章 总则", "第一节 范围", "正文一段", "第二章 职责", "正文二段",
        ])
        toc_doc.Paragraphs(1).Style = -2   # Heading1
        toc_doc.Paragraphs(2).Style = -3   # Heading2
        toc_doc.Paragraphs(4).Style = -2

        # 先验无目录的普通段落：书签只能覆盖这一段，首字不能被"后移一格"吃掉
        plain = call("word_apply_ops", {"ops": [
            {"op": "insert_bookmark", "bookmark_name": "plain_1", "paragraph": 2}]})
        plain_text = (str(toc_doc.Bookmarks("plain_1").Range.Text)
                      .replace("\r", "").replace("\x07", "").strip()
                      if toc_doc.Bookmarks.Exists("plain_1") else "")
        check("insert_bookmark_plain_paragraph",
              plain.get("ok") is True and plain_text == "第一节 范围",
              "ok=%s text=%r" % (plain.get("ok"), plain_text))
        if toc_doc.Bookmarks.Exists("plain_1"):
            toc_doc.Bookmarks("plain_1").Delete()

        def toc_entries(d):
            return [x for x in str(d.TablesOfContents(1).Range.Text).split("\r") if x.strip()]

        toc = call("word_apply_ops", {"ops": [{"op": "insert_toc", "at": 1}]})
        check("insert_toc",
              toc.get("ok") is True and toc_doc.TablesOfContents.Count == 1,
              "count=%s detail=%s" % (toc_doc.TablesOfContents.Count,
                                      json.dumps(toc.get("detail"), ensure_ascii=False)[:160]))
        check("insert_toc_entries_match_headings",
              len(toc_entries(toc_doc)) == 3 and toc_doc.Paragraphs.Count == 8,
              "entries=%s paragraphs=%s" % (toc_entries(toc_doc), toc_doc.Paragraphs.Count))

        # 书签：插完 COM 读回范围文本；同名/非法名都要被挡，且旧书签不许被静默挪走
        bm = call("word_apply_ops", {"ops": [
            {"op": "insert_bookmark", "bookmark_name": "chapter_1", "paragraph": 4}]})
        bm_text = (str(toc_doc.Bookmarks("chapter_1").Range.Text)
                   .replace("\r", "").replace("\x07", "").strip()
                   if toc_doc.Bookmarks.Exists("chapter_1") else "")
        check("insert_bookmark_com_readback",
              bm.get("ok") is True and bm_text == "第一章 总则",
              "ok=%s exists=%s text=%r" % (bm.get("ok"), toc_doc.Bookmarks.Exists("chapter_1"), bm_text))

        dup = call("word_apply_ops", {"ops": [
            {"op": "insert_bookmark", "bookmark_name": "chapter_1", "paragraph": 5}]})
        dup_failures = (dup.get("detail") or {}).get("failures") or []
        check("insert_bookmark_dup_rejected",
              dup.get("ok") is False and any("已存在" in str(f.get("message", "")) for f in dup_failures)
              and toc_doc.Bookmarks.Count == 1,
              "code=%s failures=%s count=%s" % (dup.get("code"),
                  json.dumps(dup_failures, ensure_ascii=False)[:180], toc_doc.Bookmarks.Count))
        bm_after = str(toc_doc.Bookmarks("chapter_1").Range.Text).replace("\r", "").strip()
        check("insert_bookmark_not_moved", bm_after == "第一章 总则", "text=%r" % bm_after)

        bad = call("word_apply_ops", {"ops": [
            {"op": "insert_bookmark", "bookmark_name": "1bad", "paragraph": 5}]})
        check("insert_bookmark_bad_name_rejected",
              bad.get("ok") is False and bad.get("code") == "invalid_args",
              "code=%s detail=%s" % (bad.get("code"),
                  json.dumps(bad.get("detail"), ensure_ascii=False)[:160]))

        # 造脏：把「正文一段」改成 Heading2 → 标题 4 个、目录还是 3 条
        dirty = call("word_apply_ops", {"ops": [
            {"op": "set_style", "paragraph": 6, "style": "标题 2"}]})
        style6 = str(toc_doc.Paragraphs(6).Style.NameLocal)
        check("toc_dirty_style_applied",
              dirty.get("ok") is True and ("标题 2" in style6 or "Heading 2" in style6),
              "ok=%s style=%s" % (dirty.get("ok"), style6))
        check("toc_stale_before_refresh", len(toc_entries(toc_doc)) == 3,
              "entries=%s" % toc_entries(toc_doc))

        # 关键实现判据：单靠 doc.Fields.Update() 刷不动目录（返回 0 也不算刷过）
        toc_doc.Fields.Update()
        check("fields_update_alone_does_not_refresh_toc",
              len(toc_entries(toc_doc)) == 3,
              "entries=%s" % toc_entries(toc_doc))

        stale_check = call("check_document", {})
        stale_detail = stale_check.get("detail") or {}
        stale_issues = [i for i in (stale_detail.get("issues") or []) if i.get("rule") == "toc_stale"]
        check("check_reports_toc_stale", len(stale_issues) == 1,
              "rules=%s" % sorted({i.get("rule") for i in (stale_detail.get("issues") or [])}))
        check("check_rules_has_toc_stale",
              "toc_stale" in (stale_detail.get("rules") or []),
              "rules=%s" % (stale_detail.get("rules"),))

        sugg = stale_issues[0].get("suggest") if stale_issues else None
        check("toc_stale_suggest_shape", sugg == {"op": "update_fields"},
              "suggest=%s" % json.dumps(sugg, ensure_ascii=False))

        if isinstance(sugg, dict):
            fixed = call("word_apply_ops", {"ops": [sugg]})   # 原样提交，不改写
            after_entries = toc_entries(toc_doc)
            check("update_fields_applied", fixed.get("ok") is True,
                  "ok=%s detail=%s" % (fixed.get("ok"),
                      json.dumps(fixed.get("detail"), ensure_ascii=False)[:160]))
            check("update_fields_com_readback",
                  len(after_entries) == 4 and any("正文一段" in e for e in after_entries),
                  "entries=%s paragraphs=%s" % (after_entries, toc_doc.Paragraphs.Count))

            again = call("check_document", {})
            again_rules = {i.get("rule") for i in ((again.get("detail") or {}).get("issues") or [])}
            check("toc_stale_rule_gone", "toc_stale" not in again_rules,
                  "rules=%s" % sorted(again_rules))
        else:
            check("update_fields_applied", False, "没拿到 suggest，跳过")
            check("update_fields_com_readback", False, "没拿到 suggest，跳过")
            check("toc_stale_rule_gone", False, "没拿到 suggest，跳过")

        try:
            toc_doc.Close(SaveChanges=False)
        except Exception:
            pass

        # ── 11. undo：写 → 预览 → 真撤 → COM 读回原值 ──
        undo_doc = app.Documents.Add()
        undo_doc.Content.Text = "原值一\r\r原值三"   # 第 2 段空，改它不需要确认

        wrote = call("word_apply_ops", {
            "ops": [{"op": "set_paragraph_text", "paragraph": 2, "text": "临时写的"}],
        })
        task = (wrote.get("detail") or {}).get("journal")
        check("undo_write_first",
              wrote.get("ok") is True and text_of(undo_doc, 2) == "临时写的" and bool(task),
              "journal=%r text=%r" % (task, text_of(undo_doc, 2)))

        # 预览：一个字都不许改（这一条最容易写成"预览也改了"）
        preview = call("undo", {})
        check("undo_preview_ok", preview.get("ok") is True,
              json.dumps(preview, ensure_ascii=False)[:200])
        check("undo_preview_no_change", text_of(undo_doc, 2) == "临时写的",
              "预览把文档改了：%r" % text_of(undo_doc, 2))

        # 真撤：恢复成空段
        done = call("undo", {"confirm": True})
        check("undo_applied", done.get("ok") is True and text_of(undo_doc, 2) == "",
              "text=%r detail=%s" % (text_of(undo_doc, 2),
                                     json.dumps(done.get("detail"), ensure_ascii=False)[:160]))
        check("undo_keeps_count", undo_doc.Paragraphs.Count == 3, "count=%s" % undo_doc.Paragraphs.Count)

        # 撤一条不存在的任务：必须明确拒绝，不能假装撤过
        missing = call("undo", {"task_id": "word-19990101-000000:99", "confirm": True})
        check("undo_unknown_task", missing.get("ok") is False and missing.get("code") == "invalid_args",
              "code=%s" % missing.get("code"))

        try:
            undo_doc.Close(SaveChanges=False)
        except Exception:
            pass

        # ── 12. check_document：干净文档零问题，脏文档逐条报出 ──
        clean_doc = app.Documents.Add()
        clean_doc.Content.Text = "第一段正文，没有占位文字。\r第二段正文，也没有。"
        clean = call("check_document", {})
        clean_detail = clean.get("detail") or {}
        check("check_clean_zero", clean.get("ok") is True and clean_detail.get("count") == 0,
              "count=%s issues=%s" % (clean_detail.get("count"),
                                      json.dumps(clean_detail.get("issues"), ensure_ascii=False)[:200]))

        dirty_doc = app.Documents.Add()
        dirty_doc.Content.Text = "\r".join([
            "1. 总则",        # 1 Heading1
            "1.1 范围",       # 2 Heading3 → 跳级 + 编号层次不符
            "3. 权限",        # 3 Heading1 → 断号（1 直接跳到 3）
            "待补充",         # 4 占位文字
            "",               # 5 连续空段
            "",               # 6
            "",               # 7
            "正文大字号",     # 8 字号 20
            "正文小字号",     # 9 字号 10.5
        ])
        dirty_doc.Paragraphs(1).Style = -2   # wdStyleHeading1
        dirty_doc.Paragraphs(2).Style = -4   # wdStyleHeading3
        dirty_doc.Paragraphs(3).Style = -2
        dirty_doc.Paragraphs(8).Range.Font.Size = 20
        dirty_doc.Paragraphs(9).Range.Font.Size = 10.5

        end = int(dirty_doc.Content.End)
        dirty_doc.Tables.Add(dirty_doc.Range(end - 1, end - 1), 2, 10)   # 10 列 → 太宽

        dirty = call("check_document", {})
        dirty_detail = dirty.get("detail") or {}
        found = {i.get("rule") for i in (dirty_detail.get("issues") or [])}
        check("check_ok", dirty.get("ok") is True, json.dumps(dirty_detail, ensure_ascii=False)[:200])
        check("check_placeholder", "placeholder_left" in found, "rules=%s" % sorted(found))
        check("check_heading_skip", "heading_level_skip" in found, "rules=%s" % sorted(found))
        check("check_number_gap", "heading_number_gap" in found, "rules=%s" % sorted(found))
        check("check_empty_streak", "empty_paragraph_streak" in found, "rules=%s" % sorted(found))
        check("check_table_wide", "table_too_wide" in found, "rules=%s" % sorted(found))
        check("check_level_mismatch", "heading_number_level_mismatch" in found, "rules=%s" % sorted(found))

        # ── 13. 查修闭环：3×27 表 → suggest 删列 → COM 读回列数 → 再 check ──
        fix_doc = app.Documents.Add()
        fix_doc.Content.Text = "查修闭环测试"
        end = int(fix_doc.Content.End)
        fix_doc.Tables.Add(fix_doc.Range(end - 1, end - 1), 3, 27)   # 27 列，全空

        wide = call("check_document", {})
        wide_detail = wide.get("detail") or {}
        rules = [i for i in (wide_detail.get("issues") or []) if i.get("rule") == "table_too_wide"]
        sugg = rules[0].get("suggest") if rules else None

        check("check_table_suggest",
              isinstance(sugg, dict) and sugg.get("op") == "delete_table_column" and sugg.get("count") == 19,
              "fixable=%s issues=%s" % (wide_detail.get("fixable"),
                                        json.dumps(wide_detail.get("issues"), ensure_ascii=False)[:240]))
        check("check_rules_single_source",
              "table_too_wide" in (wide_detail.get("rules") or []),
              "rules=%s" % (wide_detail.get("rules"),))

        # 编号/样式不符那条也要给得出候选 set_style（提示词里教的字段必须真实存在）
        mismatch = [i for i in (dirty_detail.get("issues") or [])
                    if i.get("rule") == "heading_number_level_mismatch"]
        check("check_style_suggest",
              bool(mismatch) and all((i.get("suggest") or {}).get("op") == "set_style" for i in mismatch),
              "issues=%s" % json.dumps(mismatch, ensure_ascii=False)[:200])

        if isinstance(sugg, dict):
            applied = call("word_apply_ops", {"ops": [sugg]})   # 原样提交，不改写字段名
            cols_after = int(fix_doc.Tables(1).Columns.Count)
            check("table_suggest_applied_com_readback",
                  applied.get("ok") is True and cols_after == 8,
                  "cols=%d detail=%s" % (cols_after,
                      json.dumps(applied.get("detail"), ensure_ascii=False)[:160]))

            again = call("check_document", {})
            again_found = {i.get("rule") for i in ((again.get("detail") or {}).get("issues") or [])}
            check("table_suggest_check_cleared", "table_too_wide" not in again_found,
                  "rules=%s" % sorted(again_found))
        else:
            check("table_suggest_applied_com_readback", False, "没拿到 suggest，跳过")
            check("table_suggest_check_cleared", False, "没拿到 suggest，跳过")

        # ── 14. 表格结构 7 op（ADR-039）：每个场景独立干净文档，全部 COM 独立读回 ──
        # 为什么要新文档：探测发现 `Content.End-1` 在文末已有表时会把新表插进旧表里，
        # 之后所有行列数都不可信。验收自己不制造这种脏夹具。
        def bgr(hex_color: str) -> int:
            h = hex_color.lstrip("#")
            return int(h[4:6], 16) << 16 | int(h[2:4], 16) << 8 | int(h[0:2], 16)

        def cell_text(t, r, c) -> str:
            return str(t.Cell(r, c).Range.Text).replace("\r", "").replace("\x07", "")

        def fresh(rows, cols, fill=True):
            d = app.Documents.Add()
            d.Content.Text = "表前一段"
            e = int(d.Content.End)
            t = d.Tables.Add(d.Range(e - 1, e - 1), rows, cols)
            if fill:
                for rr in range(1, rows + 1):
                    for cc in range(1, cols + 1):
                        t.Cell(rr, cc).Range.Text = "r%dc%d" % (rr, cc)
            return d, t

        def inner_code(res):
            """规划失败时外层是 need_fix，真正的码在 detail.failures[0].code。"""
            fs = (res.get("detail") or {}).get("failures") or []
            return fs[0].get("code") if fs else res.get("code")

        def close(d):
            try:
                d.Close(SaveChanges=False)
            except Exception:
                pass

        def submit(op, **extra):
            payload = {"ops": [op]}
            payload.update(extra)
            return call("word_apply_ops", payload)

        # 14a. 插行：count=2 与插到末尾
        d, t = fresh(3, 4)
        r = submit({"op": "insert_table_row", "table": 1, "row": 2, "count": 2})
        check("table_insert_row_ok", r.get("ok") is True,
              json.dumps(r.get("detail"), ensure_ascii=False)[:160])
        check("table_insert_row_com_readback",
              int(t.Rows.Count) == 5 and int(t.Columns.Count) == 4
              and cell_text(t, 2, 1) == "" and cell_text(t, 3, 1) == ""
              and cell_text(t, 4, 1) == "r2c1",
              "rows=%s cols=%s r2c1=%r r4c1=%r" % (t.Rows.Count, t.Columns.Count,
                                                   cell_text(t, 2, 1), cell_text(t, 4, 1)))
        end = submit({"op": "insert_table_row", "table": 1, "row": 6})
        check("table_insert_row_at_end",
              end.get("ok") is True and int(t.Rows.Count) == 6 and cell_text(t, 6, 1) == "",
              "rows=%s r6c1=%r" % (t.Rows.Count, cell_text(t, 6, 1)))
        close(d)

        # 14b. 删行：有内容也**不问人**（ADR-050），回执标覆盖 + 给宿主撤销批号；空行照删
        d, t = fresh(3, 4, fill=False)
        t.Cell(1, 1).Range.Text = "有内容"
        t.Cell(3, 1).Range.Text = "尾部"
        hit = submit({"op": "delete_table_row", "table": 1, "row": 1})
        hd = hit.get("detail") or {}
        check("table_delete_row_no_confirm",
              hit.get("ok") is True and int(t.Rows.Count) == 2 and cell_text(t, 1, 1) == "",
              "code=%s rows=%s r1c1=%r" % (hit.get("code"), t.Rows.Count, cell_text(t, 1, 1)))
        check("table_delete_row_marks_overwrote",
              hd.get("overwrote") == [1] and bool(hd.get("host_undo_id")) and bool(hd.get("undo_unit")),
              "overwrote=%r host=%r undo_unit=%r" % (hd.get("overwrote"), hd.get("host_undo_id"),
                                                     hd.get("undo_unit")))
        blank = submit({"op": "delete_table_row", "table": 1, "row": 1})
        check("table_delete_row_blank_ok",
              blank.get("ok") is True and int(t.Rows.Count) == 1 and cell_text(t, 1, 1) == "尾部",
              "rows=%s r1c1=%r" % (t.Rows.Count, cell_text(t, 1, 1)))
        close(d)

        # 14c. 插列
        d, t = fresh(3, 4)
        r = submit({"op": "insert_table_column", "table": 1, "column": 3, "count": 2})
        check("table_insert_column_com_readback",
              r.get("ok") is True and int(t.Columns.Count) == 6
              and cell_text(t, 1, 3) == "" and cell_text(t, 1, 4) == ""
              and cell_text(t, 1, 5) == "r1c3",
              "cols=%s c3=%r c5=%r" % (t.Columns.Count, cell_text(t, 1, 3), cell_text(t, 1, 5)))
        close(d)

        # 14d. 合并：内容拼接、格子数少一；合并过的表再按坐标编辑一律拒（含 delete_table_column）
        d, t = fresh(3, 3)
        before_cells = int(t.Range.Cells.Count)
        r = submit({"op": "merge_table_cells", "table": 1,
                    "row": 1, "column": 1, "to_row": 1, "to_column": 2})
        merged = cell_text(t, 1, 1)
        check("table_merge_com_readback",
              r.get("ok") is True and int(t.Range.Cells.Count) == before_cells - 1
              and "r1c1" in merged and "r1c2" in merged,
              "cells=%s text=%r" % (t.Range.Cells.Count, merged))
        guard = submit({"op": "delete_table_column", "table": 1, "column": 3})
        guard_text = json.dumps(guard, ensure_ascii=False)
        check("table_merged_guard_rejected",
              inner_code(guard) == "invalid_args" and "合并" in guard_text,
              "code=%s msg=%s" % (inner_code(guard), guard_text[:180]))
        check("table_merged_guard_no_change",
              int(t.Range.Cells.Count) == before_cells - 1 and int(t.Columns.Count) == 3,
              "cells=%s cols=%s" % (t.Range.Cells.Count, t.Columns.Count))
        close(d)

        # 14e. 拆分：行列数与格子数按 COM 读回；拆过的表不是规整表，后续坐标编辑被拒
        d, t = fresh(2, 2)
        r = submit({"op": "split_table_cell", "table": 1,
                    "row": 1, "column": 1, "rows": 2, "columns": 2})
        check("table_split_com_readback",
              r.get("ok") is True and int(t.Rows.Count) == 3
              and int(t.Columns.Count) == 3 and int(t.Range.Cells.Count) == 7,
              "rows=%s cols=%s cells=%s" % (t.Rows.Count, t.Columns.Count, t.Range.Cells.Count))
        guard = submit({"op": "insert_table_row", "table": 1, "row": 2})
        check("table_split_guard",
              inner_code(guard) == "invalid_args" and int(t.Rows.Count) == 3,
              "code=%s rows=%s" % (inner_code(guard), t.Rows.Count))
        close(d)

        # 14f. 单元格格式：底色 / 字体 / 对齐逐项 COM 读回，且只作用于指定矩形
        d, t = fresh(2, 3)
        fmt = {"shading": "#DDEBF7", "font_color": "#FF0000", "bold": True,
               "font_size": 14, "alignment": "center", "vertical_alignment": "center"}
        r = submit({"op": "set_table_cell_format", "table": 1,
                    "row": 1, "column": 1, "to_row": 1, "to_column": 3, "cell_format": fmt})
        c11, c13, c21 = t.Cell(1, 1), t.Cell(1, 3), t.Cell(2, 1)
        check("table_format_shading_com",
              r.get("ok") is True
              and int(c11.Shading.BackgroundPatternColor) == bgr("#DDEBF7")
              and int(c13.Shading.BackgroundPatternColor) == bgr("#DDEBF7")
              and int(c21.Shading.BackgroundPatternColor) != bgr("#DDEBF7"),
              "c11=%s c13=%s c21=%s" % (c11.Shading.BackgroundPatternColor,
                                        c13.Shading.BackgroundPatternColor,
                                        c21.Shading.BackgroundPatternColor))
        check("table_format_font_com",
              int(c11.Range.Font.Bold) == -1
              and abs(float(c11.Range.Font.Size) - 14) < 0.01
              and int(c11.Range.Font.Color) == bgr("#FF0000")
              and int(c21.Range.Font.Bold) == 0,
              "bold=%s size=%s color=%s below=%s" % (c11.Range.Font.Bold, c11.Range.Font.Size,
                                                     c11.Range.Font.Color, c21.Range.Font.Bold))
        check("table_format_align_com",
              int(c11.Range.ParagraphFormat.Alignment) == 1 and int(c11.VerticalAlignment) == 1
              and int(c21.VerticalAlignment) != 1,
              "para=%s vert=%s below=%s" % (c11.Range.ParagraphFormat.Alignment,
                                            c11.VerticalAlignment, c21.VerticalAlignment))
        bad_key = submit({"op": "set_table_cell_format", "table": 1,
                          "row": 1, "column": 1, "cell_format": {"colour": "#FFF"}})
        check("table_format_unknown_key_rejected",
              bad_key.get("code") == "invalid_args",
              "code=%s" % bad_key.get("code"))
        bad_color = submit({"op": "set_table_cell_format", "table": 1,
                            "row": 1, "column": 1, "cell_format": {"shading": "blue"}})
        check("table_format_bad_color_rejected",
              inner_code(bad_color) == "invalid_args"
              and int(t.Cell(1, 1).Shading.BackgroundPatternColor) == bgr("#DDEBF7"),
              "code=%s shade=%s" % (inner_code(bad_color), t.Cell(1, 1).Shading.BackgroundPatternColor))
        close(d)

        # 14g. 表格样式：别名 / 本地化名 / 不认的英文名
        d, t = fresh(2, 2)
        alias = submit({"op": "set_table_style", "table": 1, "table_style": "table_grid"})
        check("table_style_alias_com",
              alias.get("ok") is True and str(t.Style.NameLocal) == "网格型",
              "style=%r" % str(t.Style.NameLocal))
        local = submit({"op": "set_table_style", "table": 1, "table_style": "网格表 1 浅色"})
        check("table_style_local_name_com",
              local.get("ok") is True and str(t.Style.NameLocal) == "网格表 1 浅色",
              "style=%r" % str(t.Style.NameLocal))
        unknown = submit({"op": "set_table_style", "table": 1, "table_style": "Table Grid"})
        check("table_style_unknown_rejected",
              inner_code(unknown) == "invalid_args" and str(t.Style.NameLocal) == "网格表 1 浅色",
              "code=%s style=%r" % (inner_code(unknown), str(t.Style.NameLocal)))
        close(d)

        # 14h. 约束：两条结构性表格 op 同批被拦、越界坐标被拦、表序号越界被拦，且表一个格子没动
        d, t = fresh(3, 4)
        two = call("word_apply_ops", {"ops": [
            {"op": "insert_table_row", "table": 1, "row": 2},
            {"op": "split_table_cell", "table": 1, "row": 1, "column": 1, "rows": 2, "columns": 1},
        ]})
        check("table_two_structural_rejected",
              two.get("code") == "invalid_args" and int(t.Rows.Count) == 3,
              "code=%s rows=%s" % (two.get("code"), t.Rows.Count))
        far = submit({"op": "insert_table_row", "table": 1, "row": 99})
        check("table_row_out_of_range",
              inner_code(far) == "invalid_range" and int(t.Rows.Count) == 3,
              "code=%s rows=%s" % (inner_code(far), t.Rows.Count))
        no_table = submit({"op": "insert_table_row", "table": 9, "row": 1})
        check("table_index_out_of_range",
              inner_code(no_table) == "invalid_range" and int(t.Rows.Count) == 3,
              "code=%s rows=%s" % (inner_code(no_table), t.Rows.Count))
        close(d)

        # ── 15. 页眉页脚 / 页面设置 / 分节（ADR-040）：全部 COM 独立读回 ──
        # 探测结论：{PAGE} 要落成真域、新节页眉默认链接到前一节、分节符让段落数 +1、
        # 多节时 doc.PageSetup 读回 9999999（未定义），判据一律走 Sections(i).PageSetup。
        def page_fresh():
            d = app.Documents.Add()
            d.Content.Text = "第一段\r第二段\r第三段"
            return d

        def story(d, section=1, kind=1, footer=False):
            return (d.Sections(section).Footers(kind) if footer
                    else d.Sections(section).Headers(kind))

        def htext(hf):
            return str(hf.Range.Text).rstrip("\r\n\x0c ")

        CM = 72.0 / 2.54

        # 15a. {PAGE} / {NUMPAGES} 落成真域，正文段数与文字一个都没动
        d = page_fresh()
        r = submit({"op": "set_header_footer", "text": "第 {PAGE} 页 / 共 {NUMPAGES} 页"})
        h = story(d)
        check("page_header_ok", r.get("ok") is True,
              json.dumps(r.get("detail"), ensure_ascii=False)[:160])
        # PAGE 域的**结果数字**由 Word 完成分页后给出：独立 COM 探测是 1，
        # 但加载项验收里同时开着主文档，新文档还没分页时是 0。工具只保证占位变成真域，
        # 所以判据认「文本形状 + 域代码 + 域数量 + 结果是数字」，不认具体页码。
        page_text = htext(h)
        check("page_header_text_com",
              re.fullmatch(r"第 \d+ 页 / 共 \d+ 页", page_text) is not None,
              "COM=%r" % page_text)
        fc = int(h.Range.Fields.Count)
        codes = [str(h.Range.Fields(i).Code.Text) for i in range(1, fc + 1)]
        check("page_header_fields_com",
              fc == 2 and "PAGE" in codes[0] and "NUMPAGES" in codes[1],
              "fields=%s codes=%r" % (fc, codes))
        results = [str(h.Range.Fields(i).Result.Text) for i in range(1, fc + 1)]
        check("page_header_field_results_com",
              len(results) == 2 and all(x.isdigit() for x in results) and results[1] == "1",
              "results=%r" % results)
        check("page_header_no_placeholder_left", "{PAGE}" not in page_text and "{NUMPAGES}" not in page_text)
        check("page_header_body_untouched",
              int(d.Paragraphs.Count) == 3 and text_of(d, 2) == "第二段",
              "paragraphs=%s p2=%r" % (d.Paragraphs.Count, text_of(d, 2)))

        # 15b. 覆盖已有页眉：不问，直接改（ADR-049；旧快照进 journal，靠 undo 退）
        direct_hf = submit({"op": "set_header_footer", "text": "抬头二"})
        check("page_header_overwrite_direct",
              direct_hf.get("ok") is True and htext(story(d)) == "抬头二",
              "ok=%s COM=%r" % (direct_hf.get("ok"), htext(story(d))))
        close(d)

        # 15c. 页脚独立、首页/偶数页页眉自动开文档级开关
        d = page_fresh()
        f = submit({"op": "set_header_footer", "target": "footer", "text": "页脚 A"})
        check("page_footer_com", f.get("ok") is True and htext(story(d, footer=True)) == "页脚 A",
              "COM=%r" % htext(story(d, footer=True)))
        check("page_footer_header_untouched", htext(story(d)) == "", "COM=%r" % htext(story(d)))
        first = submit({"op": "set_header_footer", "kind": "first", "text": "封面"})
        check("page_first_header_com",
              first.get("ok") is True and htext(story(d, kind=2)) == "封面",
              "COM=%r" % htext(story(d, kind=2)))
        check("page_first_header_switch",
              bool(d.PageSetup.DifferentFirstPageHeaderFooter) and htext(story(d)) == "",
              "switch=%s primary=%r" % (d.PageSetup.DifferentFirstPageHeaderFooter, htext(story(d))))
        even = submit({"op": "set_header_footer", "kind": "even", "target": "footer", "text": "偶数页"})
        check("page_even_footer_com",
              even.get("ok") is True and htext(story(d, kind=3, footer=True)) == "偶数页",
              "COM=%r" % htext(story(d, kind=3, footer=True)))
        check("page_even_footer_switch",
              bool(d.PageSetup.OddAndEvenPagesHeaderFooter),
              "switch=%s" % d.PageSetup.OddAndEvenPagesHeaderFooter)
        close(d)

        # 15d. 页面设置：厘米 → 磅、方向与纸型、两个文档级开关
        d = page_fresh()
        setup = {"left_margin": 3, "right_margin": 2, "top_margin": 2.5, "bottom_margin": 2.5,
                 "orientation": "landscape", "paper_size": "a4",
                 "different_first_page": True, "odd_even_headers": True}
        r = submit({"op": "set_page_setup", "section": 1, "page_setup": setup})
        ps = d.Sections(1).PageSetup
        pairs = [("LeftMargin", 3), ("RightMargin", 2), ("TopMargin", 2.5), ("BottomMargin", 2.5)]
        check("page_setup_ok", r.get("ok") is True,
              json.dumps(r.get("detail"), ensure_ascii=False)[:160])
        check("page_setup_margins_com",
              all(abs(float(getattr(ps, key)) - cm * CM) < 0.2 for key, cm in pairs),
              "L=%s R=%s T=%s B=%s" % (ps.LeftMargin, ps.RightMargin, ps.TopMargin, ps.BottomMargin))
        check("page_setup_orientation_paper_com",
              int(ps.Orientation) == 1 and int(ps.PaperSize) == 7,
              "orient=%s paper=%s" % (ps.Orientation, ps.PaperSize))
        check("page_setup_switches_com",
              bool(d.PageSetup.DifferentFirstPageHeaderFooter)
              and bool(d.PageSetup.OddAndEvenPagesHeaderFooter),
              "first=%s even=%s" % (d.PageSetup.DifferentFirstPageHeaderFooter,
                                    d.PageSetup.OddAndEvenPagesHeaderFooter))
        close(d)

        # 15e. 分节符 + 两节页边距不同，且改第 2 节不串到第 1 节
        d = page_fresh()
        s0, p0 = int(d.Sections.Count), int(d.Paragraphs.Count)
        r = submit({"op": "insert_section_break"})
        check("page_section_break_ok", r.get("ok") is True,
              json.dumps(r.get("detail"), ensure_ascii=False)[:160])
        check("page_section_count_com", int(d.Sections.Count) == s0 + 1,
              "sections=%s (was %s)" % (d.Sections.Count, s0))
        check("page_section_paragraphs_com", int(d.Paragraphs.Count) == p0 + 1,
              "paragraphs=%s (was %s)" % (d.Paragraphs.Count, p0))
        a = submit({"op": "set_page_setup", "section": 1, "page_setup": {"left_margin": 2}})
        b = submit({"op": "set_page_setup", "section": 2, "page_setup": {"left_margin": 5}})
        m1 = float(d.Sections(1).PageSetup.LeftMargin)
        m2 = float(d.Sections(2).PageSetup.LeftMargin)
        check("page_sections_margins_different_com",
              a.get("ok") is True and b.get("ok") is True
              and abs(m1 - 2 * CM) < 0.2 and abs(m2 - 5 * CM) < 0.2 and abs(m1 - m2) > 1,
              "s1=%.2f s2=%.2f (expect %.2f / %.2f)" % (m1, m2, 2 * CM, 5 * CM))
        check("page_section1_not_changed_by_section2", abs(m1 - 2 * CM) < 0.2,
              "s1=%.2f" % m1)

        # 15f. 第 2 节写页眉必须自动断链：第 1 节一个字都不能变
        story(d, 1).Range.Text = "第 1 节抬头"
        r = submit({"op": "set_header_footer", "section": 2, "text": "第 2 节抬头"})
        check("page_section2_header_ok", r.get("ok") is True,
              "code=%s detail=%s" % (r.get("code"), json.dumps(r.get("detail"), ensure_ascii=False)[:140]))
        check("page_section2_unlinked_com", not bool(story(d, 2).LinkToPrevious),
              "link=%s" % story(d, 2).LinkToPrevious)
        check("page_section1_header_untouched", htext(story(d, 1)) == "第 1 节抬头",
              "COM=%r" % htext(story(d, 1)))
        check("page_section2_header_com", htext(story(d, 2)) == "第 2 节抬头",
              "COM=%r" % htext(story(d, 2)))
        close(d)

        # 15g. 明确要沿用前一节：link_to_previous=true，第 1 节用会被拒
        d = page_fresh()
        submit({"op": "insert_section_break"})
        story(d, 1).Range.Text = "沿用我"
        r = submit({"op": "set_header_footer", "section": 2, "link_to_previous": True})
        check("page_link_to_previous_ok", r.get("ok") is True,
              "code=%s" % r.get("code"))
        check("page_link_to_previous_com",
              bool(story(d, 2).LinkToPrevious) and htext(story(d, 2)) == "沿用我",
              "link=%s COM=%r" % (story(d, 2).LinkToPrevious, htext(story(d, 2))))
        bad = submit({"op": "set_header_footer", "section": 1, "link_to_previous": True})
        check("page_link_on_first_section_rejected", inner_code(bad) == "invalid_args",
              "code=%s" % inner_code(bad))
        close(d)

        # 15h. 插到指定段之前：分节符自己占一段，原第 2 段整体后移
        d = page_fresh()
        r = submit({"op": "insert_section_break", "at": 2, "break_type": "continuous"})
        check("page_break_at_ok", r.get("ok") is True, "code=%s" % r.get("code"))
        check("page_break_at_paragraphs_com",
              int(d.Sections.Count) == 2 and int(d.Paragraphs.Count) == 4
              and text_of(d, 3) == "第二段",
              "sections=%s paragraphs=%s p3=%r" % (d.Sections.Count, d.Paragraphs.Count, text_of(d, 3)))
        check("page_break_at_marker_com", "\x0c" in str(d.Paragraphs(2).Range.Text),
              "p2=%r" % str(d.Paragraphs(2).Range.Text))
        close(d)

        # 15i. 约束：越界 / 未知键 / 非法类型 / 两条结构性 op，且文档一个字没动
        d = page_fresh()
        s0, p0 = int(d.Sections.Count), int(d.Paragraphs.Count)
        margin0 = float(d.Sections(1).PageSetup.LeftMargin)
        cases = [
            ("page_section_out_of_range",
             {"op": "set_page_setup", "section": 9, "page_setup": {"left_margin": 3}}, "invalid_range"),
            ("page_header_section_out_of_range",
             {"op": "set_header_footer", "section": 9, "text": "X"}, "invalid_range"),
            ("page_setup_unknown_key",
             {"op": "set_page_setup", "page_setup": {"colour": "blue"}}, "invalid_args"),
            ("page_setup_bad_orientation",
             {"op": "set_page_setup", "page_setup": {"orientation": "sideways"}}, "invalid_args"),
            ("page_break_bad_type",
             {"op": "insert_section_break", "break_type": "page"}, "invalid_args"),
            ("page_break_at_out_of_range",
             {"op": "insert_section_break", "at": 99}, "invalid_range"),
        ]
        for name, op, expected in cases:
            res = submit(op)
            check(name, inner_code(res) == expected,
                  "code=%s (want %s)" % (inner_code(res), expected))
        two = call("word_apply_ops", {"ops": [
            {"op": "insert_section_break"},
            {"op": "insert_table", "rows": 2, "columns": 2},
        ]})
        check("page_two_structural_rejected", two.get("code") == "invalid_args",
              "code=%s" % two.get("code"))
        check("page_constraints_no_change",
              int(d.Sections.Count) == s0 and int(d.Paragraphs.Count) == p0
              and abs(float(d.Sections(1).PageSetup.LeftMargin) - margin0) < 0.01,
              "sections=%s paragraphs=%s margin=%s" % (d.Sections.Count, d.Paragraphs.Count,
                                                       d.Sections(1).PageSetup.LeftMargin))
        close(d)

        # 15j. 空串清空页眉（已有内容要确认）
        d = page_fresh()
        submit({"op": "set_header_footer", "text": "临时抬头"})
        r = submit({"op": "set_header_footer", "text": ""})
        check("page_header_clear_com",
              r.get("ok") is True and htext(story(d)) == "",
              "COM=%r" % htext(story(d)))
        close(d)

        # ── 16. 批注闭环 / 修订（ADR-041）：全部 COM 独立读回 ──
        # 四轮探测的事实：Comment 没有 Id，只有会重排的 Index；Done 是线程级；
        # 回复进顶层 Comments 集合；带回复的主批注要 DeleteRecursively；
        # TrackRevisions 是文档级持久开关，工具必须 finally 恢复原值；
        # 逐条/按段处理修订会留半截，只认全文 Revisions.AcceptAll/RejectAll 归零。
        def review_fresh(text="第一段\r\r第三段"):
            d = app.Documents.Add()
            d.Content.Text = text
            return d

        def listed():
            return (call("list_comments", {}).get("detail") or {}).get("comments") or []

        # 16a. add_comment：COM 读回正文、journal 记录、list_comments 的新字段
        d = review_fresh()
        r = submit({"op": "add_comment", "paragraph": 1, "text": "这个数字要和附表核对"})
        rd = r.get("detail") or {}
        check("review_add_comment_ok", r.get("ok") is True,
              "code=%s" % r.get("code"))
        check("review_add_comment_com",
              int(d.Comments.Count) == 1
              and "这个数字要和附表核对" in str(d.Comments(1).Range.Text),
              "count=%s text=%r" % (d.Comments.Count, str(d.Comments(1).Range.Text)))
        check("review_add_comment_journal",
              rd.get("undo_records") == 1 and bool(rd.get("journal")),
              "journal=%r undo_records=%r" % (rd.get("journal"), rd.get("undo_records")))
        cs = listed()
        check("review_list_comments_shape",
              len(cs) == 1 and cs[0].get("index") == 1 and cs[0].get("done") is False
              and cs[0].get("is_reply") is False and cs[0].get("reply_to") is None,
              json.dumps(cs, ensure_ascii=False)[:200])
        probe_detail = call("word_probe", {}).get("detail") or {}
        check("review_probe_counts_com",
              probe_detail.get("comment_count") == 1
              and probe_detail.get("revision_count") == 0
              and probe_detail.get("track_revisions") == bool(d.TrackRevisions),
              "probe=%s com=(%s,%s,%s)" % (probe_detail.get("comment_count"),
                                           d.Comments.Count, d.Revisions.Count, d.TrackRevisions))

        # 16b. reply_comment：回复进顶层集合、Ancestor 指回主批注、结构性约束
        r2 = submit({"op": "reply_comment", "comment_index": 1, "text": "已核对，没问题"})
        check("review_reply_ok", r2.get("ok") is True,
              "code=%s detail=%s" % (r2.get("code"), json.dumps(r2.get("detail"), ensure_ascii=False)[:160]))
        check("review_reply_com",
              int(d.Comments.Count) == 2 and "已核对，没问题" in str(d.Comments(2).Range.Text),
              "count=%s text=%r" % (d.Comments.Count, str(d.Comments(2).Range.Text)))
        cs = listed()
        check("review_reply_shape_com",
              len(cs) == 2 and cs[1].get("is_reply") is True and cs[1].get("reply_to") == 1,
              json.dumps(cs, ensure_ascii=False)[:240])
        bad = call("word_apply_ops", {"ops": [
            {"op": "reply_comment", "comment_index": 1, "text": "再来一条"},
            {"op": "resolve_comment", "comment_index": 2},
        ]})
        check("review_reply_structural_guard", bad.get("code") == "invalid_args",
              "code=%s msg=%s" % (bad.get("code"), bad.get("message")))
        check("review_reply_structural_no_change", int(d.Comments.Count) == 2,
              "count=%s" % d.Comments.Count)

        # 16c. resolve_comment：Done 是线程级，改一条整条线程翻；done 省略=已解决
        r3 = submit({"op": "resolve_comment", "comment_index": 1, "done": True})
        check("review_resolve_ok", r3.get("ok") is True, "code=%s" % r3.get("code"))
        check("review_resolve_thread_com",
              bool(d.Comments(1).Done) and bool(d.Comments(2).Done),
              "main=%s reply=%s" % (d.Comments(1).Done, d.Comments(2).Done))
        check("review_resolve_listed_com",
              len(listed()) == 2 and all(c.get("done") is True for c in listed()),
              json.dumps(listed(), ensure_ascii=False)[:200])
        r4 = submit({"op": "resolve_comment", "comment_index": 2, "done": False})
        check("review_reopen_thread_com",
              r4.get("ok") is True and not bool(d.Comments(1).Done) and not bool(d.Comments(2).Done),
              "main=%s reply=%s" % (d.Comments(1).Done, d.Comments(2).Done))
        r5 = submit({"op": "resolve_comment", "comment_index": 1})   # 省略 done 默认 true
        check("review_resolve_default_true_com",
              r5.get("ok") is True and bool(d.Comments(1).Done), "done=%s" % d.Comments(1).Done)

        # 16d. 序号越界：规划阶段拒，且 valid_range 带 COM 读到的真实条数
        bad = submit({"op": "reply_comment", "comment_index": 99, "text": "x"})
        fs = (bad.get("detail") or {}).get("failures") or [{}]
        check("review_index_out_of_range", inner_code(bad) == "invalid_range",
              "code=%s" % inner_code(bad))
        check("review_index_hint_from_com",
              "comment_index" in (fs[0].get("valid_range") or {})
              and "1..2" in (fs[0].get("valid_range") or {}).get("comment_index", ""),
              json.dumps(fs[0].get("valid_range"), ensure_ascii=False)[:160])

        # 16e. 撤销 add_comment：带回复的主批注必须 DeleteRecursively 一次清干净
        undone = call("undo", {"task_id": rd.get("journal"), "confirm": True})
        check("review_undo_comment_ok", undone.get("ok") is True,
              "code=%s detail=%s" % (undone.get("code"),
                                     json.dumps(undone.get("detail"), ensure_ascii=False)[:160]))
        check("review_undo_comment_recursive_com", int(d.Comments.Count) == 0,
              "count=%s" % d.Comments.Count)
        close(d)

        # 16f. track_changes：文档级开关必须恢复；修订数/detail 与 COM 对账
        t = review_fresh()
        t.TrackRevisions = False
        rt = call("word_apply_ops", {
            "ops": [{"op": "set_paragraph_text", "paragraph": 2, "text": "修订落下的"}],
            "track_changes": True,
        })
        td = rt.get("detail") or {}
        check("review_track_ok", rt.get("ok") is True,
              "code=%s" % rt.get("code"))
        check("review_track_detail_com",
              td.get("track_changes") is True and td.get("undo_records") == 0
              and int(td.get("revisions") or 0) == int(t.Revisions.Count) >= 1,
              "detail revisions=%s com=%s undo=%s" % (td.get("revisions"),
                                                      t.Revisions.Count, td.get("undo_records")))
        check("review_track_switch_restored_com", not bool(t.TrackRevisions),
              "TrackRevisions=%s（工具不许把用户文档改成修订模式）" % t.TrackRevisions)
        # 接受修订也不问人（ADR-050）：一次调用就落地，回执说明这批是一个撤销单元
        acc = submit({"op": "accept_changes"})
        ad = acc.get("detail") or {}
        check("review_accept_ok_com",
              acc.get("ok") is True and int(t.Revisions.Count) == 0
              and "修订落下的" in str(t.Paragraphs(2).Range.Text),
              "revisions=%s p2=%r" % (t.Revisions.Count, str(t.Paragraphs(2).Range.Text)))
        check("review_accept_marks_overwrote",
              ad.get("overwrote") == [1] and bool(ad.get("host_undo_id")),
              "overwrote=%r host=%r" % (ad.get("overwrote"), ad.get("host_undo_id")))
        close(t)

        # 16g. reject_changes：拒绝后修订归零、插入的正文消失
        t2 = review_fresh()
        call("word_apply_ops", {
            "ops": [{"op": "set_paragraph_text", "paragraph": 2, "text": "不要这段"}],
            "track_changes": True,
        })
        rej = submit({"op": "reject_changes"})
        check("review_reject_ok_com",
              rej.get("ok") is True and int(t2.Revisions.Count) == 0
              and "不要这段" not in str(t2.Paragraphs(2).Range.Text),
              "revisions=%s p2=%r" % (t2.Revisions.Count, str(t2.Paragraphs(2).Range.Text)))
        close(t2)

        # 16h. 用户本来就开着修订：工具不许替他关掉
        t3 = review_fresh()
        t3.TrackRevisions = True
        r3t = call("word_apply_ops", {
            "ops": [{"op": "set_paragraph_text", "paragraph": 2, "text": "用户也在修订"}],
            "track_changes": True,
        })
        check("review_track_user_on_restored_com",
              r3t.get("ok") is True and bool(t3.TrackRevisions) is True,
              "TrackRevisions=%s restore_to=%s" % (t3.TrackRevisions,
                                                   (r3t.get("detail") or {}).get("track_changes_restore_to")))
        close(t3)

        # 16i. 同一批里既落修订又定去留：Preflight 挡回，文档一个字没动
        t4 = review_fresh()
        bad = call("word_apply_ops", {
            "ops": [{"op": "accept_changes"}], "track_changes": True,
        })
        check("review_track_with_accept_rejected",
              bad.get("code") == "invalid_args" and "track_changes=true" in (bad.get("message") or ""),
              "code=%s msg=%s" % (bad.get("code"), bad.get("message")))
        check("review_track_with_accept_no_change",
              int(t4.Revisions.Count) == 0 and not bool(t4.TrackRevisions),
              "revisions=%s track=%s" % (t4.Revisions.Count, t4.TrackRevisions))
        close(t4)

        # ── 17. 宿主级撤销单元：一次 Ctrl+Z（等价 doc.Undo()）整批退回（ADR-042 / r2 P1-附）──
        # 判据一律 COM 独立读回：工具自称成功不算，且必须**一次** Undo 全退。
        undo_docs: list = []

        def u_fresh(text="第一段\r第二段\r第三段"):
            d = app.Documents.Add()
            d.Content.Text = text
            undo_docs.append(d)
            return d

        def u_snap(d):
            items = []
            for i in range(1, d.Paragraphs.Count + 1):
                rng = d.Paragraphs(i).Range
                items.append((text_of(d, i), str(rng.Font.Bold)))
            return (tuple(items), int(d.Tables.Count), int(d.Revisions.Count))

        # 17a. 一次任务 = 改正文 + 改格式 + 插段；一次 Undo 全退
        u1 = u_fresh()
        u1_before = u_snap(u1)
        u1_task = call("word_apply_ops", {
            "ops": [
                {"op": "set_paragraph_text", "paragraph": 1, "text": "改过的第一段"},
                {"op": "set_font", "paragraph": 2, "font": {"bold": True}},
                {"op": "insert_paragraph", "at": 2, "position": "before", "text": "新插入的一段"},
            ],
        })
        u1d = u1_task.get("detail") or {}
        check("undo_unit_task_ok", u1_task.get("ok") is True,
              "code=%s detail=%s" % (u1_task.get("code"),
                                     json.dumps(u1d, ensure_ascii=False)[:160]))
        check("undo_unit_detail_present",
              isinstance(u1d.get("undo_unit"), str) and bool(u1d.get("undo_unit")),
              "detail.undo_unit=%r" % u1d.get("undo_unit"))
        check("undo_unit_task_applied_com",
              text_of(u1, 1) == "改过的第一段" and text_of(u1, 2) == "新插入的一段"
              and int(u1.Paragraphs(3).Range.Font.Bold) != 0
              and u1.Paragraphs.Count == 4,
              "p1=%r p2=%r p3bold=%s count=%s" % (text_of(u1, 1), text_of(u1, 2),
                                                  u1.Paragraphs(3).Range.Font.Bold,
                                                  u1.Paragraphs.Count))
        try:
            recording = bool(app.UndoRecord.IsRecordingCustomRecord)
        except Exception as exc:
            recording = "ERR:%s" % exc
        check("undo_unit_level_zero_after_call", recording is False,
              "IsRecording=%r（finally 没 End 会把用户后续编辑全吞进一个不结束的单元）" % recording)
        try:
            u1.Undo()
        except Exception as exc:
            check("undo_unit_one_undo_raised", False, str(exc))
        check("undo_unit_one_undo_full_rollback", u_snap(u1) == u1_before,
              "after=%r before=%r" % (u_snap(u1), u1_before))

        # 17b. 单元边界：End 之后用户的手工改动不进单元
        u2 = u_fresh()
        u2_before = u_snap(u2)
        call("word_apply_ops", {
            "ops": [
                {"op": "set_paragraph_text", "paragraph": 1, "text": "任务改的第一段"},
                {"op": "set_font", "paragraph": 2, "font": {"bold": True}},
            ],
        })
        u2.Paragraphs(2).Range.Text = "用户后改的第二段\r"
        u2.Undo()
        check("undo_unit_boundary_first_undo_only_user",
              text_of(u2, 1) == "任务改的第一段" and text_of(u2, 2) == "第二段",
              "p1=%r p2=%r" % (text_of(u2, 1), text_of(u2, 2)))
        u2.Undo()
        check("undo_unit_boundary_second_undo_task", u_snap(u2) == u2_before,
              "after=%r" % (u_snap(u2),))

        # 17c. 结构性插表：journal 撤不了，宿主撤销单元能一次退
        u3 = u_fresh()
        u3_before = u_snap(u3)
        u3_task = call("word_apply_ops", {
            "ops": [{"op": "insert_table", "rows": 2, "columns": 2,
                     "values": [["A", "B"], ["C", "D"]]}],
        })
        check("undo_unit_table_applied_com",
              u3_task.get("ok") is True and int(u3.Tables.Count) == 1,
              "tables=%s code=%s" % (u3.Tables.Count, u3_task.get("code")))
        u3.Undo()
        check("undo_unit_table_one_undo_full_rollback", u_snap(u3) == u3_before,
              "after=%r" % (u_snap(u3),))

        # 17d. track 批次也打包：一次 Undo 把修订整体退干净，开关仍恢复原值
        u4 = u_fresh("原值一\r\r原值三")
        u4_before = u_snap(u4)
        u4_task = call("word_apply_ops", {
            "track_changes": True,
            "ops": [
                {"op": "set_paragraph_text", "paragraph": 2, "text": "修订落下的"},
                {"op": "set_font", "paragraph": 3, "font": {"bold": True}},
            ],
        })
        u4d = u4_task.get("detail") or {}
        check("undo_unit_track_detail",
              u4_task.get("ok") is True and bool(u4d.get("undo_unit"))
              and int(u4.Revisions.Count) >= 1,
              "undo_unit=%r revisions=%s" % (u4d.get("undo_unit"), u4.Revisions.Count))
        u4.Undo()
        check("undo_unit_track_one_undo_com",
              int(u4.Revisions.Count) == 0 and u_snap(u4) == u4_before
              and not bool(u4.TrackRevisions),
              "revisions=%s snap=%r track=%s" % (u4.Revisions.Count, u_snap(u4),
                                                 u4.TrackRevisions))

        # 17e. 预演 / 被拒的批不产生撤销单元（提前 return，没进执行阶段）
        u5 = u_fresh()
        u5_dry = call("word_apply_ops", {
            "dry_run": True,
            "ops": [{"op": "set_paragraph_text", "paragraph": 3, "text": "预演"}],
        })
        check("undo_unit_dry_run_absent",
              "undo_unit" not in (u5_dry.get("detail") or {}),
              "detail=%s" % json.dumps(u5_dry.get("detail"), ensure_ascii=False)[:160])
        u5_bad = call("word_apply_ops", {
            "ops": [{"op": "set_paragraph_text", "paragraph": 9999, "text": "越界"}],
        })
        check("undo_unit_need_fix_absent",
              "undo_unit" not in (u5_bad.get("detail") or {}),
              "detail=%s" % json.dumps(u5_bad.get("detail"), ensure_ascii=False)[:160])
        u5_nc = call("word_apply_ops", {
            "ops": [{"op": "set_paragraph_text", "paragraph": 1, "text": "要确认"}],
        })
        # ADR-049：覆盖类不再拦，这条批会真执行 —— 于是"落了盘就有撤销单元"这条判据
        # 换个方向验证（原来这里断言"被 need_confirm 挡住所以没有 undo_unit"，
        # 拆掉闸门之后那个断言只会一直红，且它钉的是已经不存在的行为）。
        check("undo_unit_overwrite_executes",
              u5_nc.get("ok") is True and "undo_unit" in (u5_nc.get("detail") or {}),
              "detail=%s" % json.dumps(u5_nc.get("detail"), ensure_ascii=False)[:160])
        check("undo_unit_overwrite_com_readback", text_of(u5, 1) == "要确认",
              "p1=%r" % text_of(u5, 1))

        # ── 18. 文末已有表时再插表：新表必须独立（ADR-044 / ADR-039 遗留）──
        # 旧实现无条件用 Content.End-1，Word 会把新表并进上一张表内部（2x2 → 5x3 怪表）。
        # 判据全部 COM 独立读回；表数、行列数、逐格文字、表间分隔段落、一次 Undo 都要对账。
        anchor_docs: list = []

        def a_fresh(text="第一段\r第二段"):
            d = app.Documents.Add()
            d.Content.Text = text
            anchor_docs.append(d)
            return d

        def t_shape(d, i):
            t = d.Tables(i)
            return (int(t.Rows.Count), int(t.Columns.Count), int(t.Range.Cells.Count))

        def t_cell(d, i, r, c):
            return str(d.Tables(i).Cell(r, c).Range.Text).rstrip("\r\a ")

        def t_gaps(d):
            """相邻两张表之间：字符距离 + 表外的空段落数（分隔段落）。"""
            out = []
            for i in range(1, int(d.Tables.Count)):
                a = int(d.Tables(i).Range.End)
                b = int(d.Tables(i + 1).Range.Start)
                seps = 0
                for j in range(1, int(d.Paragraphs.Count) + 1):
                    rng = d.Paragraphs(j).Range
                    if (int(rng.Start) >= a and int(rng.End) <= b
                            and int(rng.Information(12)) == 0
                            and str(rng.Text).strip("\r\a ") == ""):
                        seps += 1
                out.append((b - a, seps))
            return out

        def submit_table(d, rows, cols, values=None):
            op = {"op": "insert_table", "rows": rows, "columns": cols}
            if values is not None:
                op["values"] = values
            return call("word_apply_ops", {"ops": [op]})

        # 18a. 文末已有表 → 再插一张 3x3：两张独立、表 1 一个格子没动
        a1 = a_fresh()
        first = submit_table(a1, 2, 2, [["A", "B"], ["C", "D"]])
        check("table_anchor_first_ok", first.get("ok") is True and int(a1.Tables.Count) == 1,
              "ok=%s tables=%s" % (first.get("ok"), a1.Tables.Count))
        a1_before_undo = (t_shape(a1, 1), [t_cell(a1, 1, r, c)
                                           for r in (1, 2) for c in (1, 2)])
        second = submit_table(a1, 3, 3, [["E", "F", "G"], ["H", "I", "J"], ["K", "L", "M"]])
        check("table_anchor_second_ok", second.get("ok") is True,
              "code=%s detail=%s" % (second.get("code"),
                                     json.dumps(second.get("detail"), ensure_ascii=False)[:140]))
        check("table_anchor_two_tables", int(a1.Tables.Count) == 2,
              "tables=%s（旧 bug 会仍为 1 且形状撑成怪表）" % a1.Tables.Count)
        check("table_anchor_first_intact",
              int(a1.Tables.Count) >= 1 and t_shape(a1, 1) == (2, 2, 4)
              and [t_cell(a1, 1, r, c) for r in (1, 2) for c in (1, 2)] == a1_before_undo[1],
              "shape=%r cells=%r" % (t_shape(a1, 1) if a1.Tables.Count >= 1 else None,
                                     [t_cell(a1, 1, r, c) for r in (1, 2) for c in (1, 2)]
                                     if a1.Tables.Count >= 1 else None))
        check("table_anchor_second_shape",
              int(a1.Tables.Count) == 2 and t_shape(a1, 2) == (3, 3, 9),
              "shape=%r" % (t_shape(a1, 2) if a1.Tables.Count == 2 else None,))
        check("table_anchor_second_values",
              int(a1.Tables.Count) == 2
              and t_cell(a1, 2, 1, 1) == "E" and t_cell(a1, 2, 3, 3) == "M",
              "(1,1)=%r (3,3)=%r" % (
                  t_cell(a1, 2, 1, 1) if a1.Tables.Count == 2 else None,
                  t_cell(a1, 2, 3, 3) if a1.Tables.Count == 2 else None))
        a1_gaps = t_gaps(a1)
        check("table_anchor_separator",
              len(a1_gaps) == 1 and a1_gaps[0][0] >= 1 and a1_gaps[0][1] == 1,
              "gaps=%r（两张表之间必须有一个表外空段落）" % (a1_gaps,))
        a1.Undo()
        check("table_anchor_one_undo",
              int(a1.Tables.Count) == 1
              and t_shape(a1, 1) == (2, 2, 4)
              and [t_cell(a1, 1, r, c) for r in (1, 2) for c in (1, 2)] == a1_before_undo[1],
              "tables=%s shape=%r" % (a1.Tables.Count,
                                      t_shape(a1, 1) if a1.Tables.Count >= 1 else None))

        # 18b. 连续插 3 张表：每次都紧贴文末，三张各自独立且 values 不串
        a2 = a_fresh("开头一段")
        for n in (1, 2, 3):
            submit_table(a2, 2, 2, [["T%dA" % n, "T%dB" % n],
                                    ["T%dC" % n, "T%dD" % n]])
        check("table_anchor_three_tables", int(a2.Tables.Count) == 3,
              "tables=%s" % a2.Tables.Count)
        check("table_anchor_three_shapes",
              int(a2.Tables.Count) == 3
              and all(t_shape(a2, i) == (2, 2, 4) for i in (1, 2, 3)),
              "shapes=%r" % ([t_shape(a2, i) for i in range(1, int(a2.Tables.Count) + 1)],))
        expected_cells = [["T%dA" % n, "T%dB" % n, "T%dC" % n, "T%dD" % n]
                          for n in (1, 2, 3)]
        actual_cells = [[t_cell(a2, i, r, c) for r in (1, 2) for c in (1, 2)]
                        for i in range(1, int(a2.Tables.Count) + 1)]
        check("table_anchor_three_values", actual_cells == expected_cells,
              "actual=%r" % (actual_cells,))
        a2_gaps = t_gaps(a2)
        check("table_anchor_two_separators",
              len(a2_gaps) == 2 and all(g[0] >= 1 and g[1] == 1 for g in a2_gaps),
              "gaps=%r" % (a2_gaps,))

        # 18c. 表格后本来有正文段落：旧写法安全，不该无谓追加空段。
        #      表1↔表2 之间是那段正文（0 个空段落），表2↔表3 紧贴文末（补 1 个空段落）。
        a3 = a_fresh("第一段")
        submit_table(a3, 2, 2)
        a3.Content.InsertAfter("表格后的文字段落")
        submit_table(a3, 2, 2)
        submit_table(a3, 2, 2)
        a3_texts = [text_of(a3, i) for i in range(1, int(a3.Paragraphs.Count) + 1)]
        check("table_anchor_tail_text_kept", "表格后的文字段落" in a3_texts,
              "found=%s" % ("表格后的文字段落" in a3_texts,))
        check("table_anchor_tail_three_tables",
              int(a3.Tables.Count) == 3
              and all(t_shape(a3, i) == (2, 2, 4) for i in (1, 2, 3)),
              "tables=%s shapes=%r" % (
                  a3.Tables.Count,
                  [t_shape(a3, i) for i in range(1, int(a3.Tables.Count) + 1)]))
        a3_gaps = t_gaps(a3)
        check("table_anchor_tail_no_extra_para",
              len(a3_gaps) == 2 and a3_gaps[0][1] == 0 and a3_gaps[1][1] == 1,
              "gaps=%r（第一处应是正文段、不该多补空段；第二处应补分隔段落）" % (a3_gaps,))

        # ── 19. read_document 按类别读（ADR-046 / r2 §3 P1 第 7 项）──
        # 判据一律 COM 独立读回对账；特别钉住三条探针查出的坑：
        #   ① fields 必须跨 story（doc.Fields 只有主文档，页眉/页脚域不在里头）；
        #   ② styles 只回「文档实际用到」的，不是 373 个内置样式；
        #   ③ 不传 section 时默认回包一个字段都不多。
        sec_doc = app.Documents.Add()
        sec_doc.Content.Text = "第一段：标题\r第二段：正文内容\r第三段：结尾"
        sec_doc.Paragraphs(1).Style = sec_doc.Styles(-2)   # 内置索引，中文宿主里没有 "Heading 1"
        sec_doc.Paragraphs(2).Style = sec_doc.Styles(-1)
        sec_doc.Paragraphs(3).Style = sec_doc.Styles(-3)

        # 脚注 / 尾注 / 修订 / 正文域都放在插分节符**之前**：
        # 分节符落在末段，Fields.Add 会替换带分节符的段落把节数吃回 1（探针真撞过）。
        # 正文域放最后，免得它替换掉第 3 段后脚注/尾注的锚点越界。
        sec_doc.Footnotes.Add(sec_doc.Paragraphs(2).Range, "", "脚注内容 A")
        sec_doc.Endnotes.Add(sec_doc.Paragraphs(3).Range, "", "尾注内容 B")
        sec_doc.TrackRevisions = True
        sec_doc.Paragraphs(2).Range.InsertAfter("（修订插入）")
        sec_doc.TrackRevisions = False
        sec_doc.Fields.Add(sec_doc.Paragraphs(1).Range, 31)   # DATE，主文档 story
        sec_doc.BuiltInDocumentProperties("Title").Value = "分类读验收"
        sec_doc.BuiltInDocumentProperties("Author").Value = "验收作者"
        sec_doc.CustomDocumentProperties.Add("ProbeKey", False, 4, "自定义值 A")
        sec_doc.CustomDocumentProperties.Add("ProbeKey2", False, 4, "自定义值 B")

        end = int(sec_doc.Content.End)
        sec_doc.Range(end - 1, end - 1).InsertBreak(2)      # wdSectionBreakNextPage
        sec_doc.Sections(2).PageSetup.LeftMargin = 90
        hf2 = sec_doc.Sections(2).Headers(1)
        hf2.LinkToPrevious = False
        hf2.Range.Text = "第二节页眉"
        ff2 = sec_doc.Sections(2).Footers(1)
        ff2.LinkToPrevious = False
        ff2.Range.Text = "第二节页脚"
        hf2.Range.Fields.Add(hf2.Range, 33)                  # PAGE，落在页眉 story
        ff2.Range.Fields.Add(ff2.Range, 26)                  # NUMPAGES，落在页脚 story

        check("read_sections_fixture_two_sections", int(sec_doc.Sections.Count) == 2,
              "sections=%s（夹具被吃掉了就先修夹具，别放宽判据）" % sec_doc.Sections.Count)

        def sec_detail(section, **extra):
            args = {"section": section}
            args.update(extra)
            return call("read_document", args)

        # 19a. 不取时体积不涨：默认回包与「只给 max_chars 不给 section」逐字节相同
        plain = call("read_document", {})
        with_budget_only = call("read_document", {"max_chars": 500})
        check("read_sections_default_ok", plain.get("ok") is True, str(plain.get("code")))
        check("read_sections_no_growth",
              plain.get("detail") == with_budget_only.get("detail"),
              "带 max_chars 不给 section 时回包变了")
        # 改动前默认回包的字段快照（ADR-046 之前 ReadDocument 的 detail 全集）。
        # 精确比集合，比"不许出现某几个新字段"更硬：多一个少一个都红。
        summary_keys = {
            "paragraphs_total", "offset", "returned", "truncated", "next_offset",
            "words", "characters", "pages", "name", "path", "compatibility_mode",
            "selection", "blocks", "tables", "headers",
        }
        plain_keys = set((plain.get("detail") or {}).keys())
        check("read_sections_default_no_new_fields",
              plain_keys == summary_keys,
              "keys=%r" % sorted(plain_keys))
        check("read_sections_default_still_summary",
              {"paragraphs_total", "blocks", "tables", "headers"} <= plain_keys
              and plain["detail"]["paragraphs_total"] == int(sec_doc.Paragraphs.Count),
              "keys=%r" % sorted(plain_keys))

        # 19b. 一次只取一类：分类回包不许夹带默认概要
        fields = sec_detail("fields")
        fd = fields.get("detail") or {}
        check("read_sections_fields_ok", fields.get("ok") is True, str(fields.get("code")))
        check("read_sections_only_one_class",
              fd.get("section") == "fields"
              and not ({"paragraphs_total", "blocks", "tables", "headers", "selection"} & set(fd.keys())),
              "detail keys=%r" % sorted(fd.keys()))

        # COM 独立读回：doc.Fields 只有 1 个，工具必须把页眉/页脚 story 的域也读到。
        # StoryRanges 是按 WdStoryType 稀疏索引的集合，1..Count 连续取会抛异常；
        # 这里用 pywin32 的 IEnumVARIANT 枚举（与实现的常量键遍历是两条独立路子）。
        com_field_codes = []
        for story in sec_doc.StoryRanges:
            hops = 0
            while story is not None and hops < 10:
                for fi in range(1, int(story.Fields.Count) + 1):
                    com_field_codes.append(str(story.Fields(fi).Code.Text).strip())
                story = story.NextStoryRange
                hops += 1
        tool_field_codes = [it["code"].strip() for it in fd.get("items", [])]
        check("read_sections_fields_cross_story",
              int(sec_doc.Fields.Count) == 1 and fd.get("total") == len(com_field_codes) == 3
              and len(tool_field_codes) == 3,
              "doc.Fields=%s tool.total=%s com_across_stories=%d tool=%r" % (
                  sec_doc.Fields.Count, fd.get("total"), len(com_field_codes), tool_field_codes))
        check("read_sections_fields_codes_match",
              sorted(com_field_codes) == sorted(tool_field_codes),
              "com=%r tool=%r" % (com_field_codes, tool_field_codes))

        # 19b-2. ADR-047 AA 收口：页码类域的 result 依赖宿主分页，不能当真。
        # 期望值在这里独立写死（33=PAGE / 26=NUMPAGES / 31=DATE，键名 result_unreliable），
        # 故意不引用 C# 里的常量——验收绝不自证。COM 独立读回每个域的 Type 与回包对账。
        # 判据不依赖 result 当前是 0 还是 1：标记是无条件给的，按值判会时灵时不灵。
        com_field_types = []
        for story in sec_doc.StoryRanges:
            hops = 0
            while story is not None and hops < 10:
                for fi in range(1, int(story.Fields.Count) + 1):
                    com_field_types.append(int(story.Fields(fi).Type))
                story = story.NextStoryRange
                hops += 1
        tool_items = fd.get("items", [])
        flagged = [it for it in tool_items if it.get("result_unreliable") is True]
        check("read_sections_fields_page_types_flagged",
              sorted(com_field_types) == sorted(it["type"] for it in tool_items)
              and sorted(com_field_types) == [26, 31, 33]
              and len(flagged) == 2
              and sorted(it["type"] for it in flagged) == [26, 33]
              and all(isinstance(it.get("result"), str) for it in tool_items)
              and any(it["type"] == 31 and not it.get("result_unreliable") for it in tool_items),
              "com=%r tool=%r flagged=%r" % (com_field_types, tool_items, flagged))

        # 19c. revisions / notes：逐条 COM 对账
        rev = sec_detail("revisions").get("detail") or {}
        com_rev_text = str(sec_doc.Revisions(1).Range.Text).strip("\r\a ")
        check("read_sections_revisions_match",
              rev.get("total") == int(sec_doc.Revisions.Count)
              and len(rev.get("items", [])) == 1
              and rev["items"][0]["text"] == com_rev_text,
              "tool=%r com=%r" % (rev.get("items"), com_rev_text))

        notes = sec_detail("notes").get("detail") or {}
        note_texts = {it["kind"]: it["text"] for it in notes.get("items", [])}
        com_foot = str(sec_doc.Footnotes(1).Range.Text).strip("\r\a ")
        com_end = str(sec_doc.Endnotes(1).Range.Text).strip("\r\a ")
        check("read_sections_notes_match",
              notes.get("total") == int(sec_doc.Footnotes.Count) + int(sec_doc.Endnotes.Count) == 2
              and note_texts.get("footnote") == com_foot
              and note_texts.get("endnote") == com_end,
              "tool=%r com=(%r,%r)" % (note_texts, com_foot, com_end))

        # 19d. properties：内置白名单 + 自定义属性，逐值 COM 对账
        props = sec_detail("properties").get("detail") or {}
        prop_map = {it["name"]: (it["value"], it["builtin"]) for it in props.get("items", [])}
        check("read_sections_properties_match",
              prop_map.get("Title") == (str(sec_doc.BuiltInDocumentProperties("Title").Value), True)
              and prop_map.get("Author") == (str(sec_doc.BuiltInDocumentProperties("Author").Value), True)
              and prop_map.get("ProbeKey") == (str(sec_doc.CustomDocumentProperties("ProbeKey").Value), False)
              and prop_map.get("ProbeKey2") == (str(sec_doc.CustomDocumentProperties("ProbeKey2").Value), False)
              and props.get("total") == len(props.get("items", [])),
              "tool=%r" % (prop_map,))

        # 19e. styles：只回文档实际用到的样式，不能是 373 个内置样式全量
        styles = sec_detail("styles").get("detail") or {}
        com_style_names = []
        for pi in range(1, int(sec_doc.Paragraphs.Count) + 1):
            name = str(sec_doc.Paragraphs(pi).Style.NameLocal)
            if name not in com_style_names:
                com_style_names.append(name)
        tool_style_names = [it["name"] for it in styles.get("items", [])]
        check("read_sections_styles_only_used",
              int(sec_doc.Styles.Count) > 100 and styles.get("total") == len(com_style_names)
              and sorted(tool_style_names) == sorted(com_style_names),
              "builtin_total=%s tool.total=%s com_used=%r tool=%r" % (
                  sec_doc.Styles.Count, styles.get("total"), com_style_names, tool_style_names))
        # 逐个按名字向 COM 独立对账字号，不假设样式名顺序（正文域替换过第 1 段）
        com_styles = {}
        for pi in range(1, int(sec_doc.Paragraphs.Count) + 1):
            st = sec_doc.Paragraphs(pi).Style
            com_styles[str(st.NameLocal)] = (float(st.Font.Size), str(st.Font.Name))
        check("read_sections_styles_shape_match",
              all((it["size"], it["font"]) == com_styles.get(it["name"])
                  and it["builtin"] is True
                  for it in styles.get("items", [])),
              "tool=%r com=%r" % (styles.get("items"), com_styles))

        # 19f. sections：节数 / 边距 / 页眉页脚 COM 对账
        secs = sec_detail("sections").get("detail") or {}
        sec_items = secs.get("items", [])
        check("read_sections_sections_match",
              secs.get("total") == int(sec_doc.Sections.Count)
              and len(sec_items) == int(sec_doc.Sections.Count)
              and all(abs(it["left_margin"] - round(float(sec_doc.Sections(i + 1).PageSetup.LeftMargin), 2)) < 0.02
                      for i, it in enumerate(sec_items)),
              "tool=%r" % (sec_items,))
        check("read_sections_sections_header_footer",
              all(it["header"].strip() == str(sec_doc.Sections(i + 1).Headers(1).Range.Text).strip("\r\a ")
                  and it["footer"].strip() == str(sec_doc.Sections(i + 1).Footers(1).Range.Text).strip("\r\a ")
                  for i, it in enumerate(sec_items)),
              "tool=%r" % ([(it.get("header"), it.get("footer")) for it in sec_items],))

        # 19g. 预算：小预算截断、chars 不破、next_offset 能翻页且两页合起来是全集
        small = sec_detail("properties", max_chars=260).get("detail") or {}
        check("read_sections_budget_clipped",
              small.get("truncated") is True and isinstance(small.get("next_offset"), int)
              and small["chars"] <= 260 and 0 < len(small.get("items", [])) < small["total"],
              "chars=%s total=%s returned=%s next=%s" % (
                  small.get("chars"), small.get("total"), small.get("returned"), small.get("next_offset")))
        page2 = sec_detail("properties", max_chars=20_000, offset=small["next_offset"]).get("detail") or {}
        p1_names = [it["name"] for it in small.get("items", [])]
        p2_names = [it["name"] for it in page2.get("items", [])]
        check("read_sections_budget_paging",
              not page2.get("truncated")
              and not (set(p1_names) & set(p2_names))
              and set(p1_names) | set(p2_names) == {it["name"] for it in props.get("items", [])},
              "p1=%r p2=%r" % (p1_names, p2_names))
        check("read_sections_budget_independent",
              sum(len(json.dumps(it, ensure_ascii=True, separators=(",", ":")))
                  for it in small.get("items", [])) <= 260,
              "按 C# ToJsonString 同款规则独立重算，不许只信工具自报的 chars")

        # 19h. 非法类别被挡，且错误信息带真源值域（不在这里手写第二份清单）
        bogus = sec_detail("comments")
        check("read_sections_invalid_rejected",
              bogus.get("ok") is False and bogus.get("code") == "invalid_args"
              and "section 只能是" in str(bogus.get("message", ""))
              and "comments" in str(bogus.get("message", "")),
              str(bogus.get("message", ""))[:160])
        check("read_sections_invalid_max_chars",
              sec_detail("notes", max_chars=0).get("code") == "invalid_args",
              "max_chars=0 必须被挡")

        anchor_docs.append(sec_doc)

        # ── 20. 三类销毁的宿主撤销：一次 Ctrl+Z 到底退不退得回来（ADR-049 待验收项）──
        # 这一节只**量事实**：过了才谈把这些 op 从「需确认」挪进「覆盖」。
        # 判据一律 COM 独立读回；工具自称成功不算，且必须**一次** Undo 全退。
        d20: list = []

        def x_fresh(text="要删的一段\r保留一\r保留二"):
            d = app.Documents.Add()
            d.Content.Text = text
            d20.append(d)
            return d

        def x_cell(d, i, r, c):
            return str(d.Tables(i).Cell(r, c).Range.Text).rstrip("\r\a ")

        def x_snap(d):
            return (u_snap(d), tuple(x_cell(d, 1, r, c)
                                     for r in range(1, int(d.Tables(1).Rows.Count) + 1)
                                     for c in range(1, int(d.Tables(1).Columns.Count) + 1))
                    if int(d.Tables.Count) >= 1 else ())

        def host_id_of(r):
            return (r.get("detail") or {}).get("host_undo_id")

        # 20a. 删段：不问人直接删；拿回执的 host_undo_id 调 undo，一步退回原样
        x1 = x_fresh()
        x1_before = x_snap(x1)
        d1 = call("word_apply_ops", {"ops": [{"op": "delete_paragraphs", "from": 1, "to": 1}]})
        check("destroy_paragraph_no_confirm",
              d1.get("ok") is True and int(x1.Paragraphs.Count) == 2
              and text_of(x1, 1) == "保留一",
              "code=%s count=%s p1=%r" % (d1.get("code"), x1.Paragraphs.Count, text_of(x1, 1)))
        check("destroy_paragraph_marks_overwrote",
              (d1.get("detail") or {}).get("overwrote") == [1]
              and bool((d1.get("detail") or {}).get("undo_unit")),
              "detail=%s" % json.dumps(d1.get("detail"), ensure_ascii=False)[:180])
        u1 = call("undo", {"task_id": host_id_of(d1), "confirm": True})
        check("destroy_paragraph_host_undo",
              u1.get("ok") is True and x_snap(x1) == x1_before,
              "undo=%s after=%r before=%r" % (u1.get("code"), x_snap(x1), x1_before))
        again = call("undo", {"task_id": host_id_of(d1), "confirm": True})
        check("destroy_paragraph_host_undo_once",
              again.get("ok") is False and "只能退最近一批" in str(again.get("message")),
              "同一条批号退两遍必须被拒（否则会连带退掉更早的一步）：%s" % (again.get("message"),))

        # 20b. 删表行（有内容）
        x2 = x_fresh("表前一段")
        call("word_apply_ops", {"ops": [{"op": "insert_table", "rows": 3, "columns": 2,
                                         "values": [["r1c1", "r1c2"], ["r2c1", "r2c2"],
                                                    ["r3c1", "r3c2"]]}]})
        x2_before = x_snap(x2)
        d2 = call("word_apply_ops", {"ops": [{"op": "delete_table_row", "table": 1, "row": 2}]})
        check("destroy_table_row_no_confirm",
              d2.get("ok") is True and int(x2.Tables(1).Rows.Count) == 2
              and x_cell(x2, 1, 2, 1) == "r3c1",
              "code=%s rows=%s r2c1=%r" % (d2.get("code"), x2.Tables(1).Rows.Count,
                                           x_cell(x2, 1, 2, 1)))
        u2 = call("undo", {"task_id": host_id_of(d2), "confirm": True})
        check("destroy_table_row_host_undo",
              u2.get("ok") is True and x_snap(x2) == x2_before,
              "undo=%s after=%r before=%r" % (u2.get("code"), x_snap(x2), x2_before))

        # 20c. 删表列（有内容）
        x3 = x_fresh("表前一段")
        call("word_apply_ops", {"ops": [{"op": "insert_table", "rows": 2, "columns": 3,
                                         "values": [["r1c1", "r1c2", "r1c3"],
                                                    ["r2c1", "r2c2", "r2c3"]]}]})
        x3_before = x_snap(x3)
        d3 = call("word_apply_ops", {"ops": [{"op": "delete_table_column", "table": 1, "column": 2}]})
        check("destroy_table_column_no_confirm",
              d3.get("ok") is True and int(x3.Tables(1).Columns.Count) == 2
              and x_cell(x3, 1, 1, 2) == "r1c3",
              "code=%s cols=%s r1c2=%r" % (d3.get("code"), x3.Tables(1).Columns.Count,
                                           x_cell(x3, 1, 1, 2)))
        u3 = call("undo", {"task_id": host_id_of(d3), "confirm": True})
        check("destroy_table_column_host_undo",
              u3.get("ok") is True and x_snap(x3) == x3_before,
              "undo=%s after=%r before=%r" % (u3.get("code"), x_snap(x3), x3_before))

        # 20d. accept_changes：接受后拿批号退，修订必须回来
        x4 = x_fresh("原一\r原二")
        x4.TrackRevisions = True
        x4.Paragraphs(2).Range.InsertAfter("（插进来的）")
        x4.TrackRevisions = False
        x4_before = x_snap(x4)
        check("destroy_accept_fixture", int(x4.Revisions.Count) >= 1,
              "revisions=%s（夹具没造出修订就先修夹具）" % x4.Revisions.Count)
        d4 = call("word_apply_ops", {"ops": [{"op": "accept_changes"}]})
        check("destroy_accept_no_confirm",
              d4.get("ok") is True and int(x4.Revisions.Count) == 0,
              "code=%s revisions=%s" % (d4.get("code"), x4.Revisions.Count))
        u4 = call("undo", {"task_id": host_id_of(d4), "confirm": True})
        check("destroy_accept_host_undo",
              u4.get("ok") is True and x_snap(x4) == x4_before,
              "undo=%s after=%r before=%r" % (u4.get("code"), x_snap(x4), x4_before))

        # 20e. reject_changes：同上，拒绝后把修订放回来
        x5 = x_fresh("原一\r原二")
        x5.TrackRevisions = True
        x5.Paragraphs(2).Range.InsertAfter("（不要的）")
        x5.TrackRevisions = False
        x5_before = x_snap(x5)
        d5 = call("word_apply_ops", {"ops": [{"op": "reject_changes"}]})
        check("destroy_reject_no_confirm",
              d5.get("ok") is True and int(x5.Revisions.Count) == 0
              and "不要的" not in text_of(x5, 2),
              "code=%s revisions=%s p2=%r" % (d5.get("code"), x5.Revisions.Count, text_of(x5, 2)))
        u5 = call("undo", {"task_id": host_id_of(d5), "confirm": True})
        check("destroy_reject_host_undo",
              u5.get("ok") is True and x_snap(x5) == x5_before,
              "undo=%s after=%r before=%r" % (u5.get("code"), x_snap(x5), x5_before))

        # 20f. 一批里既有覆盖又有结构：一个批号、一次 Undo 整批退回
        x6 = x_fresh("一\r二\r三")
        x6_before = x_snap(x6)
        d6 = call("word_apply_ops", {"ops": [
            {"op": "set_paragraph_text", "paragraph": 1, "text": "改了一"},
            {"op": "delete_paragraphs", "from": 3, "to": 3},
        ]})
        check("destroy_mixed_batch_applied",
              d6.get("ok") is True and int(x6.Paragraphs.Count) == 2 and text_of(x6, 1) == "改了一",
              "code=%s count=%s p1=%r" % (d6.get("code"), x6.Paragraphs.Count, text_of(x6, 1)))
        u6 = call("undo", {"task_id": host_id_of(d6), "confirm": True})
        check("destroy_mixed_batch_host_undo",
              u6.get("ok") is True and x_snap(x6) == x6_before,
              "undo=%s after=%r before=%r" % (u6.get("code"), x_snap(x6), x6_before))

        # 20g. 护栏：写完之后用户又在文档里动过手 → 拒绝自动退（免得退掉用户自己的编辑）
        x7 = x_fresh("甲\r乙")
        d7 = call("word_apply_ops", {"ops": [{"op": "set_paragraph_text", "paragraph": 1,
                                              "text": "工具改的"}]})
        x7.Paragraphs(2).Range.Text = "用户自己改的\r"
        u7 = call("undo", {"task_id": host_id_of(d7), "confirm": True})
        check("destroy_host_undo_refuses_after_user_edit",
              u7.get("ok") is False and "又被编辑过" in str(u7.get("message")),
              "message=%s" % str(u7.get("message"))[:120])
        check("destroy_host_undo_refused_left_doc_alone",
              text_of(x7, 1) == "工具改的" and text_of(x7, 2) == "用户自己改的",
              "p1=%r p2=%r（拒绝之后一个字都不许动）" % (text_of(x7, 1), text_of(x7, 2)))

        # 20i. 同长度替换：字数 / 段数都不变，只有全文哈希变了。
        # ADR-054 收尾把 UndoHost 的判据统一到 DocumentDigest（与 HostRollback 同一份）；
        # 旧的「只比字数 + 段数」在这里会放行，等于替用户退掉他自己的编辑。
        x9 = x_fresh("甲\r乙")
        d9 = call("word_apply_ops", {"ops": [{"op": "set_paragraph_text", "paragraph": 1,
                                              "text": "工具改的"}]})
        x9.Paragraphs(1).Range.Text = "同样四字\r"       # 与「工具改的」同为 4 个字
        u9 = call("undo", {"task_id": host_id_of(d9), "confirm": True})
        check("destroy_host_undo_refuses_same_length_edit",
              u9.get("ok") is False and "又被编辑过" in str(u9.get("message")),
              "resp=%s" % json.dumps(u9, ensure_ascii=False)[:160])
        u9d = u9.get("detail") or {}
        check("destroy_host_undo_same_length_digest_changed",
              isinstance(u9d.get("digest_now"), str)
              and u9d.get("digest_now") != u9d.get("digest_before"),
              "detail=%s" % json.dumps(u9d, ensure_ascii=False)[:160])
        check("destroy_host_undo_same_length_shape_equal",
              u9d.get("chars_before") == u9d.get("chars_now")
              and u9d.get("paragraphs_before") == u9d.get("paragraphs_now"),
              "chars=%s->%s paras=%s->%s" % (u9d.get("chars_before"), u9d.get("chars_now"),
                                             u9d.get("paragraphs_before"),
                                             u9d.get("paragraphs_now")))
        check("destroy_host_undo_same_length_left_doc_alone",
              text_of(x9, 1) == "同样四字",
              "p1=%r（拒绝之后一个字都不许动）" % text_of(x9, 1))

        # 20h. 预览（不带 confirm）只说话不动文档
        x8 = x_fresh("前\r后")
        d8 = call("word_apply_ops", {"ops": [{"op": "delete_paragraphs", "from": 1, "to": 1}]})
        p8 = call("undo", {"task_id": host_id_of(d8)})
        check("destroy_host_undo_preview",
              p8.get("ok") is True and text_of(x8, 1) == "后",
              "预览把文档动了：%r" % text_of(x8, 1))
        u8 = call("undo", {"task_id": host_id_of(d8), "confirm": True})
        check("destroy_host_undo_preview_then_confirm",
              u8.get("ok") is True and int(x8.Paragraphs.Count) == 2,
              "count=%s（预览之后还能真退）" % x8.Paragraphs.Count)

        # ── 21. composer chip 的宿主侧数据源：选区事实 + 附件分页读（ADR-051）──
        # 页面上的 chip 不能自证：这里用 COM / 落盘文件独立读回，跟宿主回的事实逐字段对账。
        d21: list = []

        def http_get(path, timeout=20):
            port, token = bridge()
            conn = http.client.HTTPConnection("127.0.0.1", port, timeout=timeout)
            try:
                conn.request("GET", path, headers={"X-OfficeAI-Token": token})
                raw = conn.getresponse().read()
                return json.loads(raw) if raw else {}
            finally:
                conn.close()

        def http_post_json(path, payload):
            port, token = bridge()
            conn = http.client.HTTPConnection("127.0.0.1", port, timeout=20)
            try:
                body = json.dumps(payload, ensure_ascii=False).encode("utf-8")
                conn.request("POST", path, body=body,
                             headers={"X-OfficeAI-Token": token, "Content-Type": "application/json"})
                raw = conn.getresponse().read()
                return json.loads(raw) if raw else {}
            finally:
                conn.close()

        # 21a. Word 工具清单里得有 read_attachment（Host=any）
        tools = http_get("/tools")
        tool_names = [t.get("function", {}).get("name") for t in (tools.get("tools") or [])]
        check("chip_word_tools_have_read_attachment", "read_attachment" in tool_names,
              "tools=%d names=%s" % (len(tool_names), ",".join(str(n) for n in tool_names)))

        # 21b. 选区事实：COM 设一段选区 → /selection → 字数与原文逐字段对账
        sel = app.Documents.Add()
        d21.append(sel)
        sel.Content.Text = "第一段原文\r第二段用来选中并且足够长\r第三段结尾"
        sel.Paragraphs(2).Range.Select()
        com_text = str(app.Selection.Range.Text)
        com_chars = int(app.Selection.Range.End) - int(app.Selection.Range.Start)
        got = http_get("/selection")
        # C# 的 Clean = TrimEnd('\r','\n','\a',' ')，预览再截 400 字
        expect_text = com_text.rstrip("\r\n\a ")[:400]
        check("chip_word_selection_chars_com_readback",
              got.get("chars") == com_chars,
              "host=%s com=%s" % (got.get("chars"), com_chars))
        check("chip_word_selection_text_com_readback",
              got.get("text") == expect_text,
              "host=%r com=%r" % (got.get("text"), expect_text))
        check("chip_word_selection_has_and_host",
              got.get("has") is True and got.get("host") == "word",
              "has=%s host=%s" % (got.get("has"), got.get("host")))

        # 21c. 折叠光标（chip 上的 ×）之后必须报没有选区
        app.Selection.Collapse(0)  # wdCollapseEnd
        empty = http_get("/selection")
        check("chip_word_selection_empty_after_collapse",
              empty.get("has") is False and empty.get("chars") == 0,
              "has=%s chars=%s" % (empty.get("has"), empty.get("chars")))

        # 21d. 附件分页读：自己造一份 Core/Attachments 形状的落盘文件，
        #      通过 Word 宿主的 /tool 调 read_attachment，再跟 python 直接读到的原文对账。
        att_root = ROOT / "users" / "attachments"
        att_id = "verify-" + time.strftime("%H%M%S") + "-%04d" % (int(time.time() * 1000) % 10000)
        att_dir = att_root / att_id
        att_dir.mkdir(parents=True, exist_ok=True)
        att_name = "验收附件.txt"
        att_text = "".join("第 %02d 行：甲乙丙丁戊己庚辛壬癸。\n" % i for i in range(1, 9))
        try:
            # 必须固定 newline：Windows 的文本模式会把 \n 写成 \r\n，
            # 8 行就多出 8 个字符，跟 python 内存里的 att_text 对不上（曾误报一次）。
            with (att_dir / "extracted.txt").open("w", encoding="utf-8", newline="\n") as fh:
                fh.write(att_text)
            (att_dir / "meta.json").write_text(json.dumps({
                "id": att_id, "name": att_name, "chars": len(att_text),
                "saved_at": time.strftime("%Y-%m-%d %H:%M:%S")
            }, ensure_ascii=False), encoding="utf-8")

            p1 = call("read_attachment", {"attachment": att_id, "offset": 0, "max_chars": 16})
            d1 = p1.get("detail") or {}
            check("chip_attachment_page1_com_readback",
                  p1.get("ok") is True and d1.get("text") == att_text[:16],
                  "ok=%s text=%r expect=%r" % (p1.get("ok"), d1.get("text"), att_text[:16]))
            check("chip_attachment_next_offset",
                  d1.get("next_offset") == 16 and d1.get("truncated") is True,
                  "next=%s truncated=%s" % (d1.get("next_offset"), d1.get("truncated")))

            # 模型常直接抄文件名；第二页把剩下的全读回来
            p2 = call("read_attachment", {"attachment": att_name, "offset": 16, "max_chars": 1000})
            d2 = p2.get("detail") or {}
            check("chip_attachment_page2_by_name_com_readback",
                  p2.get("ok") is True and d2.get("text") == att_text[16:],
                  "ok=%s len=%s expect=%s" % (p2.get("ok"), len(d2.get("text") or ""), len(att_text[16:])))
            check("chip_attachment_last_page_not_truncated",
                  d2.get("truncated") is False and d2.get("next_offset") is None,
                  "truncated=%s next=%s" % (d2.get("truncated"), d2.get("next_offset")))
        finally:
            # 只清掉这一节刚造的那个目录，别碰用户自己附加的文件
            for f in (att_dir / "extracted.txt", att_dir / "meta.json"):
                try:
                    f.unlink(missing_ok=True)
                except Exception:
                    pass
            try:
                att_dir.rmdir()
            except Exception:
                pass

        # ── 22. 编辑队列（ADR-052）：锚点是 Word Bookmark，状态一律用 COM 独立读回 ──
        # 队列的 WebMessage 与这里的 POST /queue 走同一份 WordEditQueue.Handle；
        # 本节不注入 WebView2，只拿 COM 看到的书签/段落/选区跟回包逐项对账。
        d22: list = []

        def qpost(action, **kwargs):
            payload = {"action": action}
            payload.update(kwargs)
            return http_post_json("/queue", payload)

        def qstate():
            return http_get("/queue")

        qdoc = app.Documents.Add()
        d22.append(qdoc)
        qdoc.Content.Text = "第1段原文\r第2段用来圈选\r第3段备用\r第4段结尾"
        qpost("clear")
        check("queue_starts_empty",
              qstate().get("count") == 0 and qstate().get("max") == 10,
              "state=%s" % qstate())

        # 22a. 加入队列：书签真的写进文档，文本与段落号用 COM 读回对账
        qdoc.Paragraphs(2).Range.Select()
        com_text = str(app.Selection.Range.Text).rstrip("\r\n\a ")
        added = qpost("add", instruction="改成过去时")
        items = qstate().get("items") or []
        check("queue_add_ok", added.get("ok") is True and len(items) == 1,
              "ok=%s count=%s" % (added.get("ok"), len(items)))
        name1 = items[0].get("bookmark", "") if items else ""
        check("queue_bookmark_written_to_com",
              bool(name1) and bool(qdoc.Bookmarks.Exists(name1)) and name1.startswith("__aiq_"),
              "name=%r exists=%s" % (name1, bool(name1) and bool(qdoc.Bookmarks.Exists(name1))))
        bm_text = str(qdoc.Bookmarks(name1).Range.Text).rstrip("\r\n\a ") if name1 else ""
        check("queue_bookmark_text_com_readback", bm_text == com_text,
              "bookmark=%r com=%r" % (bm_text, com_text))
        check("queue_paragraph_com_readback", items and items[0].get("paragraph") == 2,
              "paragraph=%s（选的是第 2 段）" % (items[0].get("paragraph") if items else None))

        # 22b. 在锚点**起始边界**插一段：独立 COM 探针量过，Word 不是把书签整体后移，
        # 而是把新空段吞进书签（Start 不变、Text 前面多一个 \r）。
        # 因此段号必须从书签里第一个非空字符算起，照 Range.Start 算会指到那个空段。
        qdoc.Paragraphs(1).Range.InsertParagraphAfter()
        raw = str(qdoc.Bookmarks(name1).Range.Text)
        skip = len(raw) - len(raw.lstrip("\r\n\a \t"))
        bstart = int(qdoc.Bookmarks(name1).Range.Start)
        com_start = bstart + skip
        para_start = int(qdoc.Range(com_start, com_start).Paragraphs(1).Range.Start)
        com_para = int(qdoc.Range(0, para_start).Paragraphs.Count) + 1
        com_target = raw[skip:].rstrip("\r\n\a ")
        st = qstate()
        check("queue_boundary_insert_expands_bookmark_in_com",
              skip == 1 and raw.startswith("\r") and int(qdoc.Paragraphs.Count) == 5,
              "raw=%r skip=%s paras=%s" % (raw[:30], skip, int(qdoc.Paragraphs.Count)))
        check("queue_anchor_follows_boundary_insert",
              com_para == 3 and st["items"][0]["paragraph"] == 3,
              "com_para=%s host=%s" % (com_para, st["items"][0]["paragraph"]))
        check("queue_anchor_text_survives_insert",
              com_target == com_text and st["items"][0]["text"] == com_text
              and st["items"][0]["alive"] is True,
              "com=%r host=%r alive=%s" %
              (com_target, st["items"][0]["text"], st["items"][0]["alive"]))

        # 22c. 第二处：段号更大，合成指令里必须排在前面
        qdoc.Paragraphs(5).Range.Select()
        added2 = qpost("add", instruction="表头加粗")
        items2 = qstate().get("items") or []
        name2 = items2[1].get("bookmark", "") if len(items2) > 1 else ""
        check("queue_second_item_com_readback",
              added2.get("ok") is True and bool(qdoc.Bookmarks.Exists(name2))
              and items2[1]["paragraph"] == 5,
              "ok=%s paragraph=%s" % (added2.get("ok"), items2[1].get("paragraph") if len(items2) > 1 else None))

        comp = qpost("compose")
        prompt = comp.get("prompt") or ""
        check("queue_compose_is_one_request",
              comp.get("ok") is True and comp.get("sent_count") == 2
              and "只有这一轮对话" in prompt,
              "sent=%s prompt_len=%s" % (comp.get("sent_count"), len(prompt)))
        check("queue_compose_descending_com_readback",
              "第 5 段" in prompt and "第 3 段" in prompt
              and prompt.find("第 5 段") < prompt.find("第 3 段"),
              "p5=%s p3=%s" % (prompt.find("第 5 段"), prompt.find("第 3 段")))
        check("queue_compose_three_disciplines",
              all(k in prompt for k in ("只改列出的目标", "按段落号倒序落笔", "改完简述", "read_blocks")),
              "prompt_head=%r" % prompt[:120])
        check("queue_compose_does_not_mutate",
              qstate().get("count") == 2 and bool(qdoc.Bookmarks.Exists(name1)),
              "compose 是只读合成，不能顺手清队列")

        # 22d. 锚点覆盖的文字被删光 → 失效、发送条数变 1、不进合并指令
        qdoc.Bookmarks(name2).Range.Text = ""
        st = qstate()
        dead = [i for i in st["items"] if i["bookmark"] == name2]
        check("queue_dead_anchor_reported",
              len(dead) == 1 and dead[0]["alive"] is False and dead[0]["sendable"] is False,
              "dead=%s" % dead)
        check("queue_dead_drops_sendable_to_one",
              st.get("sendable") == 1 and st.get("count") == 2,
              "sendable=%s count=%s" % (st.get("sendable"), st.get("count")))
        comp2 = qpost("compose")
        check("queue_dead_not_in_compose",
              comp2.get("sent_count") == 1 and "表头加粗" not in (comp2.get("prompt") or ""),
              "sent=%s" % comp2.get("sent_count"))

        # 22e. 上限与指令长度：满了给理由，不静默丢；长指令在入队前就挡住
        qdoc.Paragraphs(1).Range.Select()
        long_refused = qpost("add", instruction="改" * 501)
        check("queue_instruction_over_500_refused",
              long_refused.get("ok") is False and "最多 500 字" in str(long_refused.get("message")),
              "message=%s" % str(long_refused.get("message"))[:80])
        app.Selection.Collapse(0)  # wdCollapseEnd
        empty_refused = qpost("add", instruction="空选区")
        check("queue_empty_selection_refused",
              empty_refused.get("ok") is False and "还没选中文字" in str(empty_refused.get("message")),
              "message=%s" % str(empty_refused.get("message"))[:80])

        for k in range(8):
            qdoc.Paragraphs(1).Range.Select()
            qpost("add", instruction="批量第 %d 条" % (k + 1))
        full = qstate()
        qdoc.Paragraphs(1).Range.Select()
        eleventh = qpost("add", instruction="第 11 条")
        check("queue_max_10_refused_with_reason",
              full.get("count") == 10 and eleventh.get("ok") is False
              and "最多攒 10 条" in str(eleventh.get("message")),
              "count=%s message=%s" % (full.get("count"), str(eleventh.get("message"))[:80]))

        # 22f. 单删不连坐，而且真的把那枚书签从 COM 里删掉
        before_items = qstate().get("items") or []
        gone = before_items[0]["bookmark"]
        removed = qpost("remove", qid=before_items[0]["qid"])
        check("queue_remove_one_com_readback",
              removed.get("ok") is True and not bool(qdoc.Bookmarks.Exists(gone))
              and qstate().get("count") == len(before_items) - 1,
              "gone=%s count=%s" % (gone, qstate().get("count")))

        # 22g. 跳回原文：宿主发的 queue_goto 必须真的选中书签范围
        alive_name = next((i["bookmark"] for i in qstate()["items"] if i["alive"]), "")
        qid = next((i["qid"] for i in qstate()["items"] if i["alive"]), 0)
        jumped = qpost("goto", qid=qid)
        sel_text = str(app.Selection.Range.Text).rstrip("\r\n\a ")
        bm2_text = str(qdoc.Bookmarks(alive_name).Range.Text).rstrip("\r\n\a ") if alive_name else ""
        check("queue_goto_selects_com_range",
              jumped.get("ok") is True and bool(sel_text) and sel_text == bm2_text,
              "sel=%r bookmark=%r" % (sel_text[:40], bm2_text[:40]))

        # 22h. consume：一条请求 + 队列清空 + **所有**队列书签从文档里消失
        all_before = [i["bookmark"] for i in qstate()["items"]]
        consumed = qpost("consume")
        check("queue_consume_returns_one_prompt",
              consumed.get("ok") is True and consumed.get("sent_count") >= 1
              and "只有这一轮对话" in (consumed.get("prompt") or ""),
              "sent=%s" % consumed.get("sent_count"))
        check("queue_consume_clears_every_bookmark",
              all(not bool(qdoc.Bookmarks.Exists(n)) for n in all_before),
              "left=%s" % [n for n in all_before if qdoc.Bookmarks.Exists(n)])
        check("queue_empty_after_consume",
              qstate().get("count") == 0 and qstate().get("sendable") == 0,
              "state=%s" % qstate())

        # 22i. clear 也不留垃圾；最后用 COM 把文档里所有 __aiq_ 书签扫一遍
        qdoc.Paragraphs(1).Range.Select()
        qpost("add", instruction="临时一条")
        tmp_name = qstate()["items"][0]["bookmark"]
        cleared = qpost("clear")
        check("queue_clear_removes_bookmark",
              cleared.get("ok") is True and not bool(qdoc.Bookmarks.Exists(tmp_name)),
              "name=%s" % tmp_name)
        # 隐藏书签陷阱同 §25c：`__aiq_` 以下划线开头，不开 ShowHidden 就枚举不到，
        # 写成 `range(1, Count+1)` 的"扫全部"永远是空列表、永远绿。改用 ShowHidden + 迭代。
        qdoc.Bookmarks.ShowHidden = True
        leftovers = [str(bm.Name) for bm in qdoc.Bookmarks
                     if str(bm.Name).startswith("__aiq_")]
        check("queue_no_leftover_bookmarks_in_com", not leftovers,
              "count=%s left=%s" % (int(qdoc.Bookmarks.Count), leftovers))

        # ── 23. 修订（ADR-053）：开关就是文档级 TrackRevisions，逐条决定用 COM 读回 ──
        # POST /revisions 与面板的 revisions_* WebMessage 共用 WordRevisions.Handle 一份代码。
        # 判据三件：① 开关设上后 COM 的 TrackRevisions 真是那个值 ② 开着修订时写批真的进
        # Document.Revisions 且不写 journal ③ 逐条接受/拒绝之后正文按语义变化，
        # 过期目标被拒且**一条都没动**。
        d23: list = []

        def rpost(action, **kwargs):
            payload = {"action": action}
            payload.update(kwargs)
            return http_post_json("/revisions", payload)

        def rstate():
            return http_get("/revisions")

        rdoc = app.Documents.Add()
        d23.append(rdoc)
        rdoc.Content.Text = "第一段原文\r第二段原文\r第三段原文\r第四段原文"

        # 23a. 开关：先显式关一次再开一次，两个方向都用 COM 读回（不依赖 Normal.dotm 的默认值）
        off = rpost("track", on=False)
        check("revisions_track_off_com_readback",
              off.get("track") is False and bool(rdoc.TrackRevisions) is False,
              "host=%s com=%s" % (off.get("track"), bool(rdoc.TrackRevisions)))

        on = rpost("track", on=True)
        check("revisions_track_on_com_readback",
              on.get("track") is True and bool(rdoc.TrackRevisions) is True,
              "host=%s com=%s" % (on.get("track"), bool(rdoc.TrackRevisions)))

        # 23b. 开着修订写一批（**不传 track_changes**）：靠文档级开关落成修订
        w1 = call("word_apply_ops", {
            "ops": [{"op": "set_paragraph_text", "paragraph": 2, "text": "第二段改写"}],
        })
        d1 = w1.get("detail") or {}
        com_revs = int(rdoc.Revisions.Count)
        check("revisions_write_lands_in_com",
              w1.get("ok") is True and com_revs >= 2,
              "ok=%s com_revisions=%s（整段替换应产生 insert+delete 两条）"
              % (w1.get("ok"), com_revs))
        check("revisions_write_reports_document_source",
              d1.get("track_changes") is True and d1.get("track_source") == "document"
              and d1.get("revisions_delta") == com_revs,
              "track=%s source=%s delta=%s com=%s"
              % (d1.get("track_changes"), d1.get("track_source"),
                 d1.get("revisions_delta"), com_revs))
        check("revisions_write_skips_journal",
              d1.get("journal") is None and d1.get("undo_records") == 0,
              "journal=%r records=%s（修订批次写 journal 会和接受/拒绝打架）"
              % (d1.get("journal"), d1.get("undo_records")))

        # 23c. 汇总条的数据源与 COM 逐字段对账
        st = rstate()
        check("revisions_total_matches_com",
              st.get("total") == com_revs and st.get("returned") == com_revs,
              "host=%s com=%s" % (st.get("total"), com_revs))

        item0 = (st.get("items") or [{}])[0]
        com_r0 = rdoc.Revisions(1)
        com_type0 = int(com_r0.Type)
        com_text0 = str(com_r0.Range.Text).rstrip("\r\n\a ")
        check("revisions_item_type_matches_com",
              item0.get("type") == com_type0
              and item0.get("kind") in ("insert", "delete", "format", "other"),
              "host_type=%s com_type=%s kind=%s"
              % (item0.get("type"), com_type0, item0.get("kind")))
        check("revisions_item_text_matches_com",
              com_text0.startswith(str(item0.get("text") or "").rstrip("…")),
              "host=%r com=%r" % (item0.get("text"), com_text0[:40]))
        check("revisions_item_paragraph_matches_com",
              item0.get("paragraph") == 2,
              "paragraph=%s（改的是第 2 段）" % item0.get("paragraph"))

        # 23d. 单条接受：索引会前移，所以一条一次调用；接受插入 → 新文字留下、修订数减一
        before_count = int(rdoc.Revisions.Count)
        dec = rpost("decide", mode="accept", index=item0.get("index"),
                    expect_type=item0.get("type"), expect_text=item0.get("text"))
        check("revisions_single_accept_ok",
              dec.get("ok") is True and isinstance(dec.get("decided"), dict),
              "resp=%s" % json.dumps(dec, ensure_ascii=False)[:140])
        check("revisions_single_accept_com_readback",
              int(rdoc.Revisions.Count) == before_count - 1
              and "第二段改写" in str(rdoc.Content.Text),
              "com_count=%s(was %s) has_new=%s"
              % (int(rdoc.Revisions.Count), before_count,
                 "第二段改写" in str(rdoc.Content.Text)))

        # 23e. 单条拒绝：拒绝"删除"会把原文找回来（这正是逐条决定的意义）
        st2 = rstate()
        del_item = next((i for i in st2.get("items") or [] if i.get("kind") == "delete"), None)
        rej = rpost("decide", mode="reject",
                    index=(del_item or {}).get("index"),
                    expect_type=(del_item or {}).get("type"),
                    expect_text=(del_item or {}).get("text"))
        check("revisions_single_reject_restores_text",
              bool(del_item) and rej.get("ok") is True
              and "第二段原文" in str(rdoc.Content.Text),
              "ok=%s text=%r" % (rej.get("ok"), str(rdoc.Content.Text)[:60]))

        # 23f. 过期目标：索引还在但内容不是那条 → 必须 ok=false + stale，且一条都不许动。
        # 先造一条**新的**修订（上一步拒绝删除之后文档里已经清零了，不能让断言落空）。
        rpost("track", on=True)
        w3 = call("word_apply_ops", {
            "ops": [{"op": "set_paragraph_text", "paragraph": 3, "text": "第三段改写"}],
        })
        st3 = rstate()
        victim = (st3.get("items") or [{}])[0]
        before_r = int(rdoc.Revisions.Count)
        check("revisions_stale_fixture_ready",
              w3.get("ok") is True and before_r >= 2 and bool(victim.get("index")),
              "com_count=%s victim_index=%s" % (before_r, victim.get("index")))
        stale = rpost("decide", mode="accept", index=victim.get("index"),
                      expect_type=victim.get("type"),
                      expect_text="这段文字根本不在文档里")
        check("revisions_stale_target_refused",
              stale.get("ok") is False and stale.get("stale") is True
              and int(rdoc.Revisions.Count) == before_r,
              "ok=%s stale=%s com_count=%s(was %s)"
              % (stale.get("ok"), stale.get("stale"),
                 int(rdoc.Revisions.Count), before_r))
        check("revisions_stale_returns_fresh_list",
              stale.get("items") is not None
              and stale.get("total") == int(rdoc.Revisions.Count),
              "total=%s com=%s" % (stale.get("total"), int(rdoc.Revisions.Count)))

        # 23g. 全部接受：修订清零，正文留下"接受后"的样子。
        # 放在关开关写入**之前**：逐条拒绝会把原文找回来、段落整体后移，
        # 带着一堆待定修订去写某一段，很可能正好压在待删修订上把它抵消掉——
        # 那是夹具自己在动文档，不是开关没生效。先清零，后面的写入才有干净的基线。
        acc = rpost("decide", mode="accept", all=True)
        check("revisions_accept_all_com_readback",
              acc.get("ok") is True and int(rdoc.Revisions.Count) == 0,
              "ok=%s com_count=%s" % (acc.get("ok"), int(rdoc.Revisions.Count)))
        check("revisions_accept_all_keeps_new_text",
              "第二段改写" in str(rdoc.Content.Text),
              "text=%r" % str(rdoc.Content.Text)[:60])
        check("revisions_empty_after_accept_all",
              rstate().get("total") == 0 and rstate().get("items") == [],
              "state=%s" % json.dumps(rstate(), ensure_ascii=False)[:120])

        # 23h. 关掉开关再写：不进修订、恢复写 journal（两头都测，别把闸门拆过头）
        rpost("track", on=False)
        before_off = int(rdoc.Revisions.Count)
        w2 = call("word_apply_ops", {
            "ops": [{"op": "set_paragraph_text", "paragraph": 4, "text": "第四段改写"}],
        })
        d2 = w2.get("detail") or {}
        check("revisions_off_write_not_tracked",
              int(rdoc.Revisions.Count) == before_off
              and d2.get("track_changes") is False
              and d2.get("track_source") == "off"
              and bool(rdoc.TrackRevisions) is False,
              "com_count=%s(was %s) track=%s source=%s com_track=%s"
              % (int(rdoc.Revisions.Count), before_off, d2.get("track_changes"),
                 d2.get("track_source"), bool(rdoc.TrackRevisions)))
        check("revisions_off_write_writes_journal",
              isinstance(d2.get("journal"), str) and d2.get("undo_records", 0) > 0,
              "journal=%r records=%s" % (d2.get("journal"), d2.get("undo_records")))
        check("revisions_off_write_really_written",
              "第四段改写" in str(rdoc.Content.Text),
              "text=%r" % str(rdoc.Content.Text)[:60])

        # ── 23b. 批量决定（accept_changes：ids 多选 / author 组合）──
        # 索引前移是硬约束：宿主倒序 + 每条重验；判据一律用 COM 独立读回 Revisions.Count。
        mdoc = app.Documents.Add()
        d23.append(mdoc)
        mdoc.Content.Text = "第一段原文\r第二段原文\r第三段原文\r第四段原文"
        mdoc.TrackRevisions = True
        call("word_apply_ops", {
            "track_changes": True,
            "ops": [
                {"op": "set_paragraph_text", "paragraph": 1, "text": "第一段改写"},
                {"op": "set_paragraph_text", "paragraph": 2, "text": "第二段改写"},
                {"op": "set_paragraph_text", "paragraph": 3, "text": "第三段改写"},
            ],
        })
        # Word 会把连续段落的整段替换合并成修订（实测 3 段改写只落 2 条），
        # 所以别把条数写死：只要求 ≥2，多选只吃 1 条，剩下那条留给「按作者」判据。
        many_before = int(mdoc.Revisions.Count)
        check("revision_many_fixture_ready", many_before >= 2,
              "count=%s" % many_before)

        by_indexes = rpost("decide_many", mode="accept", indexes=[1])
        check("revision_many_indexes_ok",
              by_indexes.get("ok") is True
              and int((by_indexes.get("decided") or {}).get("count") or 0) == 1,
              "resp=%s" % json.dumps(by_indexes, ensure_ascii=False)[:160])
        many_mid = int(mdoc.Revisions.Count)
        check("revision_many_indexes_com_readback",
              many_mid == many_before - 1 and many_mid > 0,
              "before=%s after=%s" % (many_before, many_mid))

        authors = []
        for i in range(1, many_mid + 1):
            a = str(mdoc.Revisions(i).Author)
            if a and a not in authors:
                authors.append(a)
        by_author = rpost("decide_many", mode="accept", author=authors[0]) if authors else {}
        check("revision_many_author_ok", by_author.get("ok") is True,
              "authors=%s resp=%s" % (authors, json.dumps(by_author, ensure_ascii=False)[:140]))
        check("revision_many_author_com_readback",
              int(mdoc.Revisions.Count) == 0,
              "count=%s" % int(mdoc.Revisions.Count))
        mdoc.TrackRevisions = False

        # ── 23c. 修订列表：上限 200 + 读法不许是 O(n²) ──
        # 判据造满 200 条真修订，一次读回。**耗时用绝对预算 15s**：
        #   - 正常会话（1~2 个文档）实测 1.6s；验收会话开着 20 个文档时每条 COM 调用慢 5 倍，
        #     实测 6.6s——绝对值跟会话有关，所以预算给到 15s（留 2 倍余量）。
        #   - 退回逐条 doc.Revisions[i]（O(n²)）时这条直接 60s+ 甚至超时，判据必红。
        #   （试过"100 条 vs 200 条增长比"，两次都被同一个大常数主导，变异时比值反而 1.22，
        #     骗过判据——所以不用比值，用绝对预算。）
        # 注意：新文档会变成 ActiveDocument，验完必须还回去——后面还有用例用活动文档。
        cap_n = 200
        cap_prev = app.ActiveDocument
        capdoc = app.Documents.Add()
        d23.append(capdoc)
        capdoc.Content.Text = "\r".join("上限第%d段" % i for i in range(1, cap_n + 1))
        capdoc.TrackRevisions = True
        # 带修订的插入会触发逐次重排，全程关刷新，否则夹具本身就慢得离谱
        app.ScreenUpdating = False
        try:
            for i in range(1, cap_n + 1):
                capdoc.Paragraphs(i).Range.InsertBefore("改")
        finally:
            app.ScreenUpdating = True

        cap_total = int(capdoc.Revisions.Count)
        cap_t0 = time.time()
        cap_state = http_get("/revisions", timeout=180)
        cap_elapsed = time.time() - cap_t0
        cap_items = cap_state.get("items") or []

        check("revision_cap_fixture_ready", cap_total >= cap_n, "count=%s" % cap_total)
        check("revision_cap_returns_all",
              len(cap_items) == cap_total and len(cap_items) > 50,
              "items=%s com_total=%s（旧上限 50 会截断）" % (len(cap_items), cap_total))
        check("revision_cap_max_is_200", cap_state.get("max") == 200,
              "max=%s" % cap_state.get("max"))
        check("revision_cap_not_truncated", cap_state.get("truncated") is False,
              "truncated=%s total=%s" % (cap_state.get("truncated"), cap_state.get("total")))
        check("revision_cap_list_within_budget", cap_elapsed < 15.0,
              "%s 条耗时 %.2fs（预算 15s；逐条索引是 O(n²)，会到 60s+）"
              % (len(cap_items), cap_elapsed))
        # 索引口径：枚举顺序的第 1 条必须就是 Revisions.Item(1)——逐条决定的 index 靠它对齐
        # 注意用 .Item()：win32com 的 obj[i] 对 COM 集合走的是 0 基序列，会差一位
        first_com = capdoc.Revisions.Item(1)
        check("revision_cap_index_matches_com",
              bool(cap_items) and cap_items[0].get("index") == 1
              and str(cap_items[0].get("text", "")) == str(first_com.Range.Text).strip().replace("\r", ""),
              "tool=%s com=%r" % (json.dumps(cap_items[0], ensure_ascii=False)[:100]
                                  if cap_items else None, str(first_com.Range.Text)[:40]))
        # 段号口径：条数多时**不报段号**（0，页面不显示）——逐条算 200 条要 8s，面板会假死；
        # 宁可没有这个标签，也不许给一个错号或让面板卡住。
        nonzero = [i.get("index") for i in cap_items if int(i.get("paragraph") or 0) != 0]
        check("revision_cap_paragraph_omitted_when_many", not nonzero,
              "非零段号的条=%s" % nonzero[:6])

        capdoc.Revisions.AcceptAll()
        capdoc.TrackRevisions = False
        cap_prev.Activate()

        # ── 24. 回滚（ADR-054）：退到"这一轮之前"，指纹不符一律拒绝 ──
        # 三条硬判据，全部用 COM 独立读回，不看宿主自称：
        #   1. 退完正文必须**逐字**回到写之前；
        #   2. 中间有人手工改过就不许退（否则会退掉用户自己的改动）；
        #   3. 退过一次就作废，再点不许继续往前退。
        d24: list = []
        rbdoc = app.Documents.Add()
        d24.append(rbdoc)
        rbdoc.Content.Text = "第一段原文\r第二段原文\r第三段原文\r第四段原文"
        # 基准取**COM 读回来的真值**：Word 会在文末补一个段落标记，
        # 拿写入的字符串当基准会永远差一个 \r（夹具坑，不是回滚没退干净）。
        rb_origin = str(rbdoc.Content.Text)

        # 24a. 写一轮并拿到宿主撤销批号 + 本轮的撤销单元数
        w1 = call("word_apply_ops", {
            "ops": [{"op": "set_paragraph_text", "paragraph": 2, "text": "第二段改写"}],
        })
        d1 = w1.get("detail") or {}
        host1 = d1.get("host_undo_id")
        check("rollback_write_reports_host_id",
              isinstance(host1, str) and host1.startswith("word-host-"),
              "host_undo_id=%r" % host1)
        check("rollback_write_reports_units", d1.get("write_units") == 1,
              "write_units=%r" % d1.get("write_units"))
        check("rollback_write_really_written",
              "第二段改写" in str(rbdoc.Content.Text),
              "text=%r" % str(rbdoc.Content.Text)[:60])

        # 24b. 造回退点（等价于 chat 收尾那一刻；面板不在场时用 prepare）
        prep = http_post_json("/rollback",
                              {"turn": 0, "prepare": True, "units": 1, "ids": [host1]})
        check("rollback_prepare_records_point",
              prep.get("ok") is True and isinstance(prep.get("digest"), str),
              "ok=%s digest=%r" % (prep.get("ok"), prep.get("digest")))

        # 24c. 盘上的凭据要能被单独读出来（面板重开也要还在）
        listed = http_get("/rollbacks")
        items = listed.get("items") or {}
        check("rollback_listed_after_prepare", "0" in items,
              "items=%s" % json.dumps(items, ensure_ascii=False)[:120])

        # 24d. 真退：正文必须逐字回到写之前
        done = http_post_json("/rollback", {"turn": 0})
        check("rollback_done_ok", done.get("ok") is True,
              "resp=%s" % json.dumps(done, ensure_ascii=False)[:160])
        check("rollback_com_text_restored",
              str(rbdoc.Content.Text) == rb_origin,
              "com=%r expect=%r" % (str(rbdoc.Content.Text), rb_origin))

        # 24e. 退完作废：再点一次不许继续往前退（否则会把更早的改动一起卷掉）
        again = http_post_json("/rollback", {"turn": 0})
        check("rollback_consumed_after_use", again.get("ok") is False,
              "resp=%s" % json.dumps(again, ensure_ascii=False)[:120])

        # 24f. 中间夹了用户手工编辑：必须拒绝，且**两边都不许动**
        w2 = call("word_apply_ops", {
            "ops": [{"op": "set_paragraph_text", "paragraph": 3, "text": "第三段改写"}],
        })
        host2 = (w2.get("detail") or {}).get("host_undo_id")
        http_post_json("/rollback", {"turn": 1, "prepare": True, "units": 1, "ids": [host2]})
        ai_text = str(rbdoc.Content.Text)

        # 用户自己在第 4 段动了一下（不包撤销记录）
        rbdoc.Paragraphs(4).Range.Text = "第四段用户手改\r"
        refused = http_post_json("/rollback", {"turn": 1})
        check("rollback_refused_after_user_edit",
              refused.get("ok") is False,
              "resp=%s" % json.dumps(refused, ensure_ascii=False)[:160])
        check("rollback_refused_keeps_user_edit",
              "第四段用户手改" in str(rbdoc.Content.Text),
              "text=%r" % str(rbdoc.Content.Text)[:80])
        check("rollback_refused_keeps_ai_change",
              "第三段改写" in str(rbdoc.Content.Text),
              "text=%r" % str(rbdoc.Content.Text)[:80])
        # 拒绝时要把「为什么」和前后指纹给出来，否则用户只会再点一次
        rdetail = refused.get("detail") or {}
        check("rollback_refused_explains_digest",
              isinstance(rdetail.get("digest_now"), str)
              and rdetail.get("digest_now") != rdetail.get("digest_before"),
              "detail=%s" % json.dumps(rdetail, ensure_ascii=False)[:160])

        # 24g. 没有可退的单元就不许造点（挂一个点不动的按钮比不挂更糟）
        zero = http_post_json("/rollback", {"turn": 5, "prepare": True, "units": 0, "ids": []})
        check("rollback_needs_reversible_unit",
              zero.get("ok") is not True,
              "resp=%s" % json.dumps(zero, ensure_ascii=False)[:120])

        # 24h. 同长度替换：字数 / 段数都不变，只有全文哈希变了。
        # ADR-050 的 UndoHost 只看字数+段数，这种改动拦不住；ADR-054 的
        # HostRollback 用 SHA256(Content.Text)，必须拒绝。把「能拦」钉成判据，
        # 而不是留在文档里当一句没验过的结论。
        w3 = call("word_apply_ops", {
            "ops": [{"op": "set_paragraph_text", "paragraph": 1, "text": "第一段改写"}],
        })
        host3 = (w3.get("detail") or {}).get("host_undo_id")
        http_post_json("/rollback", {"turn": 2, "prepare": True, "units": 1, "ids": [host3]})
        before_same = str(rbdoc.Content.Text)

        # 「第一段改写」→「第一段另写」：都是 5 个字，字数与段数完全不变
        rbdoc.Paragraphs(1).Range.Text = "第一段另写\r"
        after_same = str(rbdoc.Content.Text)
        check("rollback_same_length_fixture_keeps_shape",
              len(after_same) == len(before_same) and after_same != before_same,
              "before=%r after=%r" % (before_same[:60], after_same[:60]))

        same = http_post_json("/rollback", {"turn": 2})
        check("rollback_refused_same_length_edit",
              same.get("ok") is False,
              "resp=%s" % json.dumps(same, ensure_ascii=False)[:160])
        sdetail = same.get("detail") or {}
        check("rollback_same_length_digest_changed",
              isinstance(sdetail.get("digest_now"), str)
              and sdetail.get("digest_now") != sdetail.get("digest_before"),
              "detail=%s" % json.dumps(sdetail, ensure_ascii=False)[:160])
        check("rollback_same_length_chars_equal",
              sdetail.get("chars_before") == sdetail.get("chars_now"),
              "chars=%s -> %s" % (sdetail.get("chars_before"), sdetail.get("chars_now")))
        check("rollback_same_length_paragraphs_equal",
              sdetail.get("paragraphs_before") == sdetail.get("paragraphs_now"),
              "paragraphs=%s -> %s" % (sdetail.get("paragraphs_before"),
                                       sdetail.get("paragraphs_now")))
        check("rollback_same_length_keeps_user_edit",
              "第一段另写" in str(rbdoc.Content.Text),
              "text=%r" % str(rbdoc.Content.Text)[:80])

        # ── 25. WebMessage 真通道注入（ADR-054 收尾）──
        # POST /pane 让页面执行 window.chrome.webview.postMessage(...)，不绕开 OnWebMessage、
        # 不另写分支实现。判据一律**独立读回落盘文件 / jsonl**，不看宿主自称成功。
        att_root = ROOT / "users" / "attachments"
        before_dirs = ({p.name for p in att_root.iterdir() if p.is_dir()}
                       if att_root.exists() else set())
        marker_text = "WebMessage 注入通道验过了：这行字必须能从盘上读回来。"
        bad = http_post_json("/pane", {"text": "没有 type 不该被派发"})
        check("pane_inject_requires_type", bad.get("ok") is not True,
              "resp=%s" % json.dumps(bad, ensure_ascii=False)[:120])
        inj_attach = http_post_json("/pane", {
            "type": "attach", "name": "wv2-inject.txt", "text": marker_text,
        })
        check("pane_inject_attach_dispatched",
              inj_attach.get("ok") is True and inj_attach.get("type") == "attach",
              "resp=%s" % json.dumps(inj_attach, ensure_ascii=False)[:120])

        new_att = None
        for _ in range(60):
            dirs = ({p.name for p in att_root.iterdir() if p.is_dir()}
                    if att_root.exists() else set())
            for name in sorted(dirs - before_dirs):
                f = att_root / name / "extracted.txt"
                try:
                    if f.exists() and f.read_text(encoding="utf-8") == marker_text:
                        new_att = att_root / name
                        break
                except OSError:
                    pass
            if new_att:
                break
            time.sleep(0.1)
        check("pane_inject_attach_file_readback", new_att is not None,
              "new_dirs=%s" % sorted(({p.name for p in att_root.iterdir() if p.is_dir()}
                                      if att_root.exists() else set()) - before_dirs))
        if new_att:
            att_meta = json.loads((new_att / "meta.json").read_text(encoding="utf-8"))
            check("pane_inject_attach_meta_chars",
                  att_meta.get("chars") == len(marker_text),
                  "meta=%s" % json.dumps(att_meta, ensure_ascii=False)[:120])

        # chat 带 meta：那条 user 行必须真的落进 jsonl（send → WebMessage → 落盘）
        chats_dir = ROOT / "users" / "chats"
        before_rows: dict[str, int] = {}
        if chats_dir.exists():
            for p in chats_dir.glob("*.jsonl"):
                before_rows[p.name] = len(p.read_text(encoding="utf-8").splitlines())

        injected_meta = {
            "scope": {"host": "word", "chars": 8, "text": "注入验收选区"},
            "attachments": [{"id": "att-inject", "name": "wv2-inject.txt"}],
            "queue": [{"paragraph": 2, "instruction": "改成过去时"}],
        }
        question = "只回一句：收到"
        inj_chat = http_post_json("/pane", {
            "type": "chat", "text": question, "meta": injected_meta,
        })
        check("pane_inject_chat_dispatched", inj_chat.get("ok") is True,
              "resp=%s" % json.dumps(inj_chat, ensure_ascii=False)[:120])

        landed = None
        for _ in range(200):        # 模型那一轮可能要几秒，最多等 20s
            for p in chats_dir.glob("*.jsonl"):
                for line in p.read_text(encoding="utf-8").splitlines()[before_rows.get(p.name, 0):]:
                    try:
                        row = json.loads(line)
                    except json.JSONDecodeError:
                        continue
                    if row.get("role") == "user" and question in str(row.get("text", "")):
                        landed = row
                        break
                if landed:
                    break
            if landed:
                break
            time.sleep(0.1)
        check("pane_inject_chat_row_landed", landed is not None,
              "chats=%s" % [p.name for p in chats_dir.glob("*.jsonl")][:6])
        if landed:
            check("pane_inject_chat_meta_readback",
                  landed.get("meta") == injected_meta,
                  "meta=%s" % json.dumps(landed.get("meta"), ensure_ascii=False)[:180])
            check("pane_inject_chat_meta_not_in_text",
                  "注入验收选区" not in str(landed.get("text", "")),
                  "text=%r" % str(landed.get("text", ""))[:80])

        # ── 25b. 注入通道补完（ADR-056）：attach_remove 真删落盘 / queue_* 走独立通道对账 ──
        # 两条都不看宿主自称：附件看目录是不是真没了；队列看 GET /queue 这条独立 HTTP 通道
        # 读回的条数与指令原文（注入的回包只发到页面，Python 根本看不到）。
        if new_att:
            rm = http_post_json("/pane", {"type": "attach_remove", "id": new_att.name})
            check("pane_inject_attach_remove_dispatched",
                  rm.get("ok") is True,
                  "resp=%s" % json.dumps(rm, ensure_ascii=False)[:140])
            for _ in range(60):
                if not new_att.exists():
                    break
                time.sleep(0.1)
            check("pane_inject_attach_remove_file_gone", not new_att.exists(),
                  "dir=%s exists=%s" % (new_att.name, new_att.exists()))

        d25: list = []
        qdoc = app.Documents.Add()
        d25.append(qdoc)
        qdoc.Content.Text = "队列注入第一段\r队列注入第二段"
        qdoc.Paragraphs(1).Range.Select()
        q_instruction = "注入验收：把这句改成过去时"
        q_add = http_post_json("/pane", {"type": "queue_add", "instruction": q_instruction})
        check("pane_inject_queue_add_dispatched", q_add.get("ok") is True,
              "resp=%s" % json.dumps(q_add, ensure_ascii=False)[:140])

        q_state = {}
        for _ in range(60):
            q_state = http_get("/queue")
            if any(str(i.get("instruction", "")) == q_instruction
                   for i in (q_state.get("items") or [])):
                break
            time.sleep(0.1)
        q_items = q_state.get("items") or []
        check("pane_inject_queue_add_readback",
              any(str(i.get("instruction", "")) == q_instruction for i in q_items),
              "items=%s" % json.dumps(q_items, ensure_ascii=False)[:180])
        check("pane_inject_queue_add_count_matches",
              int(q_state.get("count") or 0) == len(q_items),
              "count=%s len=%s" % (q_state.get("count"), len(q_items)))

        q_clear = http_post_json("/pane", {"type": "queue_clear"})
        check("pane_inject_queue_clear_dispatched", q_clear.get("ok") is True,
              "resp=%s" % json.dumps(q_clear, ensure_ascii=False)[:140])
        after_clear = {}
        for _ in range(60):
            after_clear = http_get("/queue")
            if int(after_clear.get("count") or 0) == 0:
                break
            time.sleep(0.1)
        check("pane_inject_queue_clear_readback",
              int(after_clear.get("count") or 0) == 0,
              "count=%s" % after_clear.get("count"))

        # ── 25c. 队列余下三条消息逐条验（ADR-057）：update / remove / goto ──
        # 上一轮只拿 add / clear 代表过整条队列通道，这三条各有各的破坏面：
        #  · update 写错会**改掉用户圈的原话**（或把指令写成空白），
        #  · remove 写错会在文档里留一枚死书签（用户文档里平白多出 __aiq_1），
        #  · goto 写错会选中**别的文档**的范围（活动文档已经在切来切去）。
        # 判据一律不看注入回包（它只发到页面），走 GET /queue 与 COM 两条独立通道读回。
        # 顺序栅栏：注入是异步派发，后一条消息处理完 = 前一条已经处理完，用它代替 sleep 猜。
        q2doc = app.Documents.Add()
        d25.append(q2doc)
        q2doc.Content.Text = "队列注入更新段一\r队列注入更新段二"
        q2doc.Activate()
        qpost("clear")
        q2doc.Paragraphs(1).Range.Select()
        qpost("add", instruction="原始指令：改成过去时")
        seed = qstate().get("items") or []
        check("pane_inject_queue_seed_ready",
              len(seed) == 1 and seed[0].get("alive") is True and bool(seed[0].get("bookmark")),
              "items=%s" % json.dumps(seed, ensure_ascii=False)[:180])
        qid0 = int(seed[0]["qid"]) if seed else 0
        bm0 = str(seed[0]["bookmark"]) if seed else ""
        com_seed = (str(q2doc.Bookmarks(bm0).Range.Text).rstrip("\r\n\a ")
                    if bm0 and q2doc.Bookmarks.Exists(bm0) else "")

        # 25c-1. update：指令换成新的，**原文一个字都不许动**
        instr1 = "注入更新一：改成现在完成时"
        upd = http_post_json("/pane", {"type": "queue_update", "qid": qid0, "instruction": instr1})
        check("pane_inject_queue_update_dispatched", upd.get("ok") is True,
              "resp=%s" % json.dumps(upd, ensure_ascii=False)[:140])
        upd_hit = None
        for _ in range(60):
            upd_hit = next((i for i in (qstate().get("items") or []) if i.get("qid") == qid0), None)
            if upd_hit and str(upd_hit.get("instruction", "")) == instr1:
                break
            time.sleep(0.1)
        check("pane_inject_queue_update_readback",
              upd_hit is not None and str(upd_hit.get("instruction", "")) == instr1,
              "hit=%s" % json.dumps(upd_hit, ensure_ascii=False)[:180])
        com_after_upd = (str(q2doc.Bookmarks(bm0).Range.Text).rstrip("\r\n\a ")
                         if bm0 and q2doc.Bookmarks.Exists(bm0) else "")
        check("pane_inject_queue_update_keeps_original_text",
              bool(com_seed) and com_after_upd == com_seed
              and upd_hit is not None and str(upd_hit.get("text", "")) == com_seed,
              "com_before=%r com_after=%r host_text=%r" %
              (com_seed[:40], com_after_upd[:40],
               str((upd_hit or {}).get("text", ""))[:40]))

        # 25c-2. goto：真的把选区挪到这枚书签的范围，而且活动文档是本篇
        jumped = http_post_json("/pane", {"type": "queue_goto", "qid": qid0})
        check("pane_inject_queue_goto_dispatched", jumped.get("ok") is True,
              "resp=%s" % json.dumps(jumped, ensure_ascii=False)[:140])
        sel_text = ""
        for _ in range(60):
            sel_text = str(app.Selection.Range.Text).rstrip("\r\n\a ")
            if sel_text and sel_text == com_seed:
                break
            time.sleep(0.1)
        check("pane_inject_queue_goto_selects_com_range",
              bool(sel_text) and sel_text == com_seed
              and int(app.Selection.Range.Start) >= int(q2doc.Bookmarks(bm0).Range.Start)
              and int(app.Selection.Range.End) <= int(q2doc.Bookmarks(bm0).Range.End)
              and str(app.ActiveDocument.Name) == str(q2doc.Name),
              "sel=%r expect=%r doc=%r/%r" %
              (sel_text[:40], com_seed[:40], str(app.ActiveDocument.Name), str(q2doc.Name)))

        # 25c-3. 空白指令必须被拒（走的是同一份 SetInstruction）：拿 goto 当序栅栏，
        # 栅栏处理完再读，指令仍是上一条合法值，说明空白没有写进去。
        http_post_json("/pane", {"type": "queue_update", "qid": qid0, "instruction": "   "})
        http_post_json("/pane", {"type": "queue_goto", "qid": qid0})
        blank_hit = None
        for _ in range(60):
            st_now = qstate()
            blank_hit = next((i for i in (st_now.get("items") or []) if i.get("qid") == qid0), None)
            if blank_hit is not None and str(blank_hit.get("instruction", "")) == instr1:
                break
            time.sleep(0.1)
        check("pane_inject_queue_update_blank_refused",
              blank_hit is not None and str(blank_hit.get("instruction", "")) == instr1,
              "instr=%r" % str((blank_hit or {}).get("instruction", ""))[:60])

        # 25c-4. 不存在的 qid 不许凭空改到别的条目上；用它当 remove 的序栅栏
        ghost = "幽灵指令不该出现在任何一条上"
        http_post_json("/pane", {"type": "queue_update", "qid": 999999, "instruction": ghost})
        rmv = http_post_json("/pane", {"type": "queue_remove", "qid": qid0})
        check("pane_inject_queue_remove_dispatched", rmv.get("ok") is True,
              "resp=%s" % json.dumps(rmv, ensure_ascii=False)[:140])
        left = []
        for _ in range(60):
            left = qstate().get("items") or []
            if not any(i.get("qid") == qid0 for i in left):
                break
            time.sleep(0.1)
        check("pane_inject_queue_update_unknown_qid_ignored",
              not any(ghost in str(i.get("instruction", "")) for i in left),
              "items=%s" % json.dumps(left, ensure_ascii=False)[:180])
        # remove 必须把那枚书签从文档里真删掉，不然用户文档里留着 __aiq_ 垃圾
        check("pane_inject_queue_remove_bookmark_gone_com",
              bool(bm0) and not bool(q2doc.Bookmarks.Exists(bm0)),
              "bookmark=%s exists=%s" %
              (bm0, bool(bm0) and bool(q2doc.Bookmarks.Exists(bm0))))
        # 注意：Word 把 **下划线开头**的书签当隐藏书签——`Bookmarks.Count` 不计、按索引枚举
        # 也看不到，但 `Exists(name)` 照样为真（本轮变异自证时真撞：count=0 而 exists=True）。
        # 要真扫一遍必须先开 `ShowHidden`，再走集合的 _NewEnum 迭代（不依赖索引是 0 基还是 1 基）。
        q2doc.Bookmarks.ShowHidden = True
        all_names2 = [str(bm.Name) for bm in q2doc.Bookmarks]
        leftovers2 = [n for n in all_names2 if n.startswith("__aiq_")]
        check("pane_inject_queue_remove_no_leftover_in_com", not leftovers2,
              "count=%s all=%s left=%s" % (int(q2doc.Bookmarks.Count), all_names2, leftovers2))

        # ── 25d. queue_send（合并发送）：注入等价于用户点「合并发送」──
        # 它会**真的跑一轮模型**（与 §25 的 chat 注入同一条路），所以判据只断**宿主侧**：
        # 队列清空 / 锚点书签全删 / 历史落盘带 queue meta。模型回答内容不在本脚本判据里——
        # 那属于 verify_word_chat.py 的活，别混进来。顺序也不断（倒序是 §22c 单独验的）。
        q3doc = app.Documents.Add()
        d25.append(q3doc)
        q3doc.Content.Text = "合并发送第一段\r合并发送第二段"
        q3doc.Activate()
        qpost("clear")
        q3doc.Paragraphs(1).Range.Select()
        qpost("add", instruction="合并发送一：第一段改成过去时")
        q3doc.Paragraphs(2).Range.Select()
        qpost("add", instruction="合并发送二：第二段末尾加句号")
        seed2_items = qstate().get("items") or []
        check("pane_inject_queue_send_seed_ready",
              len(seed2_items) == 2 and all(i.get("sendable") for i in seed2_items),
              "items=%s" % json.dumps(seed2_items, ensure_ascii=False)[:200])
        send_names = [str(i["bookmark"]) for i in seed2_items]
        send_instrs = {str(i["instruction"]) for i in seed2_items}

        send_rows: dict[str, int] = {}
        if chats_dir.exists():
            for p in chats_dir.glob("*.jsonl"):
                send_rows[p.name] = len(p.read_text(encoding="utf-8").splitlines())

        sent = http_post_json("/pane", {"type": "queue_send", "display": "注入验收：合并发送两段"})
        check("pane_inject_queue_send_dispatched", sent.get("ok") is True,
              "resp=%s" % json.dumps(sent, ensure_ascii=False)[:140])

        # 清队列与删书签发生在调模型**之前**（同一分支里先 Post 再 await），所以这里很快
        after_send = {}
        for _ in range(200):
            after_send = http_get("/queue")
            if int(after_send.get("count") or 0) == 0:
                break
            time.sleep(0.1)
        check("pane_inject_queue_send_queue_cleared",
              int(after_send.get("count") or 0) == 0,
              "count=%s" % after_send.get("count"))
        still_there = [n for n in send_names if bool(q3doc.Bookmarks.Exists(n))]
        check("pane_inject_queue_send_bookmarks_gone", not still_there,
              "left=%s" % still_there)

        # 历史气泡留痕（ADR-054）：队列发完就没了，meta.queue 是唯一记录，重开面板要能看到发了哪几处
        sent_row = None
        for _ in range(300):        # 模型那一轮可能要十几秒，最多等 30s
            for p in chats_dir.glob("*.jsonl"):
                for line in p.read_text(encoding="utf-8").splitlines()[send_rows.get(p.name, 0):]:
                    try:
                        row = json.loads(line)
                    except json.JSONDecodeError:
                        continue
                    qlist = (row.get("meta") or {}).get("queue") or []
                    got = {str(x.get("instruction", "")) for x in qlist}
                    if row.get("role") == "user" and got == send_instrs and len(qlist) == 2:
                        sent_row = row
                        break
                if sent_row:
                    break
            if sent_row:
                break
            time.sleep(0.1)
        check("pane_inject_queue_send_history_has_queue_meta", sent_row is not None,
              "meta=%s" % json.dumps((sent_row or {}).get("meta"), ensure_ascii=False)[:220])

        # ── 26. 换侧通道（ADR-061）──
        # 上一轮这里判成"Word 只支持右停靠"，依据是 `move_pane` 每次都回 unsupported——
        # 但那个 unsupported 是**我们自己没试**：Core 曾用 `pane.GetType().GetProperty("DockPosition")`
        # 反射，而 COM 对象（RCW）的类型是 `System.__ComObject`，属性一个都不在，于是直接返回不支持。
        # 现在读写都由宿主用强类型 API 给，判据看宿主自己落的 move_pane（result 是**读回来**的停靠码）。
        def move_rows(after: int) -> list:
            if not LOG.exists():
                return []
            out = []
            for line in LOG.read_text(encoding="utf-8", errors="replace").splitlines()[after:]:
                try:
                    out.append(json.loads(line))
                except json.JSONDecodeError:
                    continue
            return out

        layout = ROOT / "users" / "pane-layout.json"

        def saved_side() -> str | None:
            try:
                return json.loads(layout.read_text(encoding="utf-8")).get("side")
            except Exception:  # noqa: BLE001 - 文件不在就是没存过
                return None

        before_side = saved_side()

        def move_and_wait(side: str) -> dict:
            mark = len(LOG.read_text(encoding="utf-8", errors="replace").splitlines()) if LOG.exists() else 0
            http_post_json("/pane", {"type": "pane_side", "side": side})
            for _ in range(200):
                for row in move_rows(mark):
                    if row.get("event") == "move_pane" and row.get("to") == side:
                        return row
                time.sleep(0.1)
            return {}

        w_left = move_and_wait("left")
        check("pane_side_left_logged", bool(w_left),
              "日志里没有 move_pane to=left：页面→宿主这条通道没走通")
        check("pane_side_left_supported", w_left.get("result") == "left",
              "result=%s pane_type=%s restrict=%s side_now=%s"
              % (w_left.get("result"), w_left.get("pane_type"),
                 w_left.get("restrict"), w_left.get("side_now")))
        check("pane_side_left_readback",
              w_left.get("side_now") == "left" and saved_side() == "left",
              "side_now=%s saved=%s" % (w_left.get("side_now"), saved_side()))

        w_right = move_and_wait("right")
        check("pane_side_right_supported", w_right.get("result") == "right",
              "result=%s restrict=%s" % (w_right.get("result"), w_right.get("restrict")))
        check("pane_side_right_readback",
              w_right.get("side_now") == "right" and saved_side() == "right",
              "side_now=%s saved=%s" % (w_right.get("side_now"), saved_side()))

        # 实验痕迹要擦掉：偏好回到跑之前那一侧
        if before_side and saved_side() != before_side:
            http_post_json("/pane", {"type": "pane_side", "side": before_side})
            time.sleep(0.6)
        check("pane_side_pref_restored", saved_side() in (before_side, "right"),
              "before=%s after=%s" % (before_side, saved_side()))

        # 本次注入的附件是运行时数据，验完清掉，别污染 users/（attach_remove 已经删掉的跳过）
        if new_att and new_att.exists():
            try:
                for f in new_att.iterdir():
                    f.unlink()
                new_att.rmdir()
            except OSError:
                pass

        for temp in (clean_doc, dirty_doc, fix_doc, *undo_docs, *anchor_docs,
                     *d20, *d21, *d22, *d23, *d24, *d25):
            try:
                temp.Close(SaveChanges=False)
            except Exception:
                pass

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
        print("Word 写批验收：失败 %d / %d" % (len(_failures), total))
        for name in _failures:
            print("  - " + name)
        return 1

    print("Word 写批验收：全部通过（%d 项）" % total)
    return 0


def read_log_tail(limit: int = 80) -> list[dict]:
    if not LOG.exists():
        return []

    lines = LOG.read_text(encoding="utf-8", errors="replace").splitlines()[-limit:]
    rows = []
    for line in lines:
        try:
            rows.append(json.loads(line))
        except json.JSONDecodeError:
            continue
    return rows


if __name__ == "__main__":
    sys.exit(main())
