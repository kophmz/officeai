# -*- coding: utf-8 -*-
"""Word Application.UndoRecord 独立 COM 探测（P1-附「撤销重判」证据，只读 + 临时文档）。

不碰任何用户文档：每个场景开一个**新文档**，跑完 Quit。
要验的「凭印象会写错」：
  * UndoRecord 在 Visible=False 的隐藏实例里能不能用（加载项跑在可见 Word 里）；
  * StartCustomRecord / EndCustomRecord 的调用形态与属性面（中文名 / 嵌套 / 只读穿插）；
  * 不打包时 3 个改动要几次 Undo（基线）；
  * 打包后**一次** doc.Undo() 是否把正文 + 格式 + 插段全部退回去（r2 §3 P1-附 判据）；
  * doc.Undo() / app.Undo() / app.Undo(1) 的差别；
  * 结构性改动（插表）能否一并退；再 Undo 一次会不会误退任务前的用户改动；
  * TrackRevisions 文档级开关切换会不会被记进撤销单元（ADR-041 的 try/finally 有冲突风险）。
"""
from __future__ import annotations

import pythoncom
import win32com.client as win32
import sys

sys.stdout.reconfigure(encoding="utf-8")

app = None


def show(label, fn):
    try:
        value = fn()
        print("  %-52s %s" % (label, value))
    except Exception as exc:
        print("  %-52s !! %s" % (label, str(exc)[:230]))


def newdoc():
    doc = app.Documents.Add()
    doc.Content.Text = "第一段\r第二段\r第三段"
    return doc


def snap(doc):
    """把段落文本 + 每段 Bold + 表格数揉成一个可比较的快照。"""
    paras = []
    for i in range(1, doc.Paragraphs.Count + 1):
        r = doc.Paragraphs(i).Range
        text = str(r.Text).replace("\r", "").replace("\x07", "")
        try:
            bold = str(r.Font.Bold)
        except Exception:
            bold = "?"
        paras.append((text, bold))
    try:
        tables = int(doc.Tables.Count)
    except Exception:
        tables = -1
    return (tuple(paras), tables)


def mutate(doc):
    """r2 判据的一次任务：改正文 + 改格式 + 插段。"""
    doc.Paragraphs(1).Range.Text = "改过的第一段\r"
    doc.Paragraphs(2).Range.Font.Bold = -1
    doc.Paragraphs(2).Range.InsertBefore("新插入的一段\r")


def close(doc):
    try:
        doc.Close(SaveChanges=False)
    except Exception:
        pass


def main():
    global app
    pythoncom.CoInitialize()
    try:
        app = win32.DispatchEx("Word.Application")
        app.Visible = False
        app.DisplayAlerts = 0
        print("Word", app.Version, "Visible =", app.Visible)

        # ── 1. 对象面 ──────────────────────────────────────────────
        print("\n=== 1. UndoRecord 对象面（隐藏实例） ===")
        ur = None
        show("app.UndoRecord 可取到", lambda: type(app.UndoRecord).__name__)
        try:
            ur = app.UndoRecord
        except Exception as exc:
            print("  !! 拿不到 UndoRecord:", exc)
        if ur is not None:
            show("CustomRecordLevel (初始)", lambda: ur.CustomRecordLevel)
            show("IsRecordingCustomRecord (初始)", lambda: ur.IsRecordingCustomRecord)
            d1 = newdoc()
            show("StartCustomRecord('探测单元') 返回", lambda: ur.StartCustomRecord("探测单元"))
            show("CustomRecordLevel (记录中)", lambda: ur.CustomRecordLevel)
            show("IsRecordingCustomRecord (记录中)", lambda: ur.IsRecordingCustomRecord)
            show("记录中改一段文字", lambda: d1.Paragraphs(1).Range.Text == "X\r" or d1.Paragraphs(1).Range.Text)
            show("穿插只读 Paragraphs.Count", lambda: d1.Paragraphs.Count)
            show("EndCustomRecord() 返回", lambda: ur.EndCustomRecord())
            show("CustomRecordLevel (结束后)", lambda: ur.CustomRecordLevel)
            show("IsRecordingCustomRecord (结束后)", lambda: ur.IsRecordingCustomRecord)
            close(d1)

            # 中文名 / 空名 / 嵌套
            d1b = newdoc()
            show("StartCustomRecord 中文名", lambda: ur.StartCustomRecord("OfficeAI 任务：改正文+格式+插段"))
            show("  嵌套再 Start 一次", lambda: ur.StartCustomRecord("内层"))
            show("  CustomRecordLevel (嵌套)", lambda: ur.CustomRecordLevel)
            show("  End 外层#1", lambda: ur.EndCustomRecord())
            show("  End 外层#2", lambda: ur.EndCustomRecord())
            show("  IsRecording (两次 End 后)", lambda: ur.IsRecordingCustomRecord)
            close(d1b)

        # ── 2. 基线：不打包 ────────────────────────────────────────
        print("\n=== 2. 基线：不打包，3 个改动要几次 Undo ===")
        d2 = newdoc()
        before2 = snap(d2)
        mutate(d2)
        after2 = snap(d2)
        print("  before =", before2)
        print("  after  =", after2)
        n = 0
        while n < 12:
            try:
                ret = d2.Undo()
                n += 1
                cur = snap(d2)
                print("  Undo #%d ret=%-5r -> %s" % (n, ret, cur))
                if cur == before2:
                    break
            except Exception as exc:
                print("  !! Undo 抛异常:", exc)
                break
        print("  结论：不打包需要 %d 次 Undo 才回到任务前" % n)
        close(d2)

        # ── 3. 打包后一次 Undo ─────────────────────────────────────
        print("\n=== 3. 打包：一次 doc.Undo() 是否全退（r2 判据） ===")
        d3 = newdoc()
        before3 = snap(d3)
        try:
            app.UndoRecord.StartCustomRecord("OfficeAI 任务探测")
            try:
                mutate(d3)
            finally:
                app.UndoRecord.EndCustomRecord()
        except Exception as exc:
            print("  !! 打包失败:", exc)
        after3 = snap(d3)
        print("  before =", before3)
        print("  after  =", after3)
        try:
            ret = d3.Undo()
            print("  doc.Undo() ret =", ret)
        except Exception as exc:
            print("  !! doc.Undo 失败:", exc)
        print("  一次 Undo 后 =", snap(d3))
        print("  >>> 是否回到任务前 =", snap(d3) == before3)
        # 再 Undo 一次：应该退到「建文档时写入初始内容」那个单元，而不是继续退掉任务前的用户改动
        try:
            d3.Undo()
            print("  再 Undo 一次后 =", snap(d3), "（应不再是 before，说明单元边界干净）")
        except Exception as exc:
            print("  再 Undo 一次失败:", exc)
        close(d3)

        # ── 4. app.Undo() / app.Undo(1) ────────────────────────────
        for label, undo_call in [
            ("app.Undo()", lambda d: app.Undo()),
            ("app.Undo(1)", lambda d: app.Undo(1)),
        ]:
            print("\n=== 4. %s 打包一次 ===" % label)
            d4 = newdoc()
            before4 = snap(d4)
            try:
                app.UndoRecord.StartCustomRecord("探测" + label)
                try:
                    mutate(d4)
                finally:
                    app.UndoRecord.EndCustomRecord()
                ret = undo_call(d4)
                print("  ret =", ret, " 一次后 =", snap(d4), " 全退 =", snap(d4) == before4)
            except Exception as exc:
                print("  !! 失败:", exc)
            close(d4)

        # ── 5. 结构性改动（插表）一并退 ────────────────────────────
        print("\n=== 5. 打包内含插表：一次 Undo 全退 ===")
        d5 = newdoc()
        before5 = snap(d5)
        try:
            app.UndoRecord.StartCustomRecord("OfficeAI 任务含插表")
            try:
                d5.Paragraphs(1).Range.Text = "改过的第一段\r"
                rng = d5.Content
                rng.Collapse(0)  # wdCollapseEnd
                d5.Tables.Add(rng, 2, 3)
            finally:
                app.UndoRecord.EndCustomRecord()
        except Exception as exc:
            print("  !! 打包/插表失败:", exc)
        print("  before =", before5)
        print("  after  =", snap(d5))
        try:
            d5.Undo()
            print("  一次 Undo 后 =", snap(d5), " 全退 =", snap(d5) == before5)
        except Exception as exc:
            print("  !! Undo 失败:", exc)
        close(d5)

        # ── 6. TrackRevisions 开关会不会进撤销单元 ─────────────────
        print("\n=== 6. 打包内切换 TrackRevisions（ADR-041 的 finally 风险） ===")
        d6 = newdoc()
        orig6 = d6.TrackRevisions
        print("  原始 TrackRevisions =", orig6)
        try:
            app.UndoRecord.StartCustomRecord("探测修订开关")
            try:
                d6.TrackRevisions = True
                d6.Paragraphs(1).Range.Text = "修订下改的第一段\r"
            finally:
                d6.TrackRevisions = orig6
                app.UndoRecord.EndCustomRecord()
        except Exception as exc:
            print("  !! 失败:", exc)
        print("  打包后 TrackRevisions =", d6.TrackRevisions, " 文本 =", snap(d6)[0][0][0])
        try:
            d6.Undo()
            print("  一次 Undo 后 TrackRevisions =", d6.TrackRevisions, " 文本 =", snap(d6)[0][0][0])
            print("  >>> 开关是否被 Undo 连带改回 =", d6.TrackRevisions != orig6)
        except Exception as exc:
            print("  !! Undo 失败:", exc)
        close(d6)

        # ── 7. Visible=True 时是否一致（加载项跑在可见 Word） ─────
        print("\n=== 7. 切到 Visible=True 再打包一次 ===")
        app.Visible = True
        d7 = newdoc()
        before7 = snap(d7)
        try:
            app.UndoRecord.StartCustomRecord("可见实例探测")
            try:
                mutate(d7)
            finally:
                app.UndoRecord.EndCustomRecord()
            d7.Undo()
            print("  一次 Undo 后 =", snap(d7), " 全退 =", snap(d7) == before7)
        except Exception as exc:
            print("  !! 失败:", exc)
        close(d7)
        app.Visible = False

        print("\n=== 探测结束 ===")
    finally:
        if app is not None:
            try:
                app.Quit(SaveChanges=0)
            except Exception as exc:
                print("Quit 异常:", exc)
        pythoncom.CoUninitialize()


if __name__ == "__main__":
    main()
