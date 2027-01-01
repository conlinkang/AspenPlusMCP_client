"""本地橋接層。

學生電腦上唯一會執行的東西。收到什麼做什麼，不做任何判斷 ——
不重試、不補單位、不驗證結果、不知道自己在做什麼。那些全是雲端的責任。

被逆向出來只會看到「怎麼讀寫 Aspen 的資料節點」，
那是查官方文件就能寫的東西，不是護城河。

必須用有 pywin32 的直譯器執行：D:\\Aspen_MCP\\.venv\\Scripts\\python.exe
規格見 bridge_spec.md，實測數據見 spike_conclusion.md。
"""
from __future__ import annotations

import glob
import io
import json
import os
import re
import subprocess
import sys
import tempfile
import threading
import time
from typing import Any

import win32com.client as win32


def _restore_folder_env() -> list:
    """把少掉的 CommonProgramFiles／ProgramFiles 類環境變數照登錄檔補回來；回傳補了哪些。

    回報 5e11／ab42（2026-11-15）：Codex 啟動 MCP 伺服器時只傳一部分環境變數，少了
    CommonProgramFiles。SQLOLEDB 在登錄檔裡的路徑是 %CommonProgramFiles%\\System\\Ole DB\\sqloledb.dll
    （REG_EXPAND_SZ），展開不了就「找不到提供者」；換 MSOLEDBSQL19 開得起來，第一個查詢又
    「類別未登錄」。實測：拿掉這個變數就完全重現，Aspen 本身照常（它走 DCOM、另一個行程）。
    只補「沒有」的，已經有的不動。os.environ 寫入會同步到行程的環境區塊，COM 展開路徑讀得到。
    """
    import winreg
    pairs = (("CommonProgramFiles", "CommonFilesDir"),
             ("CommonProgramFiles(x86)", "CommonFilesDir (x86)"),
             ("CommonProgramW6432", "CommonW6432Dir"),
             ("ProgramFiles", "ProgramFilesDir"),
             ("ProgramFiles(x86)", "ProgramFilesDir (x86)"),
             ("ProgramW6432", "ProgramW6432Dir"))
    done = []
    try:
        key = winreg.OpenKey(winreg.HKEY_LOCAL_MACHINE,
                             chr(92).join(("SOFTWARE", "Microsoft", "Windows", "CurrentVersion")))
    except OSError:
        return done
    with key:
        for name, value_name in pairs:
            if os.environ.get(name):
                continue
            try:
                value = winreg.QueryValueEx(key, value_name)[0]
            except OSError:
                continue
            if value:
                os.environ[name] = value
                done.append(name)
    return done


RESTORED_ENV = _restore_folder_env()


def _plain(value: Any) -> Any:
    """節點的值要能轉成 JSON 送出去。少數節點的值是一個 COM 物件（BatchSep 的 \\Data\\Blocks\\<名稱>\\Data），那種當成沒有值；
    以前整個回覆會變成「Object of type CDispatch is not JSON serializable」，連已經寫好的結果都看不到。"""
    if value is None or isinstance(value, (str, int, float, bool)):
        return value
    if isinstance(value, (list, tuple)):
        return [_plain(v) for v in value]
    return None if hasattr(value, "_oleobj_") or "IDispatch" in type(value).__name__ or "IUnknown" in type(value).__name__ else str(value)


class _Raw:
    """整棵讀的時候用的節點包裝，少走幾趟 COM。

    Aspen 是另一個行程，每次 COM 呼叫不管問什麼都要約 0.7 毫秒，整棵讀的時間就是「呼叫次數」。pywin32 的
    `for el in node.Elements` 每個子節點多花兩次呼叫（一次取一個、再要一次介面），沒有產生過型別快取的電腦
    每讀一個屬性還要先問一次名字的編號。這裡編號只問一次、子節點一次取兩百個；讀到的內容和原本的寫法逐節點
    相同（2026-12-31，dev/verify_subtree_same_live.py）。
    """
    __slots__ = ("o",)
    ids: dict = {}

    def __init__(self, obj):
        self.o = getattr(obj, "_oleobj_", obj)

    def _get(self, name, *args):
        code = _Raw.ids.get(name)
        if code is None:
            code = _Raw.ids[name] = self.o.GetIDsOfNames(name)
        return self.o.Invoke(code, 0, 2, True, *args)      # 2 = DISPATCH_PROPERTYGET

    Name = property(lambda self: self._get("Name"))
    Value = property(lambda self: self._get("Value"))
    Dimension = property(lambda self: self._get("Dimension"))
    UnitString = property(lambda self: self._get("UnitString"))

    def AttributeValue(self, code):
        return self._get("AttributeValue", code)

    def children(self) -> list:
        """子節點清單（_Raw）。葉節點沒有 Elements，會丟例外，由呼叫端先用 Dimension 避開。"""
        import pythoncom
        els = self._get("Elements")
        els = getattr(els, "_oleobj_", els)
        if "Count" not in _Raw.ids:
            _Raw.ids["Count"] = els.GetIDsOfNames("Count")
        n = els.Invoke(_Raw.ids["Count"], 0, 2, True)
        if not n:
            return []
        it = els.InvokeTypes(-4, 0, 2, (13, 10), ()).QueryInterface(pythoncom.IID_IEnumVARIANT)
        out: list = []
        while len(out) < n:
            got = it.Next(min(200, n - len(out)))
            if not got:
                break
            out.extend(got)
        return [_Raw(x) for x in out]


# 會增減物件、換檔案或讓別的程式碰模型的動作：做完之後記住的選項清單作廢
_STRUCTURE_OPS = {"open_file", "create_file", "close", "add_element", "remove_element", "row", "reinit", "app_prop", "ui_act"}


class BridgeError(Exception):
    def __init__(self, code: str, detail: str = ""):
        super().__init__("{}: {}".format(code, detail))
        self.code = code
        self.detail = detail


def _ok(data: Any = None) -> dict:
    return {"ok": True, "data": data, "error": None}


# history 檔裡代表「這次跑不起來」的字樣。抓這幾行回報給使用者，
# 比任何我們自己編的訊息都準確 —— 那是 Aspen 自己講的話。
_FATAL_MARKS = (
    "ERROR WHILE CHECKING INPUT SPECIFICATIONS",
    "SIMULATION PROGRAM CANNOT BE EXECUTED",
    "DUE TO PREVIOUS SEVERE ERROR",
    "SEVERE ERROR",
    "**  ERROR",
)


def _extract_errors(text: str, limit: int = 25) -> list:
    """從 history 檔挑出錯誤段落。抓到標記後連同後續幾行一起帶走 ——
    Aspen 的錯誤訊息是多行的，只抓標題那一行看不出原因。"""
    if not text:
        return []
    lines = text.splitlines()
    out, i = [], 0
    while i < len(lines) and len(out) < limit:
        if any(mark in lines[i].upper() for mark in _FATAL_MARKS):
            for line in lines[i:i + 8]:
                stripped = line.strip()
                if stripped and stripped not in out:
                    out.append(stripped)
            i += 8
            continue
        i += 1
    return out[:limit]


def _stamps(path: str) -> dict:
    """同名（不論副檔名）的檔案目前的修改時間。"""
    stem = os.path.splitext(path)[0]
    out = {}
    for p in glob.glob(stem + ".*"):
        try:
            out[os.path.basename(p)] = os.path.getmtime(p)
        except OSError:
            pass
    return out


def _written(before: dict, after: dict) -> list:
    """這次呼叫實際新增或改寫了哪些檔案。

    只看「同名檔案存不存在」是不夠的：先前存過一次 .bkp，之後匯出報表
    什麼都沒寫，卻因為那個 .bkp 還在而被當成匯出成功。
    比對前後的修改時間才問得出「這一次到底寫了什麼」。

    純粹陳述事實，不做判斷 —— 「沒寫出來代表要先跑模擬」是雲端的知識。
    """
    return sorted(name for name, ts in after.items()
                  if before.get(name) != ts)


# 有幾個錯誤碼在程式裡被丟出來的地方太多，逐一寫訊息一定會漏。實測結果
# 是呼叫端收到「NOT_CONNECTED: 」—— 一個冒號後面什麼都沒有，看不出要做
# 什麼。這裡給預設值，呼叫點自己有話講時不會被蓋掉。
_DEFAULT_DETAIL = {
    "NOT_CONNECTED": "No Aspen instance is connected. Open a file with "
                     "open_project first, or create a blank project with "
                     "new_project.",
}


def _err(code: str, detail: str = "") -> dict:
    text = str(detail)[:500]
    if not text.strip():
        text = _DEFAULT_DETAIL.get(code, text)
    return {"ok": False, "data": None,
            "error": {"code": code, "detail": text}}


def _db_error_text(exc: Exception) -> str:
    """ADO 錯誤只留來源、說明與 HRESULT；com_error 的 repr 很長，多個驅動串起來會被截掉。"""
    info = getattr(exc, "excepinfo", None)
    if info and len(info) > 5 and (info[1] or info[2]):
        return "{} - {} ({})".format(info[1] or "", str(info[2] or "").strip(), info[5])
    return repr(exc)[:200]


# ── 有沒有可以操作的桌面 ────────────────────────────────────────────
# UI 自動化（電解質精靈、經濟分析）要有一個真的在渲染的桌面。遠端連線
# 中斷、或畫面鎖住時，視窗還在、行程還活著，但 UIA 找不到任何控制項。
# 實測：這種狀態下精靈十次全敗，每次 5–51 秒，錯誤訊息只說「找不到某個
# 下拉選單」，完全沒有指向真正的原因。先問一句就能省掉這些。
def _interactive_desktop() -> tuple:
    """(能不能操作桌面, 說明)。查不出來就當作可以，不擋路。"""
    try:
        import ctypes
        user32 = ctypes.windll.user32
        # OpenInputDesktop 拿的是「目前正在接收輸入的那個桌面」。
        # session 被中斷或螢幕鎖住時，這裡就拿不到。
        handle = user32.OpenInputDesktop(0, False, 0x0001)  # DESKTOP_READOBJECTS
        if handle:
            user32.CloseDesktop(handle)
            return True, "ok"
        remote = bool(user32.GetSystemMetrics(0x1000))      # SM_REMOTESESSION
        return False, ("There is no usable desktop: this session is not "
                       "receiving input (the remote connection was "
                       "disconnected, or the screen is locked). UI "
                       "automation always fails in this state. Reconnect "
                       "the remote desktop, or unlock the screen "
                       "locally, then try again."
                       + (" (this was detected as a remote connection session)" if remote else ""))
    except Exception:
        return True, "could not be checked; assuming it is usable"


# 開檔最多試幾次、每次之間等多久。模組層級的常數，測試可以蓋掉。
_OPEN_ATTEMPTS = 3
_OPEN_PROCESSES = 2       # 載入失敗時最多換幾份全新的 Aspen 再試
_RETRY_SLEEP = 3.0

# 送出停止要求之後，最多等引擎幾秒才承認它沒停下來。
STOP_WAIT_S = 10.0


def _build_typelib(app) -> str | None:
    """把 early-bound 型別庫建起來（相當於手動跑 makepy）。

    WithEvents 要有型別庫才掛得上去。快取沒建、或被建壞的時候（這個專案
    遇過 0 byte 的損毀檔），會丟「This COM object can not automate the
    makepy process」。這不是橋接程式版本舊，重連 MCP 也不會變好 ——
    要真的去把型別庫生出來。成功回 None，失敗回原因。
    """
    try:
        from win32com.client import gencache
        gencache.EnsureDispatch(app)
        return None
    except Exception as exc:
        return repr(exc)[:200]


# ── 殘留的 Aspen 行程 ───────────────────────────────────────────────
# Aspen 掛掉、或這支程式被砍掉來不及關檔時，AspenPlus.exe 會留下來，
# 而且鎖著剛才那個 .bkp。下一次開檔就報「Unable to open file」，訊息
# 裡完全看不出原因 —— 使用者只能自己去工作管理員找。
def _aspen_pids() -> list:
    """目前機器上所有 AspenPlus.exe 的行程編號。查不到就回空清單。"""
    try:
        # 不用 text=True：tasklist 的輸出是主控台編碼（中文 Windows 是
        # cp950），學生若設了 PYTHONUTF8=1 就會在讀取執行緒裡炸
        # UnicodeDecodeError，然後這裡回空清單 —— 「沒有殘留行程」變成假話。
        # 行程編號是 ASCII，用 replace 解碼就夠。
        out = subprocess.run(
            ["tasklist", "/FI", "IMAGENAME eq AspenPlus.exe", "/NH", "/FO",
             "CSV"], capture_output=True, timeout=15)
    except Exception:
        return []
    pids = []
    text = (out.stdout or b"").decode("utf-8", errors="replace")
    for line in text.splitlines():
        parts = [p.strip('"') for p in line.split('","')]
        if len(parts) >= 2 and parts[0].lower().startswith("aspenplus"):
            try:
                pids.append(int(parts[1]))
            except ValueError:
                pass
    return pids


def _same_run(a: str, b: str) -> bool:
    """兩個檔是不是同一組 Aspen 工作檔：同一個資料夾、同一個主檔名。"""
    def key(p: str) -> str:
        return os.path.normcase(os.path.splitext(os.path.abspath(p))[0])
    return key(a) == key(b)


def _locked_by(path: str) -> str | None:
    """檔案被別的行程開著就回一句說明，沒有就回 None。

    Windows 下 Aspen 開著的 .bkp 會被獨佔；最常見的兇手是殘留的
    AspenPlus.exe。試著以寫入模式開一下，開不了就是被鎖。
    """
    if not os.path.exists(path):
        return None
    try:
        with open(path, "r+b"):
            return None
    except PermissionError:
        others = _aspen_pids()
        tail = (" There are still {} AspenPlus.exe processes running (PID {}); they are most likely the cause."
                .format(len(others), ", ".join(str(p) for p in others))
                if others else "")
        return "The file is open in another program and cannot be written: {}.{}".format(path, tail)
    except OSError:
        return None


def _pid_alive(pid: int) -> bool:
    return pid in _aspen_pids()


def _fault_window(pid: int) -> bool:
    """這個行程是不是開著「An unexpected error has occurred」加傾印檔名的當機視窗。"""
    import win32gui
    import win32process
    found = []

    def child(hwnd, _):
        text = win32gui.GetWindowText(hwnd)
        if "An unexpected error has occurred" in text and "ProcessDump" in text:
            found.append(hwnd)
        return True

    def top(hwnd, _):
        try:
            if win32gui.GetClassName(hwnd) == "#32770" and win32process.GetWindowThreadProcessId(hwnd)[1] == pid:
                win32gui.EnumChildWindows(hwnd, child, None)
        except Exception:
            pass
        return True

    win32gui.EnumWindows(top, None)
    return bool(found)


def _excel_notice() -> bool:
    """Aspen 為了 Calculator 的活頁簿自己叫出來的 Excel，停在「Microsoft has blocked macros from running」安全性通知時，按「停用巨集」。

    那個視窗不關，模擬永遠不會結束（2027-01-01 範例 bioethanol_from_corn、ammonia 各等了 13 分鐘；之後每個要用 Excel 的模型都變成
    THERE WAS A PROBLEM STARTING OR RUNNING EXCEL）。停用巨集是 Windows 本來就要的結果，儲存格的公式照算。
    只按由程式啟動（命令列有 -Embedding）的 Excel；使用者自己開的不碰，也不按其他按鈕。回傳 True 表示停用了巨集。
    """
    import win32gui
    import win32process
    found = []

    def top(hwnd, _):
        try:
            if win32gui.IsWindowVisible(hwnd) and win32gui.GetClassName(hwnd) == "NUIDialog":
                found.append((hwnd, win32process.GetWindowThreadProcessId(hwnd)[1]))
        except Exception:
            pass
        return True

    win32gui.EnumWindows(top, None)
    if not found:
        return False
    import pythoncom
    pythoncom.CoInitialize()
    wmi = win32.GetObject("winmgmts:")
    import uiautomation as auto
    with auto.UIAutomationInitializerInThread():
        for hwnd, pid in found:
            line = " ".join(str(q.CommandLine) for q in wmi.ExecQuery(
                "SELECT CommandLine FROM Win32_Process WHERE Name='EXCEL.EXE' AND ProcessId={}".format(pid)))
            if "-embedding" not in line.lower():
                continue
            seen = [c for c, _ in auto.WalkControl(auto.ControlFromHandle(hwnd), maxDepth=12)]
            # 「正在等候其他應用程式完成 OLE 動作」：別的程式佔用同一份 Excel 時出現，按確定只是繼續等
            waiting = any(c.ControlTypeName == "TextControl" and "OLE" in c.Name for c in seen)
            for ctrl in seen:
                if ctrl.ControlTypeName != "ButtonControl":
                    continue
                if ctrl.Name in ("Disable Macros", "停用巨集", "禁用宏"):
                    ctrl.GetInvokePattern().Invoke()
                    return True
                if waiting and ctrl.Name in ("OK", "確定", "确定"):
                    ctrl.GetInvokePattern().Invoke()
                    break
    return False


def _workbook_store(path: str, name: str, handle: int, board: str) -> None:
    """把一個 Excel 檔放進模型旁邊的 .apmbd（Aspen 的複合文件），給 Calculator 用。

    結構（從 V14 範例的 .apmbd 讀出來，2027-01-01 自己寫的檔 Aspen 開得起來、算得出來）：CalcExcel<資料夾>、每個活頁簿一個以編號命名的
    資料夾，裡面是內嵌的 Excel 文件（.xlsx 是 Package 資料流，.xls 是原檔的內容照搬）；CONTENTS 依序記 [名稱長度][名稱＋0][HANDLE][資料夾編號]。
    """
    import struct

    import pythoncom
    from win32com import storagecon as sc
    both = sc.STGM_READWRITE | sc.STGM_SHARE_EXCLUSIVE
    make = both | sc.STGM_CREATE
    kind = os.path.splitext(path)[1].lower()
    if os.path.isfile(board):
        root = pythoncom.StgOpenStorage(board, None, both, None, 0)
    else:
        root = pythoncom.StgCreateDocfile(board, make, 0)
        root.SetClass("{BE0E1CA1-BCFD-11D2-823A-00C04F6E771B}")
    inside = {e[0] for e in _storage_items(root)}
    if "PFSEmbedding" not in inside:
        root.CreateStorage("PFSEmbedding", make, 0, 0).CreateStorage("Root", make, 0, 0)
    calc = root.OpenStorage("CalcExcel", None, both, None, 0) if "CalcExcel" in inside else root.CreateStorage("CalcExcel", make, 0, 0)
    rows = []
    if "CONTENTS" in {e[0] for e in _storage_items(calc)}:
        raw = calc.OpenStream("CONTENTS", None, both, 0).Read(1 << 20)
        at = 0
        while at + 4 <= len(raw):
            n = struct.unpack_from("<I", raw, at)[0]
            rows.append([raw[at + 4:at + 3 + n].decode("mbcs", "replace"), *struct.unpack_from("<II", raw, at + 4 + n)])
            at += 12 + n
    old = next((q for q in rows if q[0].upper() == name.upper()), None)
    folder = old[2] if old else max([q[2] for q in rows] or [0]) + 1
    if str(folder) in {e[0] for e in _storage_items(calc)}:
        calc.DestroyElement(str(folder))
    box = calc.CreateStorage(str(folder), make, 0, 0)
    if kind == ".xls":
        pythoncom.StgOpenStorage(path, None, sc.STGM_READ | sc.STGM_SHARE_EXCLUSIVE, None, 0).CopyTo([], None, box)
        clsid, label, form, prog = "{00020820-0000-0000-C000-000000000046}", "Microsoft Excel 2003 Worksheet", "Biff8", "Excel.Sheet.8"
    else:
        with open(path, "rb") as f:
            box.CreateStream("Package", make, 0, 0).Write(f.read())
        clsid, label, form, prog = (
            ("{00020832-0000-0000-C000-000000000046}", "Microsoft Excel Worksheet (code)", "ExcelML12", "Excel.SheetMacroEnabled.12")
            if kind == ".xlsm" else
            ("{00020830-0000-0000-C000-000000000046}", "Microsoft Excel Worksheet", "ExcelML12", "Excel.Sheet.12"))
    import pywintypes
    box.SetClass(clsid)
    text = b"".join(struct.pack("<I", len(x) + 1) + x.encode("ascii") + b"\0" for x in (label, form, prog))
    have = {e[0] for e in _storage_items(box)}
    if "\x01CompObj" in have:
        box.DestroyElement("\x01CompObj")
    box.CreateStream("\x01CompObj", make, 0, 0).Write(
        bytes.fromhex("0100feff030a0000ffffffff") + bytes(pywintypes.IID(clsid)) + text + bytes.fromhex("f439b271") + bytes(12))
    if "\x01Ole" not in have:
        box.CreateStream("\x01Ole", make, 0, 0).Write(bytes.fromhex("0100000200000000") + bytes(12))
    if old:
        old[1] = handle
    else:
        rows.append([name, handle, folder])
    calc.CreateStream("CONTENTS", make, 0, 0).Write(
        b"".join(struct.pack("<I", len(q[0]) + 1) + q[0].encode("ascii") + b"\0" + struct.pack("<II", q[1], q[2]) for q in rows))
    for one in (box, calc, root):
        one.Commit(0)


def _storage_items(storage) -> list:
    found, listing = [], storage.EnumElements()
    while True:
        one = listing.Next(1)
        if not one:
            return found
        found.append(one[0])


def _with_excel(work, wait: float = 5.0) -> None:
    """在另一條執行緒對正在跑的 Excel 做 work(excel)；沒有就什麼都不做。Excel 沒回應時最多等 wait 秒，不拖住這邊。"""
    def body():
        import pythoncom
        pythoncom.CoInitialize()
        try:
            work(win32.GetActiveObject("Excel.Application"))      # 沒有在跑就丟例外
        except Exception:
            pass
        finally:
            pythoncom.CoUninitialize()

    thread = threading.Thread(target=body, daemon=True)
    thread.start()
    thread.join(wait)


def _excel_books() -> set:
    """Excel 裡現在有哪些活頁簿。"""
    names: set = set()
    _with_excel(lambda excel: names.update(str(w.Name) for w in excel.Workbooks))
    return names


_EXCEL_NOTE = "aspen_mcp_excel_{}.json"     # 暫存資料夾裡的記錄：哪一份 Aspen（行程編號）要用哪個模型的活頁簿


def _has_workbook(model: str | None) -> bool:
    """這個模型有沒有內嵌的活頁簿：.bkp 旁邊的 .apmbd，或 .apwz 裡面的。"""
    stem, ext = os.path.splitext(model or "")
    if os.path.isfile(stem + ".apmbd"):
        return True
    if ext.lower() != ".apwz":
        return False
    import zipfile
    try:
        with zipfile.ZipFile(model) as box:
            return any(n.lower().endswith(".apmbd") for n in box.namelist())
    except (OSError, zipfile.BadZipFile):
        return False


def _note_excel(pid: int | None, model: str | None) -> None:
    """執行之前記下「這份 Aspen 會叫出這個模型的活頁簿」（名字是「Worksheet in <模型>」）和當時已經有的。這支程式自己也可能被結束，
    所以寫在檔案裡。執行中不能去問 Excel：它正在啟動時被別人連上又放開就會自己結束，Aspen 那邊變成 CO_E_SERVER_EXEC_FAILURE
    （2027-01-01 Membrane1 實測）。"""
    if not pid or not _has_workbook(model):
        return
    stem = ("Worksheet in " + os.path.splitext(os.path.basename(model))[0]).lower()
    path = os.path.join(tempfile.gettempdir(), _EXCEL_NOTE.format(pid))
    try:
        notes = json.load(open(path, encoding="utf-8")) if os.path.exists(path) else {}
        if stem not in notes:
            notes[stem] = sorted(n for n in _excel_books() if n.lower().startswith(stem))
            with open(path, "w", encoding="utf-8") as fh:
                json.dump(notes, fh, ensure_ascii=False)
    except (OSError, ValueError):
        pass


def _tidy_excel() -> list:
    """已經不在的 Aspen 留在 Excel 裡的活頁簿，收掉；回收掉的名字。

    Aspen 不正常結束（當掉、被結束行程）時，Calculator 的活頁簿會留在它叫出來的 Excel 裡，之後所有模型共用那一份 Excel：
    2027-01-01 範例 CMR+ 的計算區塊因此停在 OLE error 0xe06d7363，或一直不結束，換一個模型也一樣；收掉就正常。
    只關自己記錄過的模型的（_note_excel），當時就有的、還開著的 Aspen 也在用的不碰；不存檔；一本都不剩、畫面上又看不見才結束 Excel。"""
    done: list = []
    notes = glob.glob(os.path.join(tempfile.gettempdir(), _EXCEL_NOTE.format("*")))
    if not notes:
        return done
    alive = set(_aspen_pids())
    gone, busy, mine = [], set(), {}
    for note in notes:
        try:
            held = json.load(open(note, encoding="utf-8"))
        except (OSError, ValueError):
            held = {}
        if int(re.sub(r"\D", "", os.path.basename(note)) or 0) in alive:
            busy.update(held)
        else:
            gone.append(note)
            mine.update(held)

    def leftover(name):
        return any(name.lower().startswith(stem) and name not in before for stem, before in mine.items()) \
            and not any(name.lower().startswith(stem) for stem in busy)

    def work(excel):
        for book in [w for w in excel.Workbooks if leftover(str(w.Name))]:
            name = str(book.Name)
            book.Close(False)
            done.append(name)
        if done and not excel.Workbooks.Count and not excel.Visible:
            excel.Quit()

    if mine:
        _with_excel(work)
    for note in gone:
        try:
            os.remove(note)
        except OSError:
            pass
    return done


def _kill_pid(pid: int) -> None:
    try:
        subprocess.run(["taskkill", "/F", "/PID", str(pid)],
                       capture_output=True, timeout=15)
    except Exception:
        pass


# Control Panel 訊息最多留這麼多行。一次長模擬可能吐上萬行，全留著會把
# 記憶體和回傳都撐爆；真正有用的是最後那一段和「TERMINAL ERROR」那幾行。
CP_MAX_LINES = 4000


class _ControlPanelEvents:
    """接 Aspen 的 OnControlPanelMessage 事件，把每一行收進 sink。

    WithEvents 會自己 new 這個類別（不能帶參數），所以 sink 事後才掛上去。
    收到的是 Aspen 在 Control Panel 視窗裡講的原話 —— 「NO COMPONENTS HAVE
    BEEN DEFINED」「SIMULATION WILL NOT BE EXECUTED」這種。這些話**不會**
    出現在 Run-Status 節點或 history 檔裡：輸入被拒絕時 Aspen 連 Run-Status
    都不建，事後去讀什麼都讀不到。只有事件當下接住才拿得到。
    """

    def __init__(self):
        self.sink = None

    def OnControlPanelMessage(self, clear, msg):
        sink = self.sink
        if sink is None:
            return
        try:
            if clear:
                sink.append("[CONTROL PANEL CLEARED]")
            if msg is not None:
                text = str(msg).rstrip()
                if text.strip():
                    sink.append(text)
            if len(sink) > CP_MAX_LINES:
                del sink[:len(sink) - CP_MAX_LINES]
        except Exception:
            pass


# ── 自動操作中的提示橫幅 ────────────────────────────────────────────
# UI 自動化會真的移動滑鼠、點按鈕。學生這時候碰滑鼠，點擊就會落到別的
# 地方，工具失敗而且看不出原因。所以只要在做 UI 動作，就在畫面下方顯示
# 一條提示。
#
# 這條橫幅本身不能干擾自動化，所以：
#   * 滑鼠可以穿透（WS_EX_TRANSPARENT + HTTRANSPARENT）—— 有些點擊是用
#     螢幕座標點的，擋到就會點在橫幅上
#   * 不搶焦點（WS_EX_NOACTIVATE）—— 焦點被拉走，送鍵會打到錯的視窗
#   * 標題不含 Aspen Plus／Excel —— 工具是用標題找視窗的
#   * 放畫面下方 —— Aspen 的功能區按鈕在上方
#   * 自己出任何錯都吞掉，絕不影響 bridge 本身
# 設環境變數 ASPEN_MCP_BANNER=0 可以關掉。
BANNER_TEXT = ("Aspen MCP is controlling the screen — "
               "please do not touch the mouse or keyboard")
BANNER_TITLE = "MCP automation notice"
BANNER_CLASS = "AspenMcpUiBanner"
BANNER_IDLE_S = 6.0          # 流程裡常停 3 秒；太短會一閃一閃
_UI_OPS = ("ui_find", "ui_wait", "ui_act", "ui_tree", "ui_modal_dialogs")


class _UiBanner:
    WM_APP_SHOW = 0x8000 + 1
    WM_APP_HIDE = 0x8000 + 2

    def __init__(self):
        self._lock = threading.Lock()
        self._thread = None
        self._ready = threading.Event()
        self._hwnd = None
        self._last = 0.0
        self._failed = False
        self._brush = None
        self._wndproc_ref = None     # 留住參照，避免被回收

    @staticmethod
    def disabled() -> bool:
        return os.environ.get("ASPEN_MCP_BANNER", "1").strip() == "0"

    def touch(self) -> None:
        """有 UI 動作：顯示橫幅（已顯示就延長）。"""
        if self.disabled() or self._failed:
            return
        try:
            self._last = time.monotonic()
            if self._thread is None:
                with self._lock:
                    if self._thread is None:
                        self._thread = threading.Thread(
                            target=self._run, name="ui-banner", daemon=True)
                        self._thread.start()
                self._ready.wait(3.0)
            if self._hwnd:
                import win32gui
                win32gui.PostMessage(self._hwnd, self.WM_APP_SHOW, 0, 0)
        except Exception:
            pass

    def hide(self) -> None:
        try:
            if self._hwnd:
                import win32gui
                win32gui.PostMessage(self._hwnd, self.WM_APP_HIDE, 0, 0)
        except Exception:
            pass

    def _run(self) -> None:
        try:
            import ctypes
            import win32api
            import win32con
            import win32gui

            hinst = win32api.GetModuleHandle(None)
            wc = win32gui.WNDCLASS()
            wc.lpszClassName = BANNER_CLASS
            wc.hInstance = hinst
            wc.lpfnWndProc = self._wndproc
            # 背景自己在 WM_PAINT 填：pywin32 的 WNDCLASS 不吃 CreateSolidBrush
            # 回傳的物件，類別筆刷實測是 0，背景根本沒畫，白字就看不見了。
            self._brush = win32gui.CreateSolidBrush(win32api.RGB(170, 30, 30))
            self._wndproc_ref = wc.lpfnWndProc
            try:
                win32gui.RegisterClass(wc)
            except win32gui.error:
                pass                  # 同一個行程裡已經註冊過

            monitor = win32api.MonitorFromPoint((0, 0), 1)   # 主螢幕
            left, top, right, bottom = win32api.GetMonitorInfo(monitor)["Work"]
            width = min(980, right - left - 40)
            height = 46
            x = left + (right - left - width) // 2
            y = bottom - height - 20

            ex = (win32con.WS_EX_TOPMOST | win32con.WS_EX_LAYERED
                  | win32con.WS_EX_TRANSPARENT | win32con.WS_EX_TOOLWINDOW
                  | 0x08000000)          # WS_EX_NOACTIVATE
            hwnd = win32gui.CreateWindowEx(ex, BANNER_CLASS, BANNER_TITLE,
                                           win32con.WS_POPUP, x, y, width, height,
                                           0, 0, hinst, None)
            win32gui.SetLayeredWindowAttributes(hwnd, 0, 230, win32con.LWA_ALPHA)
            ctypes.windll.user32.SetTimer(hwnd, 1, 500, None)
            self._hwnd = hwnd
            self._ready.set()
            win32gui.PumpMessages()
        except Exception:
            self._failed = True
            self._ready.set()

    def _wndproc(self, hwnd, msg, wparam, lparam):
        import win32con
        import win32gui
        try:
            if msg == self.WM_APP_SHOW:
                if not win32gui.IsWindowVisible(hwnd):
                    win32gui.ShowWindow(hwnd, win32con.SW_SHOWNOACTIVATE)
                win32gui.SetWindowPos(hwnd, win32con.HWND_TOPMOST, 0, 0, 0, 0,
                                      win32con.SWP_NOMOVE | win32con.SWP_NOSIZE
                                      | win32con.SWP_NOACTIVATE)
                return 0
            if msg == self.WM_APP_HIDE:
                win32gui.ShowWindow(hwnd, win32con.SW_HIDE)
                return 0
            if msg == win32con.WM_TIMER:
                if win32gui.IsWindowVisible(hwnd) and \
                        time.monotonic() - self._last > BANNER_IDLE_S:
                    win32gui.ShowWindow(hwnd, win32con.SW_HIDE)
                return 0
            if msg == win32con.WM_NCHITTEST:
                return -1                # HTTRANSPARENT：點擊穿透到下面的視窗
            if msg == win32con.WM_MOUSEACTIVATE:
                return 3                 # MA_NOACTIVATE
            if msg == win32con.WM_ERASEBKGND:
                return 1                 # 背景在 WM_PAINT 裡填
            if msg == win32con.WM_PAINT:
                import win32api
                hdc, ps = win32gui.BeginPaint(hwnd)
                try:
                    win32gui.FillRect(hdc, win32gui.GetClientRect(hwnd), self._brush)
                    lf = win32gui.LOGFONT()
                    lf.lfHeight = -20
                    lf.lfWeight = 700
                    lf.lfFaceName = "Segoe UI"
                    font = win32gui.CreateFontIndirect(lf)
                    old = win32gui.SelectObject(hdc, font)
                    win32gui.SetBkMode(hdc, win32con.TRANSPARENT)
                    win32gui.SetTextColor(hdc, win32api.RGB(255, 255, 255))
                    rect = win32gui.GetClientRect(hwnd)
                    win32gui.DrawText(hdc, BANNER_TEXT, -1, rect,
                                      win32con.DT_CENTER | win32con.DT_VCENTER
                                      | win32con.DT_SINGLELINE)
                    win32gui.SelectObject(hdc, old)
                    win32gui.DeleteObject(font)
                finally:
                    win32gui.EndPaint(hwnd, ps)
                return 0
            if msg == win32con.WM_DESTROY:
                win32gui.PostQuitMessage(0)
                return 0
        except Exception:
            pass
        return win32gui.DefWindowProc(hwnd, msg, wparam, lparam)


_BANNER = _UiBanner()


def _sweep_failed_open(path: str, folder: str, before: set) -> list:
    """開不成的 .inp 留下的 _<四碼><三字>.inm／.appdf：只刪確定是這次開檔產生的。

    別的 Aspen 可能正好在同一個資料夾工作，所以光看檔名不夠：.inm 是 Aspen 複製一份要開的 .inp，內容一模一樣才算；
    同名的 .appdf 是空的才刪。其他一律不動。
    """
    gone = []
    try:
        with open(path, "rb") as fh:
            source = fh.read()
        for name in sorted(set(os.listdir(folder)) - before):
            if not re.match(r"^_\d{4}[a-z]{3}\.inm$", name, re.I):
                continue
            copy = os.path.join(folder, name)
            with open(copy, "rb") as fh:
                if fh.read() != source:
                    continue
            empty = copy[:-4] + ".appdf"
            for one in ([empty] if os.path.isfile(empty) and os.path.getsize(empty) == 0 else []) + [copy]:
                for _ in range(12):             # 剛收掉的 Aspen 還沒放手：最多等 3 秒
                    try:
                        os.remove(one)
                        gone.append(os.path.basename(one))
                        break
                    except OSError:
                        time.sleep(0.25)
    except OSError:
        pass
    return gone


class Bridge:
    """20 個通用動作。不含業務邏輯。"""

    def __init__(self) -> None:
        self.app = None
        self._ui_cache: dict = {}      # 控制項 handle 表（快取，非邏輯）
        self._run_started: float | None = None
        self._run_done: threading.Event | None = None
        self._run_error: str | None = None
        self._path: str | None = None      # 目前開著的檔，用來找 history 檔
        self._pid: int | None = None       # 自己這一份 Aspen 的行程編號
        self._progid = "Apwn.Document"     # 這一份是用哪個 ProgID 開的，換一份時照用
        self._cp_messages: list = []        # 這一次執行的 Control Panel 原話
        self._cp_handler = None             # WithEvents 的事件物件，跑完就放掉
        self._cp_capture: str = "not_started"
        self.op_count = 0
        self._in_call: float | None = None          # 進行中的呼叫從什麼時候開始（_guard_loop 看）
        self._guard: threading.Thread | None = None
        self._excel_macros_off = False               # 這次執行按掉過 Excel 的巨集封鎖通知（_excel_notice）
        self._long_options: dict = {}

    # ══ 連線與檔案 ══════════════════════════════════════════════════
    def connect(self, version: str | None = None) -> dict:
        """已經連著就直接沿用，不重新 Dispatch。

        open_project 的開檔順序每次都會送一次 connect（ELECTROLYTE 精靈
        的流程還會連續開好幾次檔，確保 UI 自動化拿到真實檔名）。
        Dispatch() 不是「接上既有那個」，是「生一個新的」—— 沒有這道
        存活檢查，每次 open_project 都會多開一個 AspenPlus.exe，
        舊的那個（可能剛被精靈改過、還沒存檔）就變成孤兒程序：
        使用者在畫面上看到的是舊的，這裡讀到的卻是重新從磁碟載入的新的。
        """
        if self.app is not None:
            try:
                self.app.Visible  # noqa: B018  # 純粹用來確認 COM 物件還活著
                return _ok({"progid": "reused"})
            except Exception:
                self.app = None    # 舊的死了，才真的需要開新的
        # 沒指定版本就沿用這個橋接層上一次用的：換一份 Aspen（開檔、新建時
        # 都會）不該順便換了版本。
        progid = "Apwn.Document.{}.0".format(version) if version else self._progid
        try:
            try:
                self.app = win32.Dispatch(progid)
            except Exception as exc:
                if getattr(exc, "hresult", None) not in (-2146959355, -2147023170):
                    raise
                time.sleep(_RETRY_SLEEP)        # 電腦忙的時候 Aspen 來不及起來（CO_E_SERVER_EXEC_FAILURE）：再試一次就好（2027-01-01）
                self.app = win32.Dispatch(progid)
            self._progid = progid
            # 記下行程編號。關檔時要確認這一份真的結束了，開檔失敗時也
            # 要能把「別人留下的」和「自己這一份」分開講。
            try:
                self._pid = int(self.app.ProcessId)
            except Exception:
                self._pid = None
            return _ok({"progid": progid, "pid": self._pid})
        except Exception as exc:
            return _err("COM_ERROR", repr(exc))

    def create_file(self) -> dict:
        """開一個空白模型（File → New）。

        InitNew2() 只在這一份 Aspen 還沒開過模型時有用。已經開著模型再叫
        它，實測丟 com_error 2001「Unexpected Error」—— 舊 MCP 把這個
        例外吞掉回 False，呼叫端沒檢查，於是「新專案」其實是原來那個
        模型繼續用，後面加的元件、反應全疊在舊模型上。而 app.Close() 只會
        把 COM 連線切斷、行程留著（實測），也救不回來。

        唯一可靠的做法是換一份新的 Aspen：關掉自己這一份（close() 會確認
        行程真的結束）、再 Dispatch 一份，然後 InitNew2。回傳裡講清楚有
        沒有換過行程、前一個模型的路徑是什麼 —— 那個模型是連存都沒存就
        關掉的，雲端要把這件事告訴使用者。
        """
        if self.app is None:
            return _err("NOT_CONNECTED")
        try:
            self.app.InitNew2()
            self._path = None
            return _ok({"recycled": False, "pid": self._pid})
        except Exception as first:
            previous_path, old_pid = self._path, self._pid
            closed = self.close()
            reconnected = self.connect()
            if not reconnected.get("ok"):
                return _err("COM_ERROR",
                            "InitNew2 failed ({}), and restarting Aspen also failed: {}".format(
                                repr(first), reconnected.get("error")))
            try:
                self.app.InitNew2()
            except Exception as second:
                return _err("COM_ERROR", "InitNew2 still failed after starting a new Aspen instance: {}".format(repr(second)))
            self._path = None
            return _ok({"recycled": True, "pid": self._pid, "previous_pid": old_pid,
                        "previous_path": previous_path,
                        "previous_had_to_force_close": (closed.get("data") or {}).get("had_to_force_close")})

    def open_file(self, path: str, mode: str = "archive") -> dict:
        """開檔，見 _open_file。開不成的 .inp 會在它的資料夾留下工作檔，這裡收掉（回報 c142：同一個資料夾堆了很多 _xxxx.*）。"""
        folder = os.path.dirname(os.path.abspath(path))
        try:
            before = set(os.listdir(folder)) if str(path).lower().endswith(".inp") else None
        except OSError:
            before = None
        out = self._open_file(path, mode)
        if before is not None and not out.get("ok"):
            _sweep_failed_open(path, folder, before)
        return out

    def _open_file(self, path: str, mode: str = "archive") -> dict:
        """開檔。mode 決定用哪個 COM 方法，由雲端指定，橋接層不替它選。

        archive → InitFromArchive，用於 .bkp/.apw 壓縮檔
        file    → InitFromFile2，用於 .apwz 等

        兩者不等價：實測 InitFromFile2 開同一個 .bkp 後，部分字串欄位
        （例如物流的 LSSOURCE）讀回 None，而 InitFromArchive 讀回空字串。
        這種差異不會報錯，只會讓資料悄悄變樣，所以必須明確指定。

        這一份 Aspen 已經有文件時不能直接載入（見 _open_replacing）：會在
        另一份 Aspen 上開，回傳多一個 replaced，講明換掉了哪一個行程、
        哪一個檔。那時的失敗用兩個專用的錯誤碼分開：
            OPEN_FAILED_MODEL_KEPT    新檔沒開成，原本的模型還在
            OPEN_FAILED_MODEL_CLOSED  新檔沒開成，原本的模型也已經關了
        """
        if self.app is None:
            return _err("NOT_CONNECTED", "connect first")
        loader = {"archive": "InitFromArchive", "file": "InitFromFile2"}.get(mode)
        if loader is None:
            return _err("BAD_ARG", "mode must be archive or file")
        if not os.path.isfile(path):
            folder = os.path.dirname(os.path.abspath(path))
            hint = ("the folder does not exist either" if not os.path.isdir(folder) else
                    "the folder exists, but there is no file with this name (case and the .bkp/.apw/.apwz extension must match)")
            return _err("FILE_NOT_FOUND",
                        self._open_failure("File not found: {} ({})".format(path, hint)))
        if self._holds_document(self.app):
            return self._open_replacing(path, loader)
        attempts, last = self._load(self.app, loader, path)
        if last is None:
            self._path = path
            data = {"path": path, "loader": loader}
            if attempts > 1:
                data["attempts"] = attempts
            return _ok(data)
        detail = self._open_failure(repr(last))
        if not self._holds_document(self.app):
            # 這一份還是乾淨的（檔案被鎖之類，Aspen 連文件都沒建）：照舊回報。
            return _err("COM_ERROR", "{} (retried {} times)".format(detail, attempts))
        # 載入失敗把這一份 Aspen 用掉了：實測一個讀不進去的 .inp 失敗之後，樹
        # 已經在了（留下讀到一半的文件），同一份 Aspen 接著開好的 .bkp 一樣回
        # 2041。留著它，後面每一次開檔都會失敗，list_model 還會把那個半成品
        # 當成模型回報。所以收掉，在新的一份上再試；再不行就留一份乾淨的。
        self.close()
        app, pid, again, tried = self._load_on_new_aspen(loader, path)
        if app is not None:
            self.app, self._pid, self._path = app, pid, path
            return _ok({"path": path, "loader": loader, "attempts": attempts + tried})
        self.connect()
        return _err("COM_ERROR",
                    "{}; trying {} more times in a fresh Aspen instance gave the same result: {}. No model is loaded now"
                    .format(detail, tried, again))

    @staticmethod
    def _holds_document(app) -> bool:
        """這一份 Aspen 是不是已經有文件了（新建、開檔，或載入到一半失敗）。

        實測：剛 Dispatch、還沒載入任何東西時，碰 Tree 會丟 2002；一旦載入過
        （成功或失敗），樹的 Data 節點就找得到。
        """
        if app is None:
            return False
        try:
            return app.Tree.FindNode("\\Data") is not None
        except Exception:
            return False

    @staticmethod
    def _load(app, loader: str, path: str) -> tuple:
        """把檔案載入一份**還沒有文件**的 Aspen。回 (試了幾次, 最後的例外或 None)。

        開檔會間歇性失敗（「Unable to open file」2041），同一個檔案等幾秒
        再開就成功。檔案存在性已經確認過，剩下的是 Aspen 自己還沒準備好，
        所以這一層自己重試，並回報試了幾次，免得真的壞掉時被重試遮住。

        但只有在這一份 Aspen 還乾淨的時候才值得在原地重試。失敗的那一次
        如果已經留下文件，這個物件就不收第二次載入了（見 _open_replacing），
        再試只是白等 —— 那種情況由呼叫端換一份 Aspen。
        """
        last = None
        attempt = 0
        _tidy_excel()           # 上一次不正常結束時留下的活頁簿
        for attempt in range(1, _OPEN_ATTEMPTS + 1):
            try:
                getattr(app, loader)(path)
                return attempt, None
            except Exception as exc:
                last = exc
                if Bridge._holds_document(app):
                    break
                if attempt < _OPEN_ATTEMPTS:
                    time.sleep(_RETRY_SLEEP)
        return attempt, last

    def _load_on_new_aspen(self, loader: str, path: str) -> tuple:
        """在全新的 Aspen 上載入。回 (app, pid, 失敗原因或 None, 用了幾份 Aspen)。

        失敗時 app 是 None，試過的那幾份都已經收掉。重試是換一份新的再試，
        不是在同一份上再試：實測間歇性的 2041 也會把那一份用掉（同一個
        剛匯出的 .inp，七次裡一次在第二份 Aspen 上開不起來，換一份就開了）。
        self.app 不會被動到，由呼叫端決定要不要換手。
        """
        why = None
        for n in range(1, _OPEN_PROCESSES + 1):
            if n > 1:
                time.sleep(_RETRY_SLEEP)
            try:
                app = win32.Dispatch(self._progid)
            except Exception as exc:
                why = "Could not start a new Aspen instance: {}".format(repr(exc))
                continue
            try:
                pid = int(app.ProcessId)
            except Exception:
                pid = None
            _, last = self._load(app, loader, path)
            if last is None:
                return app, pid, None, n
            parts = [repr(last)]
            for attr in ("FailedToOpenDescription", "FailedToOpenKey"):
                try:
                    said = getattr(app, attr)
                except Exception:
                    continue
                if said:
                    parts.append("Aspen said: {}".format(said))
            why = "; ".join(parts)
            try:
                app.Close()
            except Exception:
                pass
            if pid and _pid_alive(pid):
                _kill_pid(pid)
        return None, None, why, _OPEN_PROCESSES

    def _open_replacing(self, path: str, loader: str) -> dict:
        """這一份 Aspen 已經有文件時的開檔：開在新的一份上，開成了才換手。

        Aspen 的一個文件物件只能載入一次。實測（V14）：已經載入過之後，
        InitFromArchive／InitFromArchive2／InitFromFile2 一律在 0 秒內回
        2041「Unable to open file」，FailedToOpenDescription 是空的 ——
        不論要開的是 .bkp 還是 .inp、原本的模型存過沒有、先 Reinit 過沒有、
        對話框有沒有關掉，全部一樣。那不是「檔案開不了」，是這個物件不收
        第二個檔；InitNew2 的 2001 是同一件事（見 create_file）。

        所以要另開一份 Aspen。順序是先開新的、載入成功了才關舊的：要開的
        檔案本身有問題時（路徑對、內容讀不進去），原本開著的模型原封不動，
        不會為了一次開不成的檔賠掉使用者手上的模型。兩份 Aspen 只在載入的
        那幾秒同時存在。
        """
        old_pid, old_path = self._pid, self._path
        if old_path and _same_run(old_path, path):
            return self._open_after_closing(path, loader, old_pid, old_path)
        app, pid, why, tried = self._load_on_new_aspen(loader, path)
        if app is None:
            return _err("OPEN_FAILED_MODEL_KEPT",
                        "{} (tried in {} fresh Aspen instances). The "
                        "model that was open was not touched. Most "
                        "likely the file itself cannot be read; another "
                        "possibility is that it shares working files "
                        "with the open model, in which case the model "
                        "must be closed before it can be opened".format(why, tried))
        closed = self.close()              # 收掉舊的那一份（連同它的事件、控制項快取）
        self.app, self._pid, self._path = app, pid, path
        return _ok({"path": path, "loader": loader,
                    "replaced": {"previous_pid": old_pid, "previous_path": old_path,
                                 "had_to_force_close":
                                     (closed.get("data") or {}).get("had_to_force_close")}})

    def _open_after_closing(self, path: str, loader: str, old_pid, old_path) -> dict:
        """要開的檔和開著的模型是同一組工作檔時：只能先關再開。

        Aspen 的工作檔跟著「資料夾＋主檔名」走。實測：開著 c.bkp 的時候，
        另一份 Aspen 開同一個資料夾的 c.inp 回 2041 —— 那一組檔被原本的
        行程佔著；把原本那一份關掉之後同一個檔就開得起來。重開同一個檔
        （放棄修改）、匯出成同名 .inp 再開回來（重新排版）都是這種情況。

        這條路沒有退路：新檔開不成的話，原本的模型已經關了。回報裡要講。
        """
        closed = self.close()
        app, pid, why, tried = self._load_on_new_aspen(loader, path)
        if app is None:
            self.connect()                 # 留一份乾淨的，下一次開檔才接得上
            return _err("OPEN_FAILED_MODEL_CLOSED",
                        "{} (tried in {} fresh Aspen instances). The "
                        "model that was open ({}) shares working files "
                        "with the file being opened, so it was closed "
                        "first without saving; no model is loaded now.".format(why, tried, old_path))
        self.app, self._pid, self._path = app, pid, path
        return _ok({"path": path, "loader": loader,
                    "replaced": {"previous_pid": old_pid, "previous_path": old_path,
                                 "had_to_force_close":
                                     (closed.get("data") or {}).get("had_to_force_close")}})

    def _open_failure(self, detail: str) -> str:
        """開檔失敗時，把能查到的線索一起帶回去。

        Aspen 自己的 FailedToOpenDescription 有時是空的（實測「檔案不
        存在」就是空的），所以不能只靠它。真正常見的原因是別的
        AspenPlus.exe 還鎖著那個檔，那個用行程清單就看得出來。
        """
        parts = [detail]
        for attr in ("FailedToOpenDescription", "FailedToOpenKey"):
            try:
                said = getattr(self.app, attr)
            except Exception:
                continue
            if said:
                parts.append("Aspen said: {}".format(said))
        others = [p for p in _aspen_pids() if p != self._pid]
        if others:
            parts.append(
                "There are also {} AspenPlus.exe processes still running "
                "(PID {}). Leftovers like these lock .bkp files and are "
                "the most common reason opening fails. After making sure "
                "none of them is an Aspen window of your own with "
                "unsaved work, you can clear them with Stop-Process -Id "
                "{} -Force and try again.".format(
                    len(others), ", ".join(str(p) for p in others),
                    ",".join(str(p) for p in others)))
        return "; ".join(parts)

    def save(self, path: str | None = None, overwrite: bool | None = None,
             export_type: int | None = None, new_only: bool = False) -> dict:
        """把模型寫到檔案。給 path 就另存新檔，再給 export_type 就是匯出。

        存檔和匯出走的是不同的 COM 方法（`SaveAs` 對 `Export`），但都是
        「把這個模型寫成一個檔案」，所以是同一個動作的兩種模式，不另開一個。
        `export_type` 是 Aspen 的格式編號，編號對應哪種格式屬於雲端的知識。

        `overwrite` 省略時只傳一個引數給 `SaveAs`，和原始程式一致。
        先前這裡固定傳 `SaveAs(path, True)` —— 多一個引數就是不同的呼叫，
        這種差異不會報錯，只會在某些情況下產生不一樣的檔案。
        要覆寫就明講。

        `new_only`：檔案已經存在就不寫，回 FILE_EXISTS（新專案一開始就指定路徑時用，免得蓋掉別的模型）。
        """
        if self.app is None:
            return _err("NOT_CONNECTED")
        if path and new_only and os.path.exists(path):
            return _err("FILE_EXISTS", "There is already a file at {}".format(path))
        # 目錄不存在時 Aspen 只回「Aspen.Unknown No message available」，
        # 檔被別人開著時回「Unable to open file」——兩個都看不出原因，
        # 但兩個都能在丟給 COM 之前查出來。
        if path:
            folder = os.path.dirname(os.path.abspath(path))
            if not os.path.isdir(folder):
                return _err("DIR_NOT_FOUND",
                            "Folder does not exist: {}. Create the folder first, or save to an existing folder."
                            .format(folder))
            if os.path.exists(path) and not os.access(path, os.W_OK):
                return _err("FILE_READONLY", "The file is read-only: {}".format(path))
            locked = _locked_by(path)
            if locked:
                return _err("FILE_LOCKED", locked)
        try:
            if export_type is not None:
                if not path:
                    return _err("BAD_ARG", "path is required for export")
                before = _stamps(path)
                try:
                    self.app.Export(int(export_type), path)
                except Exception as exc:
                    # 回報 efcc：Export 當掉時（COM -2147417851）檔案已經寫了一半，留在磁碟上。把這次呼叫寫出來的
                    # 半成品刪掉，不然呼叫端以為有一個可用的檔。刪不掉就在錯誤裡講。
                    gone, stuck = [], []
                    folder = os.path.dirname(os.path.abspath(path))
                    for name in _written(before, _stamps(path)):
                        full = os.path.join(folder, name)
                        try:
                            os.remove(full)
                            gone.append(name)
                        except OSError:
                            stuck.append(name)
                    detail = repr(exc)
                    if gone:
                        detail += " | the half-written file was removed: {}".format(", ".join(gone))
                    if stuck:
                        detail += " | could not remove the half-written file(s): {}".format(", ".join(stuck))
                    return _err("COM_ERROR", detail)
                # 匯出成功與否要看檔案在不在，不能只看有沒有丟例外。
                # 實測：報表格式在模型還沒跑過時，Export 回報成功卻什麼都沒寫出來。
                # 而且 Aspen 會自己把副檔名換成該格式的，呼叫端要的檔名不一定算數。
                return _ok({"path": path, "export_type": int(export_type),
                            "written": _written(before, _stamps(path))})
            if path:
                # 回報 9565：SaveAs 沒丟例外、指定的檔卻沒出現（重發同參才有）。回 saved 之前確認檔案真的在；
                # 不在就再存一次，還不在就明講失敗，不要讓呼叫端以為存好了。
                before = _stamps(path)
                for attempt in (1, 2):
                    if overwrite is None:
                        self.app.SaveAs(path)
                    else:
                        self.app.SaveAs(path, bool(overwrite))
                    after = _stamps(path)
                    if after:
                        break
                    time.sleep(1.0)
                    after = _stamps(path)
                    if after:
                        break
                if not after:
                    return _err("FILE_NOT_WRITTEN",
                                "Aspen answered the save without an error, but no file named {} (or with another extension) "
                                "exists afterwards, even after saving a second time. The model was NOT saved there."
                                .format(path))
                self._path = path
                return _ok({"path": path, "written": _written(before, after), "retried": attempt > 1})
            self.app.Save()
            return _ok({"path": path})
        except Exception as exc:
            return _err("COM_ERROR", repr(exc))

    def inp_clean(self, path: str) -> dict:
        """把剛匯出的 .inp 裡「純組分性質表」（PROP-TABLE … ANAL-TYPE=PURE）拿掉（回報 12e7、e108，2026-10-30）。

        Aspen 自己匯出的 ANAL-TYPE=PURE 性質表重開時一律被拒：`PROP-TABLE PURE-1 PROPS` … NO PROPERTIES ARE SPECIFIED
        FOR THIS TABLE。實測三個 Aspen 範例都一樣（Industrial Scale Alkaline Electrolyzer、methanol synthesis lab reactor、
        Diammonium Phosphate by TVA Process），不論表有沒有被停用；TXY 型的表沒有這個問題。缺的是哪一句沒找到，
        所以只能拿掉整張表；.bkp 不受影響，表還在那裡。
        拿掉的表如果被 `DISABLE` 段落列名，也一併從 DISABLE 拿掉，DISABLE 空了就整段拿掉。
        只動 .inp、只改這一件事，其餘位元組原樣（latin-1 讀寫，換行不變）。
        """
        if not str(path).lower().endswith(".inp"):
            return _err("BAD_ARG", "only an .inp file")
        if not os.path.isfile(path):
            return _err("FILE_NOT_FOUND", path)
        if os.path.getsize(path) > 50_000_000:
            return _err("TOO_BIG", "an inp larger than 50 MB is left alone")
        try:
            with open(path, "rb") as fh:
                lines = fh.read().decode("latin-1").splitlines(True)

            paras, cur = [], []
            for ln in lines:
                top = bool(ln.strip()) and not ln[0].isspace() and not ln.startswith(";")
                if top and cur:
                    paras.append(cur)
                    cur = []
                cur.append(ln)
            if cur:
                paras.append(cur)

            kept, removed = [], []
            for para in paras:
                head = para[0].split()
                if head[:1] == ["PROP-TABLE"] and len(head) >= 2:
                    if any(re.search(r"\bANAL-TYPE\s*=\s*PURE\b", ln) for ln in para[1:]):
                        removed.append(head[1])
                        continue
                kept.append(para)
            if not removed:
                return _ok({"cleaned": False, "removed_tables": []})

            gone = set(removed)
            result = []
            for para in kept:
                if para[0].split()[:1] != ["DISABLE"]:
                    result.extend(para)
                    continue
                eol = "\r\n" if para[0].endswith("\r\n") else "\n"
                new_para, items = [], 0
                for i, ln in enumerate(para):
                    toks = ln.split()
                    body = toks[1:] if i == 0 else toks
                    if body[:1] == ["PROP-TABLE"]:
                        names = [t for t in body[1:] if t not in gone]
                        if len(names) != len(body) - 1:
                            if names:
                                new_para.append("    PROP-TABLE " + " ".join(names) + eol)
                                items += 1
                            continue
                    if body:
                        items += 1
                    new_para.append(ln)
                if items == 0:
                    continue
                if new_para[0].split()[:1] != ["DISABLE"]:
                    new_para.insert(0, "DISABLE " + eol)
                result.extend(new_para)

            tmp = path + ".tmp_clean"
            with open(tmp, "wb") as fh:
                fh.write("".join(result).encode("latin-1"))
            os.replace(tmp, path)
            return _ok({"cleaned": True, "removed_tables": removed, "path": path})
        except Exception as exc:
            return _err("COM_ERROR", repr(exc))

    def inp_outline(self, path: str, max_chars: int = 400000) -> dict:
        """.inp 的大綱：每一句的行號和關鍵字，數值換成 #、引號裡的文字拿掉（回報 7a25）。

        Aspen 開不了 .inp 時只說「Unable to open file」，不說哪一行。雲端要幫忙找，但檔案內容不該離開這台電腦，
        所以這裡只送出關鍵字和代號（區塊、物流、成分的名稱，和 list_model 給的一樣），不送數值、標題、說明、Fortran。
        判斷哪裡不對是雲端的事。續行（& 結尾）併成一句，行號是那一句的第一行。
        """
        if not str(path).lower().endswith(".inp"):
            return _err("BAD_ARG", "only an .inp file")
        if not os.path.isfile(path):
            return _err("FILE_NOT_FOUND", path)
        if os.path.getsize(path) > 50_000_000:
            return _err("TOO_BIG", "an inp larger than 50 MB is left alone")
        with open(path, "rb") as fh:
            lines = fh.read().decode("latin-1").splitlines()
        quoted = re.compile(r"\"[^\"]*\"?|'[^']*'?")
        number = re.compile(r"^[-+]?(\d+\.?\d*|\.\d+)([EeDd][-+]?\d+)?$")
        out, used, skip, flow, start, text = [], 0, False, False, 0, ""
        for i, raw in enumerate(lines, 1):
            if not text:
                if not raw.strip() or raw[0] == ";" or re.match(r"^[FfCc]( |$)", raw):
                    continue
                if not raw[0].isspace():
                    word = raw.split()[0].upper()
                    flow = word == "FLOWSHEET"
                    # 標題、說明是使用者的文字；物性數據表只有數值
                    skip = word in ("TITLE", "DESCRIPTION", "ACCOUNT-INFO", "PROP-DATA", "USER-PROPERT", "GLOBALSCRIPT", "SCRIPTMETHOD")
                    if skip:
                        out.append([i, word])
                        used += len(word)
                        continue
                if skip:
                    continue
                start = i
            body = raw.rstrip()
            if body.endswith("&"):
                text += body[:-1] + " "
                continue
            text += body
            words = []
            named = 10 ** 6 if flow else 0 if text[0].isspace() else 3      # 名稱可以是純數字（STREAM 101）：這幾個字不遮
            for at, w in enumerate(quoted.sub("''", text).replace("=", "= ").split()):
                w = "#" if at >= named and number.match(w) else w
                if w != "#" or words[-1:] != ["#"]:
                    words.append(w)
            line = (" " if text[0].isspace() else "") + " ".join(words)
            text = ""
            if used + len(line) > max_chars:
                return _ok({"lines": out, "truncated": True})
            out.append([start, line])
            used += len(line)
        return _ok({"lines": out, "truncated": False})

    def close(self) -> dict:
        """關掉這一份 Aspen，並確認行程真的結束了。

        實測 Close() 會讓 AspenPlus.exe 一起結束，所以正常路徑不會留下
        孤兒。會留下的是異常路徑：Aspen 自己掛掉、或這支程式被砍時來不及
        走到這裡。那些殘留會鎖住 .bkp，下一次 open_project 就報
        「Unable to open file」，而錯誤訊息完全看不出原因。

        所以這裡多做一件事：Close() 之後回頭確認自己那個行程編號真的
        不在了。還在就把它收掉 —— 收的是自己開的那一份，不會動到使用者
        自己開著的 Aspen 視窗。
        """
        pid = self._pid
        # 關不掉、一直吃 CPU 的模型（2027-01-01 範例 Oil Shale Retorting 等了一小時；等 Excel 的對話框也會）：反正都要關，
        # 60 秒還沒好就結束那個行程。放掉監聽與 COM 物件也可能卡住，所以整段都算在內。
        late = threading.Timer(60, _kill_pid, (pid,)) if pid else None
        if late:
            late.daemon = True
            late.start()
        _BANNER.hide()
        self._detach_control_panel()
        if self.app is not None:
            try:
                self.app.Close()
            except Exception:
                pass
            self.app = None
        if late:
            late.cancel()
        self._ui_cache.clear()
        self._pid = None
        leftover = False
        if pid and _pid_alive(pid):
            leftover = True
            _kill_pid(pid)
        if pid:
            _tidy_excel()
        return _ok({"pid": pid, "had_to_force_close": leftover})

    # 應用層級的 COM 屬性。原本有一個專用的 show_gui，但那把「要不要開 GUI」
    # 這個決定寫死在本地。改成通用讀寫後，決定權回到雲端，動作數也沒增加。
    _APP_PROPS = ("Visible", "SuppressDialogs")

    def app_prop(self, name: str, value=None) -> dict:
        if self.app is None:
            return _err("NOT_CONNECTED")
        if name not in self._APP_PROPS:
            return _err("BAD_ARG", "only allowed: {}".format(", ".join(self._APP_PROPS)))
        try:
            if value is None:
                return _ok({"name": name, "value": getattr(self.app, name)})
            setattr(self.app, name, value)
            return _ok({"name": name, "value": value})
        except Exception as exc:
            return _err("COM_ERROR", repr(exc))

    def attach_workbook(self, path: str, model: str, name: str, handle: int, check: bool = False) -> dict:
        """把 Excel 檔掛到 Calculator：寫進模型旁邊的 .apmbd。模型要先關著（開著的那份存檔時會蓋掉它），重開之後才生效。
        check=True 只看檔案在不在（活頁簿與神經網路檔都用它先問）。"""
        if not os.path.isfile(path):
            return _err("FILE_NOT_FOUND", path)
        if check:
            return _ok({"path": path})
        if os.path.splitext(path)[1].lower() not in (".xlsx", ".xlsm", ".xls"):
            return _err("BAD_ARG", "the workbook must be an .xlsx, .xlsm or .xls file")
        board = os.path.splitext(model)[0] + ".apmbd"
        try:
            _workbook_store(path, name, int(handle), board)
        except Exception as exc:
            return _err("WRITE_FAILED", "{}: {!r}".format(board, exc))
        return _ok({"board": board, "size": os.path.getsize(board)})

    def engine_files(self, field: str = "LINKEROPT", value=None,
                     write: bool = False) -> dict:
        """Read/write the Linker Options indexed engine property (enum 9).

        V14 stores it as `submitdata dlopt` in the backup, outside Data.
        A write explicitly distinguishes clearing (None) from reading.
        """
        if self.app is None:
            return _err("NOT_CONNECTED")
        if field != "LINKEROPT":
            return _err("BAD_ARG", "only LINKEROPT is supported")
        desired = None
        if write:
            if value is None:
                desired = ""
            elif not isinstance(value, str) or not value.strip():
                return _err("BAD_ARG", "value must be a .dlopt or .opt file path or null")
            else:
                desired = value.strip().replace("/", "\\")
                # 回報 0b74：Aspen 自己存的 LINKEROPT 常是 .opt（官方範例 usrpa64.opt），COM 也照收（2026-10-31 實測）。
                if os.path.splitext(desired)[1].lower() not in (".dlopt", ".opt"):
                    return _err("BAD_ARG", "Linker Options must be a .dlopt or .opt file")
                if not os.path.isabs(desired):
                    model = getattr(self, "_path", None)
                    if not model:
                        return _err("BAD_ARG", "Use an absolute path for an unsaved model")
                    desired = os.path.join(os.path.dirname(model), desired)
                desired = os.path.abspath(desired)
                if not os.path.isfile(desired):
                    return _err("FILE_NOT_FOUND", desired)
        try:
            ole = self.app.Engine._oleobj_
            # IHAPEngine.EngineFilesSettings: DISPID 1610743823;
            # IAP_ENGINEFILES.IAP_LINKEROPT=9. Typed dispatch works without
            # generating/installing Python COM wrappers on the student PC.
            if write:
                ole.InvokeTypes(1610743823, 0, 4, (24, 0),
                                ((3, 1), (8, 1)), 9, desired)
            now = ole.InvokeTypes(1610743823, 0, 2, (8, 0), ((3, 1),), 9) or ""
            matches = (str(now) == "" if desired == "" else
                       os.path.normcase(os.path.normpath(str(now))) ==
                       os.path.normcase(os.path.normpath(desired))) if write else True
            if not matches:
                return _err("READBACK_MISMATCH", "Expected {!r}, read back {!r}".format(desired, now))
            out = {"field": field, "value": now}
            if now:
                # 檔案在不在：相對的檔名 Aspen 以模型所在的資料夾為準；檔案不在，run 會被拒而且沒有任何訊息（回報 0b74）。
                full = str(now)
                if not os.path.isabs(full):
                    model = getattr(self, "_path", None)
                    full = os.path.join(os.path.dirname(model), full) if model else full
                full = os.path.abspath(full)
                out["resolved"] = full
                out["exists"] = os.path.isfile(full)
            return _ok(out)
        except Exception as exc:
            return _err("COM_ERROR", repr(exc))

    # ══ 樹狀存取 ════════════════════════════════════════════════════
    def _by_names(self, head: list, rest: list):
        """從 head 這一層開始，逐段用名稱往下找；遇到二維表時一次用掉兩段。找不到回 None。"""
        node = self.app.Tree.FindNode("\\" + "\\".join(head))
        while node is not None and rest:
            try:
                wide = len(rest) > 1 and node.Dimension == 2
            except Exception:
                wide = False
            try:
                node, rest = (node.Elements(rest[0], rest[1]), rest[2:]) if wide else (node.Elements(rest[0]), rest[1:])
            except Exception:
                return None
        return node

    def _node(self, path: str, child: str | None = None):
        """找一個節點。

        child 不為空時，先用路徑找到父節點，再從它的子節點裡**按名稱列舉**
        取出目標。

        為什麼需要這條路：Aspen 的 FindNode **解析不了最後一段含空白的路徑**。
        純物性參數的儲存格叫 "TC NBUTYLVA"、反應計量的叫 "H2O MIXED"，
        children 明明列得出來，FindNode 卻回 PATH_NOT_FOUND。
        列舉得到、定址不到 —— 舊程式在這些地方一律用 Elements.Item()，
        原因就在這裡。
        """
        if self.app is None:
            raise BridgeError("NOT_CONNECTED", "connect first")
        node = self.app.Tree.FindNode(path)
        if node is None and "/" in path:
            # FindNode 把名字裡的 / 也當成分隔（成分 H3PO4W/2）：從它的上一層起逐段用名稱找（範例 Diammonium Phosphate，2027-01-01）
            parts = path.strip("\\").split("\\")
            at = next(i for i, p in enumerate(parts) if "/" in p)
            node = self._by_names(parts[:at], parts[at:])
            if node is None and at > 1:
                node = self._by_names(parts[:at - 1], parts[at - 1:])       # 二維表的第二維（VALUE\\DHFORM\\H3PO4W/2）：列、欄要一起給
        if node is None:
            raise BridgeError("PATH_NOT_FOUND", path)
        if child is None:
            return node
        try:
            found = node.Elements(child)
        except Exception:
            found = None
        if found is not None:
            return found
        # 含空白的名稱是二維表的儲存格，兩個標籤要分開給：Elements('TC', 'NBUTYLVA')。一格 0.006 秒；整張表逐一比對，
        # 五十個元件的表一格要 0.8～4 秒（範例 corn stover，2027-01-01 實測）。名稱對得上才算。
        labels = child.split(" ")
        if len(labels) == 2:
            try:
                found = node.Elements(*labels)
                if found is not None and found.Name == child:
                    return found
            except Exception:
                pass
        # 都不行才逐一列舉比對，慢。
        try:
            for element in node.Elements:
                if element.Name == child:
                    return element
        except Exception:
            pass
        raise BridgeError("PATH_NOT_FOUND", "{} has no {!r}".format(
            path, child))

    def get(self, path: str, child: str | None = None) -> dict:
        try:
            node = self._node(path, child)
            data = {"exists": True}
            for attr in ("Value", "Dimension", "UnitString", "Basis"):
                try:
                    data[attr.lower()] = _plain(getattr(node, attr))
                except Exception:
                    data[attr.lower()] = None
            # HAP_COMPSTATUS(12)：這個節點自己的完成度／執行結果狀態，
            # 是個位元遮罩（0x20=結果有錯誤、0x40=輸入不完整…）。
            #
            # 這一項以前不在這裡，但 check_model 一直在讀回傳值裡的
            # compstatus —— 讀到的永遠是 None，於是每個區塊、每條物流
            # 都被判成「未知」。那從來不是「Aspen 讀不到」，是這支
            # get 從來沒問過。實測 AttributeValue(12) 在區塊節點上
            # 一向答得出來（收斂的塔回 RESULTS_SUCCESS、沒收斂的回
            # RESULTS_ERRORS），資料一直都在，只是沒有人去拿。
            try:
                data["compstatus"] = node.AttributeValue(12)
            except Exception:
                data["compstatus"] = None
            return _ok(data)
        except BridgeError as exc:
            return _err(exc.code, exc.detail)
        except Exception as exc:
            return _err("COM_ERROR", repr(exc))

    def set(self, path: str, value: Any, unit: int | None = None,
            basis: str | None = None, allow_default_unit: bool = False,
            child: str | None = None) -> dict:
        """寫入一個節點。

        用 Aspen 原生的寫入方法，不自己拼裝：
            有 basis → SetValueUnitAndBasis(value, unit or 0, basis)
            有 unit  → SetValueAndUnit(value, unit)
            都沒有   → node.Value = value

        先前這裡是「先設 UnitOfMeasure 再設 Value」，而且設單位失敗時
        默默跳過。那和原始程式的行為不同，而且正是本專案記錄過的
        「回報成功但沒真的寫進去」那一類錯誤。現在失敗就回報失敗。

        單位守門（唯一一條寫在橋接層的規則）：欄位有單位維度卻沒指定單位時
        拒絕寫入。Aspen 預設英制，省略單位會靜默寫成 lbmol/hr、psia ——
        本專案驗證期間這個陷阱出現過三次，每次都產生「看似成功、內部自洽、
        甚至與文獻對得上」的錯誤結果。雲端要繞過它必須明講
        allow_default_unit=True，繞過是明示的，不是預設的。
        """
        try:
            node = self._node(path, child)
        except BridgeError as exc:
            return _err(exc.code, exc.detail)

        # value=None 是「清掉這個欄位」，不是「寫一個數值但沒給單位」——
        # 兩者以前共用同一條路，導致 SetValueAndUnit(None, unit) 丟
        # COM 例外（'The supplied argument is an invalid type'，因為
        # SetValueAndUnit 的簽章不接受空值），而完全不給 unit 的版本
        # 又會先被下面的單位守門擋下來，回報 UNIT_REQUIRED——兩條路都
        # 走不通，等於這個橋接層根本沒有「清空」這個動作。
        #
        # 直接 node.Value = None 也不行，一樣是那個 invalid type 例外
        # ——pywin32 把 Python None 送過去變成 COM 認不得的類型。
        # 用 win32com 直接對節點做過實測（`node.Clear()` 這個看起來像
        # 專門用的方法在這個版本回報「還沒實作」）：`node.Value = ''`
        # （空字串）才是真的會清空、讀回來變成 None 的寫法——就跟使用者
        # 在 GUI 裡把欄位的文字整個刪掉一樣，Aspen 認得「空字串」是
        # 「這裡沒有值」，但認不得 Python 的 None／VT_NULL。
        if value is None:
            try:
                node.Value = ""
                return _ok({"path": path, "how": "Value", "cleared": True})
            except Exception as exc:
                return _err("COM_ERROR", repr(exc))

        dim = None
        try:
            dim = node.Dimension
        except Exception:
            pass
        if dim not in (None, 0) and unit is None and not allow_default_unit:
            return _err("UNIT_REQUIRED",
                        "{} has unit dimension {}, so unit is required".format(path, dim))

        try:
            if basis is not None:
                node.SetValueUnitAndBasis(value, unit or 0, basis)
                how = "SetValueUnitAndBasis"
            elif unit is not None:
                node.SetValueAndUnit(value, unit)
                how = "SetValueAndUnit"
            else:
                node.Value = value
                how = "Value"
            return _ok({"path": path, "how": how})
        except Exception as exc:
            return _err("COM_ERROR", repr(exc))

    def activate(self, path: str, on: bool) -> dict:
        """啟用／停用一個物件（資料瀏覽器右鍵的 Activate／Deactivate；.inp 的 DISABLE 段落）。

        節點屬性 67（HAP_ACTIVATESTATE）：1 啟用、0 停用。2027-01-01 V14 實測：Design-Spec、Sensitivity、Calculator、
        block 寫了都有效，輸入檔的 DISABLE 段落跟著出現或消失，狀態碼多 0x1000。回傳寫完之後讀到的狀態。
        """
        try:
            node = self._node(path)
            node.SetAttributeValue(67, True, 1 if on else 0)
            now = self._node(path).AttributeValue(67)
            return _ok({"path": path, "active": None if now is None else bool(now)})
        except BridgeError as exc:
            return _err(exc.code, exc.detail)
        except Exception as exc:
            return _err("COM_ERROR", repr(exc))

    def model_library(self, path: str | None = None) -> dict:
        """使用者的模型庫（.apm，Library > References）。給 path 就載入（已經載入的不重複載），回目前載入的庫。"""
        if self.app is None:
            return _err("NOT_CONNECTED")
        try:
            libs = self.app.LibRef

            def one(read, i):
                try:                    # 模型自己帶著的庫沒有檔案，LibraryPath 會丟例外（V14 開 BatchSep 範例實測）
                    return read(i)
                except Exception:
                    return None

            def loaded():
                return [{"name": one(libs.LibraryName, i), "path": one(libs.LibraryPath, i)} for i in range(libs.CountLibs)]
            have = loaded()
            if path:
                full = os.path.abspath(path)
                if not os.path.isfile(full):
                    return _err("FILE_NOT_FOUND", full)
                if os.path.normcase(full) not in [os.path.normcase(str(x["path"])) for x in have]:
                    libs.InsertLibrary(full, 0)
                    have = loaded()
            return _ok({"libraries": have})
        except Exception as exc:
            return _err("COM_ERROR", repr(exc))

    def children(self, path: str) -> dict:
        try:
            node = self._node(path)
            names = [el.Name for el in node.Elements]
            return _ok({"names": names, "count": len(names)})
        except BridgeError as exc:
            return _err(exc.code, exc.detail)
        except Exception as exc:
            return _err("COM_ERROR", repr(exc))

    def row(self, path: str, action: str, dim: int = 0, index: int = 0,
            label: str | None = None, secondary: bool = False) -> dict:
        """表格列的增刪與標籤設定。

        Aspen 有一部分資料不是樹，是表格：元件清單、亨利元件、純物性參數、
        反應式的化學計量、塔內件段落、平衡計算的項目 —— 都是「一列一筆」，
        用 `InsertRow` / `RemoveRow` / `SetLabel` 操作，而且列要用序號指涉。

        這些用 get/set/add_element 表達不出來，所以是獨立的一個動作。
        原始程式在 6 個模組、35 處呼叫這組 API。

        action:
            insert  在 dim 維度的 index 位置插入一列
            remove  移除該列
            label   設定該列的標籤（新增元件、新增反應物時用）

        dim 幾乎都是 0；反應式的副物流標籤用 1。
        """
        if action not in ("insert", "remove", "label", "labels"):
            return _err("BAD_ARG",
                        "action must be insert, remove, label or labels")
        if action == "label" and label is None:
            return _err("BAD_ARG", "the label action needs label")
        try:
            elements = self._node(path).Elements
            if action == "labels":
                # 讀某個維度上的所有標籤。二維表格（純物性參數、反應式的
                # 化學計量）的列是參數、欄是元件，兩邊都要讀得到才操作得了。
                #
                # 這也是判斷「這張表是幾維」的**非破壞性**做法：dim=1 讀得到
                # 東西就是二維。舊程式是試著寫一個標籤上去，失敗就當一維 ——
                # 拿寫入當探測，探測失敗時有沒有改到資料沒人知道。
                out = []
                index = 0
                while index < 2000:
                    try:
                        label = elements.Label(int(dim), index)
                    except Exception:
                        break
                    if label is None or not str(label).strip():
                        break
                    out.append(str(label).strip())
                    index += 1
                return _ok({"path": path, "dim": int(dim), "labels": out,
                            "count": len(out)})
            if action == "insert":
                elements.InsertRow(int(dim), int(index))
            elif action == "remove":
                elements.RemoveRow(int(dim), int(index))
            else:
                elements.SetLabel(int(dim), int(index), bool(secondary), label)
            return _ok({"path": path, "action": action,
                        "dim": int(dim), "index": int(index)})
        except BridgeError as exc:
            return _err(exc.code, exc.detail)
        except Exception as exc:
            return _err("COM_ERROR", repr(exc))

    # 讀取一個節點時要抓的 COM 屬性。編號來自 Aspen 的 HAP_* 常數。
    # 這是「Aspen 節點有哪些欄位」的事實，不是判斷，所以放在橋接層。
    _ATTRS = {
        "enterable": 7,      # HAP_ENTERABLE  是不是可輸入欄位
        "prompt": 19,        # HAP_PROMPT     欄位說明文字
        "pq": 2,             # HAP_UNITROW    單位類別
        "um": 3,             # HAP_UNITCOL    單位索引
        "basis": 13,         # HAP_BASIS
        "outvar": 18,        # HAP_OUTVAR     是不是輸出變數
        "compstatus": 12,    # HAP_COMPSTATUS
        "recordtype": 6,
    }
    _ENTERED = 11            # HAP_USERENTERED 這個值是使用者（或工具）輸入的，不是 Aspen 的預設

    def _record(self, node, detail: str) -> dict | None:
        """把一個節點壓成純資料。

        detail="status" 只取完成度狀態，"value" 只取值，"full" 取全部屬性。
        """
        if detail == "status":
            # 只問一個屬性。沒有狀態的節點（純資料欄位）直接略過 ——
            # 一棵樹兩三萬個節點裡帶狀態的只有兩三百個。
            try:
                code = node.AttributeValue(self._ATTRS["compstatus"])
            except Exception:
                return None
            return None if code is None else {"compstatus": code}

        if detail == "entered":
            # 先只問一個屬性，有輸入過的才讀完整紀錄：一個 HEATER 有值的欄位七十幾個，
            # 輸入過的只有兩三個。
            try:
                if node.AttributeValue(self._ENTERED) != 1:
                    return None
            except Exception:
                return None

        try:
            value = _plain(node.Value)
        except Exception:
            value = None

        if detail == "value":
            if value is None:
                return None
            entry = {"value": value}
            try:
                if node.Dimension not in (None, 0):
                    entry["unit"] = node.UnitString
                    entry["dimension"] = node.Dimension
            except Exception:
                pass
            return entry

        # 完整紀錄。一次 COM 呼叫約 0.7 毫秒，RadFrac 的輸入有一千三百個節點，少問一個屬性就省一秒。
        # 每個輸入欄位只問用得到的：輸出變數、完成度、物件型別這三項只對輸出和物件節點有意義；單位索引
        # 只對有單位類別的欄位有意義。省掉的項目以前回的也是空值（2026-12-31 逐節點比對）。
        entry: dict = {"value": value}

        def ask(key):
            try:
                raw = node.AttributeValue(self._ATTRS[key])
            except Exception:
                return None
            if raw is not None:
                entry[key] = raw
            return raw

        field = ask("enterable") == 1
        ask("prompt")
        if ask("pq") or not field:
            ask("um")
        ask("basis")            # 沒有單位的欄位也可能有基準（FLOW 的 MOLE-FRAC、BASIS_RR 的 MOLE）
        if not field:
            for key in ("outvar", "compstatus", "recordtype"):
                ask(key)
        try:
            dim = node.Dimension
            if dim not in (None, 0):
                entry["dimension"] = dim
                entry["unitstring"] = node.UnitString
        except Exception:
            pass
        # 屬性 5 是選項清單，是物件不是純量，另外處理
        try:
            opts = node.AttributeValue(5)
            if opts is not None and not isinstance(opts, (str, int, float)):
                entry["options"] = self._option_list(opts)
        except Exception:
            pass
        return entry

    def _option_list(self, opts) -> list:
        """讀一份選項清單。

        整棵讀 RadFrac 的 48 秒裡有 27 秒花在這裡：三千六百個選項，光 FVN_VARIABLE 一欄就 693 個，而且
        幾份長清單（物性方法、單位類別、填料型式）在好幾個欄位重複。長清單記住內容，下次個數相同、抽查的
        幾項也相同就直接用；模型的結構一動（見 execute）或過了兩分鐘就全部忘掉。
        """
        items = _Raw(opts).children()
        n = len(items)
        if n <= 30:
            return [e.Value for e in items]
        probe = tuple(items[i].Value for i in sorted({0, 1, n // 4, n // 2, 3 * n // 4, n - 2, n - 1}))
        kept = self._long_options.get((n, probe))
        if kept and time.monotonic() - kept[0] < 120:
            return list(kept[1])
        values = [e.Value for e in items]
        self._long_options[(n, probe)] = (time.monotonic(), values)
        return list(values)

    def subtree(self, path: str, max_nodes: int = 20000,
                detail: str = "value", max_depth: int | None = None,
                skip: list | None = None) -> dict:
        """一次取回整個子樹。

        max_depth / skip 只為狀態掃描用：帶狀態的節點最深只到 Data 樹底下第 4 層，
        而且區塊、物流的 Input／Output 底下一個都沒有（2026-10-16 在 IPA、C10、
        C12、C13 四個模型上和全掃逐一比對過，節點集合完全相同）。全掃要走一兩萬
        個資料欄位、10–35 秒；限深度、跳過 Input／Output 只剩幾千個。
        skip 裡的名字照樣記錄那個節點本身，只是不往下走。

        detail="status" 只回傳帶完成度狀態（compstatus）的節點。給「整棵樹
                        哪裡沒設完」這種檢查用：實測 C10 全樹 20,393 個節點，
                        full 要 55.6 秒、status 只要 10.8 秒，判斷結果相同。
        detail="entered" 只回傳使用者輸入過的節點，每個都是完整屬性紀錄。
        detail="value"  只回傳有值的節點。
        detail="full"   回傳每個節點的完整屬性紀錄，讓雲端不必為了問
                        「這欄位可不可輸入／說明是什麼／單位類別為何」
                        再往返一次。原本的 _traverse_elements 在本地逐節點問了
                        這些屬性；搬到雲端後那會變成上千次往返，所以必須一次帶回。

        實測：單一區塊 Input 底下有 1,266 個節點，全模型 5,056 個。
        逐項往返在校內網路要 54.6 秒，一次 subtree 只要 4.1 秒。
        批次不是最佳化，是可行性前提。
        """
        if detail not in ("status", "entered", "value", "full"):
            return _err("BAD_ARG", "detail must be status, entered, value or full")
        try:
            root = self._node(path)
        except BridgeError as exc:
            return _err(exc.code, exc.detail)

        root = _Raw(root)
        out: dict = {}
        stack = [(path, root, None, 0)]
        visited = 0
        collisions = 0
        skip_names = set(skip or ())
        while stack and visited < max_nodes:
            cur, node, idx, depth = stack.pop()
            visited += 1
            entry = self._record(node, detail)
            if entry is not None:
                if idx is not None:
                    # 兄弟節點間的順序。Aspen 的單位表、成分表都是「用序號指涉」，
                    # 只有名字是不夠的。
                    entry["i"] = idx
                key = cur[len(path):].lstrip("\\")
                if key in out:
                    # 同層可以有同名節點。單位表的 TEMPERATURE 底下就有兩個 K
                    # （索引 1 和 3）。原本用名字當鍵，後者直接蓋掉前者，
                    # 一次靜默吃掉 78 個單位，而且完全不報錯 ——
                    # 直到逐欄比對才發現 case14 的溫度單位查不到。
                    key = "{}#{}".format(key, idx)
                    collisions += 1
                out[key] = entry
            if max_depth is not None and depth >= max_depth:
                continue
            if depth and cur.rsplit("\\", 1)[-1] in skip_names:
                continue
            try:
                # 維度 0 就是葉節點；問它的 Elements 只會換來一個比較慢的例外
                dim = (entry or {}).get("dimension") if detail == "full" else node.Dimension
                if depth and not dim:
                    continue
                for n, el in enumerate(node.children()):
                    stack.append((cur + "\\" + el.Name, el, n, depth + 1))
            except Exception:
                pass
        return _ok({"root": path, "nodes": out, "count": len(out),
                    "visited": visited, "truncated": visited >= max_nodes,
                    "collisions": collisions, "detail": detail})

    def add_element(self, parent_path: str, name: str) -> dict:
        """在指定節點底下新增一個元素。名稱原樣傳給 Aspen。

        Aspen 用 `"名稱!型別"` 這種寫法帶型別（例如 `"COL2!RADFRAC"`），
        那是 Aspen 的慣例，屬於雲端的知識，橋接層不替它拼字串。

        先前這裡是 `Elements.Add(name, type_name)` 兩個引數 —— 和原始程式的
        單引數呼叫不是同一件事。這一點特別要緊：本專案記錄過一次
        `add_block` 回報 COM 失敗、卻留下一個刪不掉的殘骸物件，
        擋住所有後續執行，最後整個檔案重建。新增失敗不一定等於什麼都沒發生。
        """
        try:
            parent = self._node(parent_path)
            parent.Elements.Add(name)
            return _ok({"parent": parent_path, "name": name})
        except BridgeError as exc:
            return _err(exc.code, exc.detail)
        except Exception as exc:
            return _err("COM_ERROR", repr(exc))

    def remove_element(self, parent_path: str, name: str) -> dict:
        try:
            parent = self._node(parent_path)
            parent.Elements.Remove(name)
            return _ok()
        except BridgeError as exc:
            return _err(exc.code, exc.detail)
        except Exception as exc:
            return _err("COM_ERROR", repr(exc))

    # ══ 執行 ════════════════════════════════════════════════════════
    def run(self, action: str = "start") -> dict:
        """啟動或中止模擬引擎。

        `Engine.Run2()` 名字看起來像非同步，**實測是同步的**：case09 這一次
        呼叫就卡住 227.8 秒才返回。先前這裡靠它「立刻返回、再輪詢 IsRunning」，
        那個假設是錯的 —— 輪詢迴圈永遠只跑一圈，雲端的 timeout 形同虛設，
        跑不完的模擬沒有任何辦法中止，學生的機器就一直卡著。

        改成丟到工作執行緒。COM 物件屬於建立它的 apartment，跨執行緒直接用會得到
        `CoInitialize 尚未被呼叫`，所以要用 COM 自己的方式把介面交過去：
        主執行緒 `CoMarshalInterThreadInterfaceInStream` 封裝，
        工作執行緒 `CoGetInterfaceAndReleaseStream` 取出。

        這樣主執行緒就空著，可以輪詢、可以逾時、可以呼叫 Stop()。
        """
        if self.app is None:
            return _err("NOT_CONNECTED")
        import pythoncom

        try:
            if action == "stop":
                self.app.Engine.Stop()
                # Stop() 只是「請求」停止 —— 要等工作執行緒裡的 Run2()
                # 真的返回，_run_done 才會被設起來。不等的話，呼叫端以為
                # 停好了，下一次 start 卻一直撞 ALREADY_RUNNING，而且看不出
                # 為什麼（實測經濟分析逾時後就是卡在這裡，最後只能殺行程）。
                stopped = True
                if self._run_done is not None:
                    # 邊等邊收訊息：Aspen 停在送訊息給我們的時候，只睡不收的話 Run2() 回不來
                    until = time.monotonic() + STOP_WAIT_S
                    while not self._run_done.is_set() and time.monotonic() < until:
                        pythoncom.PumpWaitingMessages()
                        self._wait_message(0.25)
                    stopped = self._run_done.is_set()
                return _ok({"status": "stopped" if stopped else "still_running",
                            "stopped": stopped,
                            "waited_s": 0 if stopped else STOP_WAIT_S,
                            "detail": None if stopped else
                            "A stop request was sent, but the engine did "
                            "not stop within {:.0f} seconds. This Aspen "
                            "instance cannot start a new run: close it "
                            "with close_project and reopen, or switch to "
                            "another instance."
                            .format(STOP_WAIT_S)})
            if action != "start":
                return _err("BAD_ARG", "action must be start or stop")
            if self._run_done is not None and not self._run_done.is_set():
                running_for = (time.monotonic() - (self._run_started or 0)
                               if self._run_started else None)
                return _err("ALREADY_RUNNING",
                            "This Aspen instance still has a run that "
                            "has not finished{}. Running twice at once "
                            "gives wrong results for both. Stop it first "
                            "with run(action='stop'); if it cannot be "
                            "stopped, that run is stuck in the engine "
                            "and close_project followed by reopening is "
                            "the only way out.".format(
                                " (running for {:.0f} seconds)".format(running_for)
                                if running_for else ""))

            stream = pythoncom.CoMarshalInterThreadInterfaceInStream(
                pythoncom.IID_IDispatch, self.app)
        except Exception as exc:
            return _err("COM_ERROR", repr(exc))

        self._run_error = None
        _note_excel(self._pid, self._path)
        self._run_done = threading.Event()
        self._run_started = time.monotonic()

        # 監聽要掛在主執行緒 —— 連接點屬於建立 COM 物件的 apartment，
        # 事件也是在主執行緒 PumpWaitingMessages() 時送達。工作執行緒
        # 只負責喊 Run2()，不碰事件。
        self._cp_messages = []
        self._detach_control_panel()
        try:
            self._cp_handler = win32.WithEvents(self.app, _ControlPanelEvents)
            self._cp_handler.sink = self._cp_messages
            self._cp_capture = "ok"
        except Exception as exc:
            # WithEvents 需要 early-bound 型別庫（makepy）。快取沒建起來時
            # 就是掛在這裡。先自己把型別庫生出來再試一次 —— 這是能當場修好
            # 的事，沒道理讓學生整場拿不到 Control Panel 訊息。
            build_err = _build_typelib(self.app)
            self._cp_handler = None
            self._cp_capture = "unavailable: " + repr(exc)[:200]
            if build_err is None:
                try:
                    self._cp_handler = win32.WithEvents(self.app,
                                                        _ControlPanelEvents)
                    self._cp_handler.sink = self._cp_messages
                    self._cp_capture = "ok"
                except Exception as again:
                    self._cp_handler = None
                    self._cp_capture = ("unavailable: the type library (makepy) "
                                        "was rebuilt, but the listener still "
                                        "cannot attach: " + repr(again)[:160])
            else:
                # 這一步失敗不該拖垮執行本身 —— 引擎照跑，只是拿不到
                # Control Panel 原話，要把「拿不到」講出來，不能默默
                # 當成沒有訊息。
                self._cp_capture = ("unavailable: the type library (makepy) could not be built: "
                                    + build_err)

        def _worker():
            pythoncom.CoInitialize()
            app = None
            try:
                app = win32.Dispatch(
                    pythoncom.CoGetInterfaceAndReleaseStream(
                        stream, pythoncom.IID_IDispatch))
                app.Engine.Run2()
            except Exception as exc:
                self._run_error = repr(exc)
            finally:
                # 一定要先放掉代理物件，再 CoUninitialize。
                # 反過來的話，代理會在 apartment 已經關掉之後才被回收，
                # 結果是主執行緒之後呼叫 Close() 直接死鎖 —— 不報錯、不逾時，
                # 就是永遠不回來。這個順序錯誤讓測試在跑完之後掛了 11 分鐘。
                app = None
                self._run_done.set()
                pythoncom.CoUninitialize()

        threading.Thread(target=_worker, daemon=True).start()
        return _ok({"status": "started"})

    @staticmethod
    def _wait_message(seconds: float) -> None:
        """等到有 COM 訊息進來、或時間到。

        Aspen 每送一行 Control Panel 訊息都停下來等我們收；固定睡 0.25 秒的話一秒只過得去 2–4 行，訊息多的模型引擎早就算完了，
        執行卻還要好幾分鐘（2027-01-01，範例 ammonia 等了 13 分鐘還沒完）。
        """
        import win32con
        import win32event
        win32event.MsgWaitForMultipleObjects([], False, int(seconds * 1000), win32con.QS_ALLINPUT)

    def run_status(self, poll_s: float = 0.0) -> dict:
        """回報引擎狀態。poll_s > 0 時最多在本地等這麼久再回報。

        等待放在本地是為了少往返。一次模擬動輒數分鐘，若雲端每 5 秒問一次，
        那是幾百次無謂的網路來回。等多久仍由雲端決定，橋接層只是照做。

        等待期間要呼叫 `PumpWaitingMessages()`：Aspen 是跨行程的 COM 伺服器，
        不抽訊息佇列的話，主執行緒收不到回呼，也叫不動 Stop()。
        """
        if self.app is None:
            return _err("NOT_CONNECTED")
        if self._run_done is None:
            return _ok({"status": "idle", "completed": True})

        import pythoncom
        deadline = time.monotonic() + max(0.0, float(poll_s))
        while True:
            pythoncom.PumpWaitingMessages()
            if self._run_done.is_set():
                elapsed = round(time.monotonic() - self._run_started, 1)
                # 引擎結束後尾端還有幾行在佇列裡，要抽到安靜下來才收得齊。以前固定
                # 抽 0.2 秒，常常停在 "Convergence iterations:"，收斂表和
                # "Simulation calculations completed" 都沒收到（C2 兩次實測）。
                # 現在：看到結尾行、而且 0.4 秒沒有新訊息就停；沒看到結尾行時
                # 安靜 1 秒也停；最多 3 秒。
                self._drain_control_panel()
                self._detach_control_panel()
                extra = {"control_panel": list(self._cp_messages),
                         "control_panel_capture": self._cp_capture}
                if self._excel_macros_off:
                    extra["excel_macros_off"] = True
                # finished_at 用本機時鐘。雲端和學生電腦的時鐘不同步，
                # 「比引擎結束還新的檔案」只能拿本機時間比。
                extra["finished_at"] = time.time()
                if self._run_error:
                    return _ok({"status": "failed", "completed": True,
                                "detail": self._run_error, "elapsed_s": elapsed,
                                **extra})
                return _ok({"status": "completed", "completed": True,
                            "elapsed_s": elapsed, **extra})
            if time.monotonic() >= deadline:
                return _ok({"status": "running", "completed": False,
                            "elapsed_s": round(
                                time.monotonic() - self._run_started, 1)})
            self._wait_message(0.25)

    _CP_END_MARKS = ("CALCULATIONS COMPLETED", "NO ERRORS OR WARNINGS",
                     "ERRORS WERE ISSUED", "WARNINGS WERE ISSUED",
                     "SIMULATION COMPLETED", "TERMINATED")

    def _drain_control_panel(self, limit_s: float = 3.0) -> None:
        import pythoncom
        start = time.monotonic()
        seen = len(self._cp_messages)
        quiet_since = start
        while time.monotonic() - start < limit_s:
            pythoncom.PumpWaitingMessages()
            self._wait_message(0.05)
            now = time.monotonic()
            if len(self._cp_messages) != seen:
                seen = len(self._cp_messages)
                quiet_since = now
                continue
            tail = " ".join(str(m) for m in list(self._cp_messages)[-6:]).upper()
            ended = any(mark in tail for mark in self._CP_END_MARKS)
            if now - quiet_since >= (0.4 if ended else 1.0):
                break

    def _detach_control_panel(self) -> None:
        """放掉事件物件。留著會持有 COM 參考，關檔時可能卡住。"""
        handler, self._cp_handler = self._cp_handler, None
        if handler is None:
            return
        try:
            handler.sink = None
            close = getattr(handler, "close", None)
            if callable(close):
                close()
        except Exception:
            pass

    def reinit(self) -> dict:
        if self.app is None:
            return _err("NOT_CONNECTED")
        try:
            self.app.Reinit()
            return _ok()
        except Exception as exc:
            return _err("COM_ERROR", repr(exc))

    def get_log(self, history: bool = True, tail: int = 6000) -> dict:
        """回報執行狀態，以及 Aspen 自己寫的 history 檔。

        `run_status_exists` 是關鍵的一項：輸入轉譯失敗時，Aspen **根本不會**
        建立 Run-Status 節點。先前只讀節點值，讀到空字串就當作「沒有訊息」，
        於是一個從未執行的模型會被回報成「執行完成」。

        history 檔裡有 Aspen 自己的錯誤敘述，例如
        「NO PRESSURE OR WORK SPECIFICATIONS ARE GIVEN」——
        那是最準確的線索，卻一直被丟掉。
        """
        if self.app is None:
            return _err("NOT_CONNECTED")
        out: dict = {"run_status_exists": False, "text": "",
                     "history": "", "errors": [],
                     "control_panel": list(self._cp_messages),
                     "control_panel_capture": self._cp_capture}
        try:
            node = self.app.Tree.FindNode(
                r"\Data\Results Summary\Run-Status\Output\PER_ERROR")
            out["run_status_exists"] = node is not None
            if node is not None:
                out["text"] = str(node.Value)[:20000]
        except Exception as exc:
            return _err("COM_ERROR", repr(exc))

        if history:
            found = self._history_text(tail)
            out["history"] = found
            out["errors"] = _extract_errors(found)
        return _ok(out)

    def _history_text(self, tail: int) -> str:
        """讀最新的 .his 檔。

        Aspen 把它寫在哪不固定：開舊檔時放在模型檔旁邊，新建的專案還沒有
        檔案路徑，就落在它自己的工作目錄或系統暫存區。所以幾個候選位置
        都找一遍，取**最近寫入**的那一個。

        只認 90 秒內寫的檔案 —— 更舊的是上一次執行留下的，
        拿它當這次的錯誤會指向完全不相干的問題。
        """
        candidates = []
        if self._path:
            candidates.append(os.path.dirname(self._path))
        candidates.append(os.getcwd())
        temp = os.environ.get("TEMP") or os.environ.get("TMP")
        if temp:
            candidates.append(temp)

        newest, newest_at = None, 0.0
        cutoff = time.time() - 90
        seen = set()
        for folder in candidates:
            key = os.path.normcase(folder or "")
            if not key or key in seen:
                continue
            seen.add(key)
            try:
                found = glob.glob(os.path.join(folder, "*.his"))
            except OSError:
                continue
            for path in found:
                try:
                    stamp = os.path.getmtime(path)
                except OSError:
                    continue
                if stamp >= cutoff and stamp > newest_at:
                    newest, newest_at = path, stamp

        if newest is None:
            return ""
        try:
            with io.open(newest, encoding="utf-8", errors="replace") as handle:
                return handle.read()[-tail:]
        except OSError:
            return ""

    # ══ GUI 自動化 ══════════════════════════════════════════════════
    # elec_wizard、add_utility(preset)、set_costing_template、
    # run_economic_analysis、export_economic_excel 這五項無法走 COM。
    # 實測：搜尋 356 ms、動作 2.3 ms —— 搜尋是動作的 155 倍。
    # 雲端必須積極快取 handle，找一次重複用。

    @staticmethod
    def _auto():
        import uiautomation as auto
        return auto

    def _cache(self, ctrl) -> str:
        cid = "c{}".format(len(self._ui_cache))
        self._ui_cache[cid] = ctrl
        return cid

    @staticmethod
    def _rect(ctrl) -> dict | None:
        """控制項在螢幕上的位置。

        看起來多餘，其實不可少：Aspen 的導覽列上有**兩個都叫 Properties** 的
        控制項，只能靠上下位置分辨（在中線以上的是樹節點，以下的是按鈕）。
        沒有座標，雲端就沒辦法做這個判斷。
        """
        try:
            r = ctrl.BoundingRectangle
            return {"left": r.left, "top": r.top,
                    "right": r.right, "bottom": r.bottom}
        except Exception:
            return None

    def _describe(self, ctrl, level: int = 0) -> dict:
        out = {"id": self._cache(ctrl), "level": level}
        for key, get in (("type", lambda: ctrl.ControlTypeName),
                         ("name", lambda: (ctrl.Name or "")[:120]),
                         ("auto_id", lambda: (ctrl.AutomationId or "")[:60]),
                         ("enabled", lambda: bool(ctrl.IsEnabled))):
            try:
                out[key] = get()
            except Exception:
                pass
        rect = self._rect(ctrl)
        if rect:
            out["rect"] = rect
        return out

    def _root(self, root_id: str | None, root_name: str | None,
              timeout: float = 2.0):
        """決定從哪裡開始找。已快取的控制項優先，其次具名視窗，最後整個桌面。"""
        if root_id:
            ctrl = self._ui_cache.get(root_id)
            if ctrl is None:
                raise BridgeError("UI_NOT_FOUND", root_id)
            return ctrl
        auto = self._auto()
        if root_name:
            win = auto.WindowControl(searchDepth=3, RegexName=root_name)
            if not win.Exists(timeout, 0.2):
                raise BridgeError("UI_NOT_FOUND", root_name)
            return win
        return auto.GetRootControl()

    def ui_tree(self, root_name: str | None = None, root_id: str | None = None,
                depth: int = 3, limit: int = 3000) -> dict:
        """列出某個控制項底下的所有子控制項。

        root_id 讓雲端可以「從剛剛找到的那個視窗往下看」，而不是每次都從桌面
        重新掃。精靈開起來之後，所有搜尋都應該限定在精靈視窗內 ——
        全域搜尋不只慢，還會找到主視窗上同名的東西。
        """
        ok, why = _interactive_desktop()
        if not ok:
            return _err("NO_INTERACTIVE_DESKTOP", why)
        try:
            self._auto()
        except ImportError as exc:
            return _err("NO_UIAUTOMATION", repr(exc))
        try:
            node = self._root(root_id, root_name)
        except BridgeError as exc:
            return _err(exc.code, exc.detail)
        except Exception as exc:
            return _err("UI_ERROR", repr(exc))

        controls: list = []
        desktop = not root_id and not root_name

        def walk(ctrl, level):
            if level > depth or len(controls) >= limit:
                return
            try:
                children = ctrl.GetChildren()
            except Exception:
                return
            for child in children:
                try:
                    controls.append(self._describe(child, level))
                except Exception:
                    continue
                if desktop and level == 1 and self._pid:
                    # 這個視窗是不是自己這一份 Aspen 的。標題認不出來：用 COM 存檔後標題仍是「Simulation 6」
                    try:
                        controls[-1]["mine"] = int(child.ProcessId) == self._pid
                    except Exception:
                        pass
                walk(child, level + 1)

        walk(node, 1)
        return _ok({"controls": controls, "count": len(controls),
                    "truncated": len(controls) >= limit})

    def ui_find(self, name: str | None = None, control_type: str | None = None,
                auto_id: str | None = None, sub_name: str | None = None,
                class_name: str | None = None, root_id: str | None = None,
                root_name: str | None = None, depth: int = 8,
                timeout: float = 3.0) -> dict:
        """找一個控制項。

        三種條件可以混用：名稱（正規表示式）、控制項型別、AutomationId。
        AutomationId 是最可靠的 —— 它不會因為介面語言或版本而變，
        Aspen 精靈的下拉選單就只能靠它認（cboDBSelect）。

        root_id／root_name 限定搜尋範圍。精靈開起來後一定要限定在精靈視窗內，
        否則會找到主視窗上同名的控制項。
        """
        ok, why = _interactive_desktop()
        if not ok:
            return _err("NO_INTERACTIVE_DESKTOP", why)
        try:
            auto = self._auto()
        except ImportError as exc:
            return _err("NO_UIAUTOMATION", repr(exc))
        try:
            scope = self._root(root_id, root_name) if (root_id or root_name)                 else None
        except BridgeError as exc:
            return _err(exc.code, exc.detail)

        kw: dict = {"searchDepth": depth}
        if name:
            kw["RegexName"] = name
        if auto_id:
            kw["AutomationId"] = auto_id
        if class_name:
            # Windows 的標準對話框類別是 #32770。檔案瀏覽視窗沒有固定標題
            # （會隨語言變），只能靠類別認。
            kw["ClassName"] = class_name
        if sub_name:
            # 子字串比對。用正規表示式也可以，但選項文字裡常有 + 這種
            # 會被當成語法的字元（"Hydronium ion H3O+"），SubName 沒這問題。
            kw["SubName"] = sub_name
        cls_name = (control_type or "") + "Control"
        try:
            if scope is not None:
                factory = getattr(scope, cls_name, None) or scope.Control
                ctrl = factory(**kw)
            else:
                cls = getattr(auto, cls_name, auto.Control)
                ctrl = cls(**kw)
            if not ctrl.Exists(timeout, 0.2):
                return _ok({"found": False})
            data = self._describe(ctrl)
            data["found"] = True
            return _ok(data)
        except Exception as exc:
            return _err("UI_ERROR", repr(exc))

    def ui_wait(self, name: str | None = None, auto_id: str | None = None,
                control_type: str | None = None, sub_name: str | None = None,
                root_id: str | None = None, timeout: float = 10.0) -> dict:
        """等一個控制項出現。和 ui_find 同樣的條件，只是等比較久。

        精靈換頁後要等下一頁的標題出現才能繼續。等待放在本地 ——
        若改成雲端每秒問一次，一次換頁就是好幾趟往返。
        """
        return self.ui_find(name=name, auto_id=auto_id, sub_name=sub_name,
                            control_type=control_type, root_id=root_id,
                            timeout=timeout)

    # 控制項上可以做的原始動作。每一個都只是一次 UI Automation 呼叫，
    # 這裡不做任何「先試 A 不行再試 B」的判斷 —— 那個順序是知識，在雲端。
    # 雲端要退回路徑時，用 batch 的 first_success 模式一次把整串送下來。
    def ui_act(self, control_id: str, action: str,
               text: str | None = None) -> dict:
        ok, why = _interactive_desktop()
        if not ok:
            return _err("NO_INTERACTIVE_DESKTOP", why)
        ctrl = self._ui_cache.get(control_id)
        if ctrl is None:
            return _err("UI_NOT_FOUND", control_id)
        auto = self._auto()
        try:
            if action == "read":
                return _ok(self._ui_read(ctrl))
            if action == "exists":
                return _ok({"exists": bool(ctrl.Exists(
                    float(text) if text else 1.0, 0.2))})
            if action == "parent":
                parent = ctrl.GetParentControl()
                if parent is None:
                    return _err("UI_NOT_FOUND", "no parent control")
                return _ok(self._describe(parent))
            if action == "invoke":
                ctrl.GetInvokePattern().Invoke()
            elif action == "click":
                ctrl.Click()
            elif action == "setfocus":
                ctrl.SetFocus()
            elif action == "sendkeys":
                # 送到這個控制項，不是送到目前焦點所在。核取方塊要用
                # "{Space}" 切換時，兩者結果不同 —— 全域送鍵會打到別的地方。
                ctrl.SendKeys(text or "", waitTime=0.8)
            elif action == "sendkeys_global":
                auto.SendKeys(text or "")
            elif action == "scroll_into_view":
                ctrl.GetScrollItemPattern().ScrollIntoView()
            elif action == "double_click":
                ctrl.DoubleClick()
            elif action == "coord_click":
                # 移動滑鼠到控制項中心點一下，再把游標移回原位。
                # 有些控制項三種 pattern 都不吃，只認真的滑鼠事件。
                # 還游標是禮貌：學生的滑鼠不該無故被搬走。
                self._coord_click(ctrl)
            elif action == "post_click":
                # 送 BM_CLICK 訊息給按鈕，完全不碰滑鼠。
                # Win32 對話框（重新初始化、確認視窗）的按鈕常常
                # 對 InvokePattern 沒反應，但吃這個。
                import win32gui
                handle = ctrl.NativeWindowHandle
                if not handle:
                    return _err("UI_ERROR", "this control has no window handle")
                win32gui.PostMessage(handle, 0x00F5, 0, 0)   # BM_CLICK
            elif action == "foreground":
                import win32gui
                handle = ctrl.NativeWindowHandle
                if not handle:
                    return _err("UI_ERROR", "this control has no window handle")
                win32gui.SetForegroundWindow(handle)
            elif action == "close_window":
                # 送 WM_CLOSE 給視窗本身，不找按鈕。用在「這個視窗有沒有
                # OK 都無所謂，反正要把它關掉」的場合 —— 例如匯出流程
                # 留下的確認視窗，找不到 OK 按鈕時不能就這樣放著，
                # 那會一直擋住同一條工作執行緒後面的所有動作。
                import win32con
                import win32gui
                handle = ctrl.NativeWindowHandle
                if not handle:
                    return _err("UI_ERROR", "this control has no window handle")
                win32gui.PostMessage(handle, win32con.WM_CLOSE, 0, 0)
            elif action == "settext":
                ctrl.GetValuePattern().SetValue(text or "")
            elif action == "select":
                ctrl.GetSelectionItemPattern().Select()
            elif action == "expand":
                ctrl.GetExpandCollapsePattern().Expand()
            elif action == "collapse":
                ctrl.GetExpandCollapsePattern().Collapse()
            elif action == "toggle":
                ctrl.GetTogglePattern().Toggle()
            elif action == "legacy_default":
                # 舊式 MSAA 介面。Aspen 的精靈有不少控制項沒有實作
                # 現代的 UI Automation pattern，只認這個。
                ctrl.GetLegacyIAccessiblePattern().DoDefaultAction()
            elif action == "legacy_select":
                ctrl.GetLegacyIAccessiblePattern().Select(
                    auto.AccessibleSelection.TakeFocus
                    | auto.AccessibleSelection.TakeSelection)
            else:
                return _err("UNKNOWN_ACTION", action)
            return _ok({"control_id": control_id, "action": action})
        except Exception as exc:
            return _err("UI_ERROR", repr(exc))

    @staticmethod
    def _coord_click(ctrl) -> None:
        import win32api
        import win32con
        rect = ctrl.BoundingRectangle
        cx = int(rect.left + (rect.right - rect.left) / 2)
        cy = int(rect.top + (rect.bottom - rect.top) / 2)
        old = win32api.GetCursorPos()
        win32api.SetCursorPos((cx, cy))
        win32api.mouse_event(win32con.MOUSEEVENTF_LEFTDOWN, cx, cy, 0, 0)
        time.sleep(0.05)
        win32api.mouse_event(win32con.MOUSEEVENTF_LEFTUP, cx, cy, 0, 0)
        time.sleep(0.05)
        win32api.SetCursorPos(old)

    def _ui_read(self, ctrl) -> dict:
        """讀一個控制項目前的狀態。

        沒有這個，雲端就沒辦法判斷「這個核取方塊勾了沒」「下拉選單現在選什麼」，
        也就寫不出精靈那種一步看一步的流程。每個屬性各自 try —— 不同控制項
        支援的 pattern 不一樣，讀不到就是沒有，不是錯誤。
        """
        out: dict = {}
        for key, get in (
            ("name", lambda: ctrl.Name),
            ("type", lambda: ctrl.ControlTypeName),
            ("auto_id", lambda: ctrl.AutomationId),
            ("enabled", lambda: bool(ctrl.IsEnabled)),
            ("offscreen", lambda: bool(ctrl.IsOffscreen)),
            ("rect", lambda: Bridge._rect(ctrl)),
            ("value", lambda: ctrl.GetValuePattern().Value),
            ("selected", lambda: bool(
                ctrl.GetSelectionItemPattern().IsSelected)),
            ("toggle", lambda: int(ctrl.GetTogglePattern().ToggleState)),
            ("expand", lambda: int(
                ctrl.GetExpandCollapsePattern().ExpandCollapseState)),
            ("legacy_value", lambda: ctrl.GetLegacyIAccessiblePattern().Value),
            ("legacy_state", lambda: int(
                ctrl.GetLegacyIAccessiblePattern().State)),
            ("hwnd", lambda: int(ctrl.NativeWindowHandle) or None),
            ("class_name", lambda: ctrl.ClassName),
            # 下拉選單目前選的項目。Aspen 精靈的幾個下拉選單既沒有
            # ValuePattern 也沒有 legacy value，只有這個讀得到 ——
            # 少了它，雲端就無法確認「到底選成功了沒」。
            ("selection", lambda: [i.Name for i in
                                   ctrl.GetSelectionPattern().GetSelection()]),
        ):
            try:
                out[key] = get()
            except Exception:
                pass
        return out

    # ══ 檔案系統（只限 AspenTech 工作區）═══════════════════════════════
    # 經濟評估算完沒有 COM 訊號，但 APEA 會在本機工作區寫出報表檔。
    # 雲端要看那些檔，只能透過這裡 —— 所以範圍鎖死在 %LOCALAPPDATA%\AspenTech，
    # 雲端不能藉這幾個 op 讀學生電腦上的其他東西。

    @staticmethod
    def _fs_roots() -> list:
        base = os.environ.get("LOCALAPPDATA") or ""
        return [os.path.normcase(os.path.realpath(os.path.join(base, "AspenTech")))] if base else []

    def _fs_allowed(self, path: str) -> bool:
        real = os.path.normcase(os.path.realpath(path))
        return any(real == root or real.startswith(root + os.sep)
                   for root in self._fs_roots())

    # ══ 行程狀態（只限 APEA 引擎）═══════════════════════════════════════
    # 經濟評估不在 AspenPlus.exe 裡算，而是另一個行程 IcarusAdapterExe.exe
    # （DCOM 啟動）再叫 iccost.exe。實測：點下 Economics Active 後引擎要花
    # 幾秒初始化，這時送出評估請求會整個遺失，事後沒有任何對話框或錯誤。
    # 雲端要知道引擎「在不在、閒不閒」才能決定何時送、何時重試。
    # 只回報這份白名單上的行程 —— 雲端不能拿這個 op 列學生電腦上的其他程式。
    _WATCHABLE = ("icarusadapterexe.exe", "iccost.exe")

    def engine_crashes(self, seconds: float = 600) -> dict:
        """最近 seconds 秒內 Aspen 計算引擎（apmain.exe）的當機記錄（Windows 應用程式記錄、事件 1000）。

        回報 2d73（2026-11-15）：BatchSep 讓 apmain.exe 在 acmexp.dll 裡當掉，GUI 自己重啟引擎、
        「calculation engine has unexpectedly shut down」對話框被 SuppressDialogs 藏起來；MCP 只看到
        沒有 Run-Status，就說成「輸入被拒」。只讀事件記錄，用 XML 的欄位名稱，跟系統語言無關。
        """
        import subprocess
        import re
        import xml.etree.ElementTree as ET
        ms = int(max(1.0, min(float(seconds), 86400.0)) * 1000)
        query = ("*[System[Provider[@Name='Application Error'] and (EventID=1000)"
                 " and TimeCreated[timediff(@SystemTime) <= {}]]]".format(ms))
        try:
            run = subprocess.run(["wevtutil", "qe", "Application", "/q:" + query, "/f:xml",
                                  "/rd:true", "/c:50"], capture_output=True, timeout=20,
                                 creationflags=0x08000000)
        except Exception as exc:
            return _err("EVENT_LOG", repr(exc)[:200])
        if run.returncode != 0:
            return _err("EVENT_LOG", run.stderr.decode("mbcs", errors="replace")[:200])
        text = run.stdout.decode("utf-8", errors="replace")
        ns = "{http://schemas.microsoft.com/win/2004/08/events/event}"
        crashes = []
        for chunk in re.findall(r"<Event .*?</Event>", text, flags=re.S):
            try:
                ev = ET.fromstring(chunk)
            except ET.ParseError:
                continue
            fields = {d.get("Name"): (d.text or "") for d in ev.iter(ns + "Data")}
            if fields.get("AppName", "").lower() != "apmain.exe":
                continue
            when = ev.find(ns + "System/" + ns + "TimeCreated")
            try:
                pid = int(fields.get("ProcessId", "0"), 16)
            except ValueError:
                pid = None
            crashes.append({"time_utc": when.get("SystemTime") if when is not None else None,
                            "module": fields.get("ModuleName"),
                            "module_path": fields.get("ModulePath"),
                            "module_version": fields.get("ModuleVersion"),
                            "exception_code": fields.get("ExceptionCode"),
                            "engine_pid": pid,
                            "engine_path": fields.get("AppPath")})
        return _ok({"seconds": seconds, "crashes": crashes})

    def proc_status(self, sample_s: float = 0.5) -> dict:
        """白名單行程有沒有在跑、CPU 多少（取樣 sample_s 秒，單核百分比）。"""
        import ctypes
        from ctypes import wintypes
        import win32process

        kernel32 = ctypes.windll.kernel32
        kernel32.OpenProcess.restype = wintypes.HANDLE
        QUERY_LIMITED = 0x1000

        def name_of(handle):
            buf = ctypes.create_unicode_buffer(1024)
            size = wintypes.DWORD(1024)
            if kernel32.QueryFullProcessImageNameW(handle, 0, buf, ctypes.byref(size)):
                return os.path.basename(buf.value).lower()
            return ""

        def times_of(handle):
            c, e, k, u = (wintypes.FILETIME() for _ in range(4))
            if not kernel32.GetProcessTimes(handle, ctypes.byref(c), ctypes.byref(e),
                                            ctypes.byref(k), ctypes.byref(u)):
                return None
            as_int = lambda ft: (ft.dwHighDateTime << 32) | ft.dwLowDateTime
            return as_int(c), as_int(k) + as_int(u)

        found = {}
        for pid in win32process.EnumProcesses():
            handle = kernel32.OpenProcess(QUERY_LIMITED, False, pid)
            if not handle:
                continue
            try:
                name = name_of(handle)
                if name in self._WATCHABLE:
                    t = times_of(handle)
                    if t:
                        found[pid] = (name, t[0], t[1])
            finally:
                kernel32.CloseHandle(handle)

        sample_s = max(0.1, min(float(sample_s), 3.0))
        time.sleep(sample_s)

        # FILETIME 是 1601 起算的 100ns
        now_ft = int((time.time() + 11644473600) * 1e7)
        out: dict = {n: [] for n in self._WATCHABLE}
        for pid, (name, created, cpu0) in found.items():
            handle = kernel32.OpenProcess(QUERY_LIMITED, False, pid)
            if not handle:
                continue
            try:
                t = times_of(handle)
            finally:
                kernel32.CloseHandle(handle)
            if not t:
                continue
            out[name].append({"pid": pid,
                              "cpu_pct": round((t[1] - cpu0) / 1e7 / sample_s * 100, 1),
                              "age_s": round((now_ft - created) / 1e7, 1)})
        return _ok({"processes": out, "sample_s": sample_s})

    # ══ Aspen 的強制回應對話框 ════════════════════════════════════════════
    # 2026-09-14 找到的真因：評估「沒啟動」時，Aspen 其實跳了一個強制回應
    # 對話框「Failed getting XML from Economic Evalution program」，主視窗被
    # 鎖住（停用）。這時所有對主視窗的 UIA 搜尋都卡 65 秒逾時，引擎閒著在等，
    # 沒人按 OK 就永遠卡著。
    #
    # 找對話框用 Win32（卡住時照樣可用），讀內容與按鈕用「只限這個對話框」
    # 的 UIA（實測 3 秒內回來，不會像整個主視窗那樣卡住）。要不要按、按哪個
    # 由雲端決定 —— 這裡只回報、並把按鈕快取起來給 ui_act 用。
    # 只看這個 bridge 自己開的那一份 Aspen。
    def ui_modal_dialogs(self) -> dict:
        """列出 Aspen 目前開著的強制回應對話框（標題、文字、按鈕）。"""
        if not self._pid:
            return _ok({"dialogs": [], "note": "not connected to Aspen yet"})
        # 螢幕鎖定、遠端桌面斷線時按不了按鈕，但視窗照樣列得到、文字照樣讀得到（2027-01-01 鎖定中實測）。整晚執行多半就是
        # 這個狀態，所以當機的視窗還是要找；一般對話框要按才有用，照舊回 NO_INTERACTIVE_DESKTOP。
        ok, why = _interactive_desktop()
        import win32con
        import win32gui
        import win32process

        candidates, lone = [], []

        def cb(hwnd, _):
            try:
                if not win32gui.IsWindowVisible(hwnd):
                    return True
                _, pid = win32process.GetWindowThreadProcessId(hwnd)
                if pid != self._pid:
                    return True
                owner = win32gui.GetWindow(hwnd, win32con.GW_OWNER)
                # 強制回應：有擁有者，而且擁有者被停用了
                if owner and not win32gui.IsWindowEnabled(owner):
                    candidates.append((hwnd, owner))
                # 介面自己當掉時的「Sorry, an error has occurred and Aspen Plus has to shut down」沒有擁有者，標題就是
                # Aspen Plus（主視窗的標題後面有版本和檔名）。2027-01-01 重建範例 membrane2 時跳出來，執行永遠等不到結束。
                elif win32gui.GetWindowText(hwnd).strip() == "Aspen Plus":
                    lone.append((hwnd, 0))
            except Exception:
                pass
            return True

        win32gui.EnumWindows(cb, None)

        dialogs, crashed = [], []
        for hwnd, owner in candidates + lone:
            entry = {"hwnd": int(hwnd), "owner_hwnd": int(owner),
                     "title": win32gui.GetWindowText(hwnd),
                     "texts": [], "buttons": []}
            try:
                auto = self._auto()
                dlg = auto.ControlFromHandle(hwnd)
                entry["id"] = self._cache(dlg)

                def walk(ctrl, depth):
                    if depth > 4:
                        return
                    for child in ctrl.GetChildren():
                        kind = child.ControlTypeName
                        name = (child.Name or "").strip()
                        if kind == "ButtonControl":
                            entry["buttons"].append({
                                "id": self._cache(child), "name": name,
                                "auto_id": child.AutomationId or ""})
                            continue          # 按鈕裡的文字（例如 "_OK"）不算訊息
                        if kind == "TitleBarControl":
                            continue          # 標題列的「關閉」「系統」不是對話框內容
                        if kind == "TextControl" and name:
                            entry["texts"].append(name)
                        walk(child, depth + 1)

                walk(dlg, 1)
            except Exception as exc:
                entry["read_error"] = repr(exc)[:200]
            if not entry["texts"]:          # 螢幕鎖定或遠端斷線時 UIA 讀不到；標準對話框的文字用 Win32 還讀得到
                def grab(child, _):
                    if win32gui.GetClassName(child) == "Static" and win32gui.GetWindowText(child).strip():
                        entry["texts"].append(win32gui.GetWindowText(child).strip())
                    return True
                try:
                    win32gui.EnumChildWindows(hwnd, grab, None)
                except Exception:
                    pass
            if owner:
                dialogs.append(entry)
            elif re.search(r"has to shut down|unexpected error", " ".join(entry["texts"]), re.I):
                crashed.append(entry)
        crashed += [d for d in dialogs if re.search(r"unexpected error", " ".join(d["texts"]), re.I)]
        if not ok and not crashed:
            return _err("NO_INTERACTIVE_DESKTOP", why)
        return _ok({"dialogs": dialogs, "crashed": crashed})

    def clock(self) -> dict:
        """本機時間。雲端要拿「點下按鈕那一刻」跟檔案時間比，就先問這個。"""
        return _ok({"now": time.time()})

    def fs_wait(self, pattern: str, newer_than: float, quiet_s: float = 1.0,
                timeout_s: float = 20.0) -> dict:
        """等一個符合 pattern 的檔案：修改時間比 newer_than 新，而且它所在的
        目錄已經連續 quiet_s 秒沒有新寫入（代表那一批檔寫完了）。

        pattern 可以含環境變數與萬用字元。等待放在本地，理由和 run_status
        一樣：雲端每秒問一次會是幾十趟往返。等多久由雲端決定。
        """
        roots = self._fs_roots()
        if not roots:
            return _err("FS_UNAVAILABLE", "LOCALAPPDATA not found")
        expanded = os.path.expandvars(pattern)
        if not self._fs_allowed(os.path.dirname(expanded.split("*")[0]) or expanded):
            return _err("FS_FORBIDDEN", "only paths under %LOCALAPPDATA%\\AspenTech are allowed")
        start = time.monotonic()
        timeout_s = max(0.0, min(float(timeout_s), 50.0))
        newer_than = float(newer_than)
        latest: list = []
        while True:
            latest = []
            for path in glob.glob(expanded):
                if not self._fs_allowed(path):
                    continue
                try:
                    mtime = os.path.getmtime(path)
                except OSError:
                    continue
                latest.append((mtime, path))
                if mtime <= newer_than:
                    continue
                folder = os.path.dirname(path)
                newest = mtime
                try:
                    for entry in os.scandir(folder):
                        try:
                            newest = max(newest, entry.stat().st_mtime)
                        except OSError:
                            pass
                except OSError:
                    continue
                if time.time() - newest >= quiet_s:
                    return _ok({"found": True, "path": path, "dir": folder,
                                "mtime": mtime, "after_s": round(mtime - newer_than, 2),
                                "waited_s": round(time.monotonic() - start, 2)})
            if time.monotonic() - start >= timeout_s:
                latest.sort(reverse=True)
                return _ok({"found": False,
                            "waited_s": round(time.monotonic() - start, 2),
                            "candidates": [{"path": p_, "age_vs_baseline_s": round(m - newer_than, 1)}
                                           for m, p_ in latest[:5]]})
            time.sleep(0.2)

    def fs_list(self, pattern: str, limit: int = 20) -> dict:
        """列出符合 pattern 的檔案，新的在前（限 AspenTech 工作區）。"""
        expanded = os.path.expandvars(pattern)
        if not self._fs_allowed(os.path.dirname(expanded.split("*")[0]) or expanded):
            return _err("FS_FORBIDDEN", "only paths under %LOCALAPPDATA%\\AspenTech are allowed")
        files = []
        for path in glob.glob(expanded):
            if not self._fs_allowed(path) or not os.path.isfile(path):
                continue
            try:
                st = os.stat(path)
            except OSError:
                continue
            files.append({"path": path, "mtime": st.st_mtime, "size": st.st_size})
        files.sort(key=lambda f: f["mtime"], reverse=True)
        return _ok({"files": files[:max(1, min(int(limit), 200))],
                    "total": len(files)})

    def fs_read_text(self, path: str, max_bytes: int = 400000,
                     encoding: str = "cp1252") -> dict:
        """讀一個文字檔（限 AspenTech 工作區）。APEA 的報表是 cp1252。"""
        expanded = os.path.expandvars(path)
        if not self._fs_allowed(expanded):
            return _err("FS_FORBIDDEN", "only paths under %LOCALAPPDATA%\\AspenTech are allowed")
        if not os.path.isfile(expanded):
            return _err("FILE_NOT_FOUND", expanded)
        size = os.path.getsize(expanded)
        with open(expanded, "rb") as fh:
            raw = fh.read(max(0, min(int(max_bytes), 2000000)))
        return _ok({"path": expanded, "size": size, "truncated": size > len(raw),
                    "text": raw.decode(encoding, errors="replace")})

    def read_table(self, path: str, sheet: str | None = None,
                   max_rows: int = 400, max_cols: int = 40,
                   open_timeout_s: float = 20.0) -> dict:
        """把試算表讀成純資料回傳。

        經濟分析的結果是匯出成 .xlsx 的，檔案在學生電腦上，雲端看不到。
        所以要有一個動作把內容取回去。

        這裡只做「把儲存格變成資料」這件事 —— 哪一欄是總資本支出、
        哪個數字要拿來比較，那是雲端的判斷，不在這裡。

        **開檔這一步實測過真的會卡住。**「Send to Excel/ASW」會把剛匯出
        的檔案在 Excel 裡開起來（沒有勾選項可以關掉這個行為），export
        回報完成的時候只確認了 GUI 對話框關了，不保證 OS 層那個檔案已經
        真的寫完、鎖也放掉了。剛匯出完立刻讀，實測撞過一次：
        `openpyxl.load_workbook` 卡住不動，過了 30 分鐘（外部逾時）才
        中止；手動重試一次，同一個檔案幾乎立刻就讀成功。橋接層是單執行
        緒，這裡卡住等於卡住後面每一個呼叫，不能沒有上限。

        開檔放進背景執行緒、限時等待；逾時或讀到壞掉的檔案就短暫等待
        後重試（檔案通常在幾秒內就穩定），重試用完才把逾時／錯誤回報
        出去 —— 讓卡住的執行緒繼續留在背景（daemon，不會擋 process
        結束），橋接層本身不再被它卡住。
        """
        try:
            import openpyxl
        except ImportError as exc:
            return _err("NO_OPENPYXL", repr(exc))
        if not os.path.isfile(path):
            return _err("FILE_NOT_FOUND", path)

        book = None
        last_err: Exception | None = None
        for attempt in range(3):
            slot: dict = {}

            def _load():
                try:
                    slot["book"] = openpyxl.load_workbook(
                        path, data_only=True, read_only=True)
                except Exception as exc:
                    slot["error"] = exc

            worker = threading.Thread(target=_load, daemon=True)
            worker.start()
            worker.join(open_timeout_s)
            if worker.is_alive():
                last_err = TimeoutError(
                    "no response for more than {:.0f} seconds while opening".format(open_timeout_s))
            elif "error" in slot:
                last_err = slot["error"]
            else:
                book = slot.get("book")
                break
            if attempt < 2:
                time.sleep(2.0)
        if book is None:
            return _err("READ_ERROR" if not isinstance(last_err, TimeoutError)
                        else "READ_TIMEOUT",
                        "{} (the file may not be completely written yet, or it is locked; wait a few seconds and try again: {!r})"
                        .format(repr(last_err), path))
        try:
            names = list(book.sheetnames)
            targets = [sheet] if sheet else names
            out: dict = {}
            for name in targets:
                if name not in names:
                    continue
                rows = []
                for row in book[name].iter_rows(max_row=max_rows,
                                                max_col=max_cols,
                                                values_only=True):
                    if any(c is not None for c in row):
                        rows.append([c for c in row])
                out[name] = rows
            return _ok({"path": path, "sheets": names, "data": out})
        finally:
            try:
                book.close()
            except Exception:
                pass

    def sleep(self, seconds: float) -> dict:
        """在本地等一段時間。

        看起來像是不該存在的動作，但沒有它更糟：Aspen 的精靈在點擊之間需要
        真實的延遲（原程式有 24 處 time.sleep），若改成雲端等待，每一次延遲
        都要多一趟網路往返，81 次互動會變成兩百多趟。

        等多久由雲端決定，橋接層只是照做。上限 60 秒，避免編排寫錯就卡死。
        """
        secs = max(0.0, min(float(seconds), 60.0))
        time.sleep(secs)
        return _ok({"slept": secs})

    # ══ 元件資料庫（唯讀）═══════════════════════════════════════════
    # Aspen 把物性資料庫（APV140 等）放在自己的 SQL Server LocalDB 執行個體
    # （AspenInstance40＝V14、AspenInstance41＝V15…，一個 Aspen 版本一個）。
    # Aspen 開著的時候，那個執行個體是 Aspen 自己用 sqlservr.exe 啟動的，
    # 用 LocalDB 的名稱（(localdb)\AspenInstance40）連會失敗（"SQL Server
    # 處理序無法啟動"），但直接連它的具名管道可以。所以做法是：找出正在跑的
    # sqlservr.exe、從命令列取出管道名稱、用 Windows 內建的 SQLOLEDB 驅動
    # 經 ADO 連上去 —— 不需要額外安裝任何套件。只執行這裡寫死的 SELECT，
    # 使用者的文字一律當參數，不會拼進 SQL。
    _DB_CACHE: dict = {}

    @staticmethod
    def _db_pipe_candidates() -> list:
        """正在跑的 Aspen LocalDB 執行個體：[(執行個體編號, 管道名稱), ...]。"""
        import re
        import win32com.client as w32
        bs = chr(92)
        found = []
        wmi = w32.GetObject("winmgmts:")
        for proc in wmi.ExecQuery("select CommandLine from Win32_Process where Name='sqlservr.exe'"):
            cmd = proc.CommandLine or ""
            pipe = re.search(r"-sLOCALDB#([0-9A-Fa-f]+)", cmd)
            inst = re.search(r"AspenInstance(\d+)", cmd)
            if pipe and inst:
                found.append((inst.group(1), "np:" + bs + bs + "." + bs + "pipe" + bs + "LOCALDB#"
                              + pipe.group(1) + bs + "tsql" + bs + "query"))
        return found

    def _wanted_instance(self) -> str | None:
        """要用哪一版 Aspen 的資料庫：這份橋接層連的那一版（ProgID 的編號）。"""
        import re
        m = re.search(r"Apwn\.Document\.(\d+)", self._progid or "")
        if m:
            return m.group(1)
        try:
            import winreg
            with winreg.OpenKey(winreg.HKEY_CLASSES_ROOT, "Apwn.Document" + chr(92) + "CurVer") as k:
                m = re.search(r"Apwn\.Document\.(\d+)", str(winreg.QueryValue(k, None)))
                return m.group(1) if m else None
        except OSError:
            return None

    def _db_connect(self):
        """回傳 (ADO 連線, 資料庫名稱, 執行個體編號)；失敗丟 RuntimeError(原因)。"""
        import win32com.client as w32
        cands = self._db_pipe_candidates()
        if not cands:
            raise RuntimeError(
                "Aspen's component database is not running: it is started "
                "together with Aspen, so open or create a model first "
                "(open_project / new_project) and try again")
        want = self._wanted_instance()
        pick = next((c for c in cands if c[0] == want), None)
        if pick is None:
            if want:
                # 版本不同、資料庫內容也不同：寧可說連不上，也不拿別版的資料騙人
                raise RuntimeError(
                    "No component database is running for this Aspen version "
                    "({}); running: {}".format(want, ", ".join(c[0] for c in cands)))
            pick = cands[0]
        cached = Bridge._DB_CACHE.get(pick[1])
        if cached is not None:
            try:
                if cached[0].State == 1:
                    return cached[0], cached[1], pick[0]
            except Exception:
                pass
            Bridge._DB_CACHE.pop(pick[1], None)
        # 2026-11-15 回報 3822：只回最後一個驅動的錯。MSOLEDBSQL（18 版）沒裝時，加了
        # 「Use Encryption for Data=Optional」的字串回「初始化字串的格式與 OLE DB 規格不相符」，
        # 把 SQLOLEDB 真正的失敗原因蓋掉了。現在每個驅動的錯都回；Optional 只有 19 版認得
        # （19 不加會回 Encryption not supported），18 版不加（預設不加密）。
        errors = []
        for prov, extra in (("SQLOLEDB", ""),
                            ("MSOLEDBSQL19", "Use Encryption for Data=Optional;"),
                            ("MSOLEDBSQL", "")):
            conn = w32.Dispatch("ADODB.Connection")
            conn.ConnectionTimeout = 15
            text = ("Provider=" + prov + ";Data Source=" + pick[1]
                    + ";Integrated Security=SSPI;" + extra)
            try:
                conn.Open(text)
            except Exception as exc:
                errors.append(prov + ": " + _db_error_text(exc))
                continue
            # 回報 5e11／ab42：開得起來、第一個查詢才丟「類別未登錄」（少了 CommonProgramFiles 時），
            # 以前這裡沒接住，回的是沒頭沒尾的 com_error。
            try:
                rs = conn.Execute("select name from sys.databases where name like 'APV[0-9]%'")[0]
                names = []
                while not rs.EOF:
                    names.append(rs.Fields(0).Value)
                    rs.MoveNext()
            except Exception as exc:
                errors.append(prov + " (opened, first query failed): " + _db_error_text(exc))
                try:
                    conn.Close()
                except Exception:
                    pass
                continue
            if not names:
                conn.Close()
                raise RuntimeError("The Aspen SQL instance has no APV<version> pure-component database")
            conn.Execute("use [" + names[0] + "]")
            Bridge._DB_CACHE[pick[1]] = (conn, names[0])
            return conn, names[0], pick[0]
        raise RuntimeError("Could not open Aspen's component database (" + pick[1] + "): "
                           + " | ".join(errors))

    @staticmethod
    def _db_rows(conn, sql: str, params: list) -> list:
        """參數化查詢（ADO，位置參數 ?）。整數與字串兩種。"""
        import win32com.client as w32
        cmd = w32.Dispatch("ADODB.Command")
        cmd.ActiveConnection = conn
        cmd.CommandText = sql
        for i, val in enumerate(params):
            if isinstance(val, int):
                cmd.Parameters.Append(cmd.CreateParameter("p%d" % i, 3, 1, 0, val))
            else:
                cmd.Parameters.Append(cmd.CreateParameter("p%d" % i, 202, 1, 200, str(val)))
        rs = cmd.Execute()[0]
        rows = []
        while not rs.EOF:
            rows.append([rs.Fields(k).Value for k in range(rs.Fields.Count)])
            rs.MoveNext()
        return rows

    def component_search(self, query: str, limit: int = 10) -> dict:
        """在 Aspen 的物性資料庫裡找元件：名稱、分子式、CAS 號、別名都可以。

        排序：完全相同的名稱 → 完全相同的分子式或 CAS → 完全相同的別名 →
        名稱開頭 → 分子式開頭 → 名稱包含 → 其他別名包含。另外把 - 空白 _ 拿掉
        再比一次（名稱完全相同也算排第一），所以 NPENTANE、n pentane 找得到 N-PENTANE。
        """
        text = str(query or "").strip()
        if not text:
            return _err("BAD_ARGS", "query is empty")
        text = text[:80]
        limit = max(1, min(int(limit), 25))
        if not any(ch not in "- _" for ch in text):
            return _err("BAD_ARGS", "query has no letters or digits")
        try:
            conn, dbname, inst = self._db_connect()
        except RuntimeError as exc:
            return _err("DB_UNAVAILABLE", str(exc))
        except Exception as exc:
            return _err("DB_UNAVAILABLE", "Could not reach Aspen's component database: " + repr(exc)[:160])

        def like_escape(s: str) -> str:
            return s.replace("[", "[[]").replace("%", "[%]").replace("_", "[_]")

        plain = like_escape(text)
        squeezed = like_escape("".join(ch for ch in text if ch not in "- _"))
        v = "identifierValue"
        sq = "replace(replace(replace(identifierValue,'-',''),' ',''),'_','')"
        rank = (
            "case when identifierName='NAME' and (" + v + " like ? or " + sq + " like ?) then 0 "
            "when identifierName in ('ALIAS','CASRN') and " + v + " like ? then 1 "
            "when identifierName='SYNONYM' and " + v + " like ? then 2 "
            "when identifierName='NAME' and " + v + " like ? then 3 "
            "when identifierName='ALIAS' and " + v + " like ? then 4 "
            "when identifierName='NAME' and " + v + " like ? then 5 "
            "when identifierName='NAME' and " + sq + " like ? then 5 "
            "else 6 end")
        sql = (
            "select top (?) compoundId, min(r) from ("
            "select compoundId, " + rank + " as r from CompoundsIdentifiers "
            "where identifierName in ('NAME','ALIAS','CASRN','SYNONYM') and ("
            + v + " like ? or " + sq + " like ?)) t "
            "group by compoundId order by min(r), compoundId")
        try:
            params = [limit + 1, plain, squeezed, plain, plain, plain + "%", plain + "%", "%" + plain + "%",
                      "%" + squeezed + "%", "%" + plain + "%", "%" + squeezed + "%"]
            hits = self._db_rows(conn, sql, params)
            more = len(hits) > limit
            hits = hits[:limit]
            ids = [int(h[0]) for h in hits]
            out = []
            if ids:
                inlist = ",".join(str(i) for i in ids)          # 整數，不是使用者的文字
                idrows = self._db_rows(
                    conn, "select compoundId, identifierName, identifierValue from CompoundsIdentifiers "
                    "where compoundId in (" + inlist + ") and identifierName in ('NAME','ALIAS','CASRN','SYNONYM') "
                    "order by compoundId, identifierIndex", [])
                banks = self._db_rows(
                    conn, "select distinct p.compoundId, d.dbName from DatabankCompoundsIdentifiersPure p "
                    "join Databanks d on d.dbId = p.databankIndex where p.compoundId in (" + inlist + ")", [])
                info: dict = {i: {"name": None, "formula": None, "cas": None, "synonyms": [], "databanks": []} for i in ids}
                for cid, kind, val in idrows:
                    rec = info[int(cid)]
                    if kind == "NAME":
                        rec["name"] = val
                    elif kind == "ALIAS":
                        rec["formula"] = val
                    elif kind == "CASRN":
                        rec["cas"] = val
                    elif len(rec["synonyms"]) < 6:
                        rec["synonyms"].append(val)
                for cid, bank in banks:
                    info[int(cid)]["databanks"].append(bank)
                for h in hits:
                    rec = info[int(h[0])]
                    rec["match_rank"] = int(h[1])
                    out.append(rec)
        except Exception as exc:
            Bridge._DB_CACHE.clear()
            return _err("DB_ERROR", repr(exc)[:200])
        return _ok({"query": text, "database": dbname, "instance": inst, "matches": out,
                    "count": len(out), "more": more})

    # ══ 問題回報要帶回的資料（2026-10-20）═════════════════════════════
    # 回報送到雲端之後，管理者看不到學生的電腦。以前真正卡住處理的是缺資訊：agent 日誌、
    # bridge／agent 是哪一版、有幾個 AspenPlus 行程、事件記錄裡的崩潰、出問題的模型檔。
    # report_env 把前幾項收成一份快照；report_file 把模型檔分段送回去（學生同意才會被叫到）。
    _REPORT_EXT = (".bkp", ".apw", ".apwz", ".inp")
    _REPORT_MAX_BYTES = 40 * 1024 * 1024
    _REPORT_CHUNK_MAX = 1500000

    @staticmethod
    def _file_facts(path: str) -> dict:
        import hashlib
        facts = {"file": os.path.basename(path)}
        try:
            st = os.stat(path)
            facts.update(size=st.st_size, mtime=time.strftime("%Y-%m-%d %H:%M:%S", time.localtime(st.st_mtime)))
            with open(path, "rb") as fh:
                facts["sha1"] = hashlib.sha1(fh.read()).hexdigest()
        except OSError as exc:
            facts["error"] = repr(exc)[:80]
        return facts

    @staticmethod
    def _log_tail(lines: int) -> tuple:
        """agent 的工作日誌最後幾行（今天的，沒有就最近的一份）。回 (檔名, 文字, 日誌檔清單)。"""
        folder = os.environ.get("ASPEN_LOG_DIR") or os.path.join(os.path.dirname(os.path.abspath(__file__)), "logs")
        try:
            names = sorted(n for n in os.listdir(folder) if n.startswith("agent-") and n.endswith(".log"))
        except OSError:
            return None, "", []
        if not names:
            return None, "", []
        today = "agent-{}.log".format(time.strftime("%Y-%m-%d"))
        pick = today if today in names else names[-1]
        try:
            with open(os.path.join(folder, pick), "rb") as fh:
                fh.seek(0, os.SEEK_END)
                size = fh.tell()
                fh.seek(max(0, size - 200000))
                text = fh.read().decode("utf-8", errors="replace")
        except OSError:
            return pick, "", names[-5:]
        return pick, "\n".join(text.splitlines()[-max(1, min(int(lines), 400)):]), names[-5:]

    @staticmethod
    def _recent_aspen_crashes() -> list:
        """事件記錄（應用程式、事件 1000）最近 24 小時 Aspen 相關的崩潰：時間、程式、模組、例外碼。"""
        import subprocess
        import xml.etree.ElementTree as ET
        try:
            out = subprocess.run(
                ["wevtutil", "qe", "Application", "/q:*[System[(EventID=1000) and TimeCreated[timediff(@SystemTime) <= 86400000]]]",
                 "/c:80", "/rd:true", "/f:xml"],
                capture_output=True, timeout=12, creationflags=0x08000000).stdout.decode("utf-8", errors="replace")
        except Exception:
            return []
        found = []
        try:
            root = ET.fromstring("<root>" + out + "</root>")
        except ET.ParseError:
            return []
        ns = "{http://schemas.microsoft.com/win/2004/08/events/event}"
        for ev in root.iter(ns + "Event"):
            data = [(d.text or "") for d in ev.iter(ns + "Data")]
            if len(data) < 7 or "aspen" not in data[0].lower():
                continue
            stamp = ev.find(ns + "System/" + ns + "TimeCreated")
            found.append({"time": (stamp.get("SystemTime") if stamp is not None else "")[:19], "app": data[0],
                          "module": data[3], "code": data[6]})
            if len(found) >= 15:
                break
        return found

    def report_env(self, log_lines: int = 60, crashes: bool = False) -> dict:
        import platform
        here = os.path.dirname(os.path.abspath(__file__))
        env = {"bridge": self._file_facts(os.path.abspath(__file__)),
               "agent": self._file_facts(os.path.join(here, "agent.py")),
               "python": sys.version.split()[0], "platform": platform.platform(),
               "session_name": os.environ.get("SESSIONNAME"), "temp_dir": tempfile.gettempdir(),
               "model_path": self._path, "restored_env": RESTORED_ENV}
        try:
            import ctypes
            lang = int(ctypes.windll.kernel32.GetUserDefaultUILanguage())
            env["ui_language"] = "0x{:04x}".format(lang)
        except Exception:
            env["ui_language"] = None
        aspen = {"progid": self._progid, "connected": self.app is not None, "pid": self._pid}
        if self.app is not None:
            try:
                aspen["visible"] = bool(self.app.Visible)
            except Exception as exc:
                aspen["visible"] = "error: " + repr(exc)[:60]
        env["aspen"] = aspen
        procs = []
        try:
            import win32com.client as w32
            for pr in w32.GetObject("winmgmts:").ExecQuery(
                    "select ProcessId, CreationDate, SessionId, CommandLine from Win32_Process where Name='AspenPlus.exe'"):
                procs.append({"pid": pr.ProcessId, "created": str(pr.CreationDate)[:14], "session_id": pr.SessionId,
                              "command_tail": (pr.CommandLine or "")[-70:]})
        except Exception as exc:
            procs = [{"error": repr(exc)[:80]}]
        env["aspen_processes"] = procs
        name, tail, names = self._log_tail(log_lines)
        env["log_file"], env["log_tail"], env["log_files"] = name, tail, names
        if crashes:
            env["crashes"] = self._recent_aspen_crashes()
        return _ok(env)

    def report_file(self, path: str, offset: int = 0, length: int = 1048576, delete_after: bool = False) -> dict:
        """把一個檔案的一段（base64）送回去。只有兩種檔案可以讀：目前開著的模型檔，
        和回報流程自己匯出到暫存資料夾的副本（檔名 aspen_report_ 開頭）。副檔名也有白名單、
        大小有上限。其他一律拒絕 —— 這個動作不是讓雲端隨便取學生電腦上的檔案。"""
        import base64
        import hashlib
        try:
            p = os.path.abspath(os.path.expandvars(str(path)))
        except Exception:
            return _err("FS_FORBIDDEN", "bad path")
        tmp = os.path.abspath(tempfile.gettempdir())
        is_snapshot = (os.path.normcase(os.path.dirname(p)) == os.path.normcase(tmp)
                       and os.path.basename(p).lower().startswith("aspen_report_"))
        is_open = bool(self._path) and os.path.normcase(p) == os.path.normcase(os.path.abspath(self._path))
        if os.path.splitext(p)[1].lower() not in self._REPORT_EXT or not (is_snapshot or is_open):
            return _err("FS_FORBIDDEN", "only the open model file or this report's own snapshot can be read")
        if not os.path.isfile(p):
            if delete_after and is_snapshot:
                side = os.path.splitext(p)[0] + "Cost"
                if os.path.isdir(side):
                    import shutil
                    shutil.rmtree(side, ignore_errors=True)
            return _err("FILE_NOT_FOUND", p)
        if is_snapshot and int(offset) == 0:
            # Aspen 有時在 Export 返回後才把檔寫完：等大小不再變動（最多 4 秒）再算 sha256
            last = -1
            for _ in range(8):
                now = os.path.getsize(p)
                if now == last:
                    break
                last = now
                time.sleep(0.5)
        size = os.path.getsize(p)
        if size > self._REPORT_MAX_BYTES:
            return _err("FILE_TOO_LARGE", "{} bytes; the limit is {}".format(size, self._REPORT_MAX_BYTES))
        offset = max(0, int(offset))
        length = max(0, min(int(length), self._REPORT_CHUNK_MAX))
        out = {"path": p, "size": size, "offset": offset}
        try:
            if offset == 0:
                h = hashlib.sha256()
                with open(p, "rb") as fh:
                    for block in iter(lambda: fh.read(1 << 20), b""):
                        h.update(block)
                out["sha256"] = h.hexdigest()
            with open(p, "rb") as fh:
                fh.seek(offset)
                chunk = fh.read(length)
        except OSError as exc:
            return _err("COM_ERROR", repr(exc))
        out["data"] = base64.b64encode(chunk).decode("ascii")
        out["eof"] = offset + len(chunk) >= size
        if delete_after and is_snapshot and out["eof"] or (delete_after and is_snapshot and length == 0):
            try:
                os.remove(p)
                out["deleted"] = True
            except OSError:
                out["deleted"] = False
            # Aspen 匯出時會在旁邊留一個「<檔名>Cost」資料夾（實測 2026-10-20），是匯出的副產品，一起清掉
            side = os.path.splitext(p)[0] + "Cost"
            if os.path.isdir(side) and os.path.basename(side).lower().startswith("aspen_report_"):
                import shutil
                shutil.rmtree(side, ignore_errors=True)
        return _ok(out)

    # ══ 派送 ════════════════════════════════════════════════════════
    OPS = (
        "connect", "create_file", "open_file", "save", "close", "app_prop",
        "engine_files", "attach_workbook",
        "get", "set", "children", "subtree", "add_element", "remove_element",
        "row",
        "run", "run_status", "reinit", "get_log",
        "ui_tree", "ui_find", "ui_wait", "ui_act", "sleep", "read_table",
        "clock", "fs_wait", "fs_list", "fs_read_text", "proc_status", "engine_crashes",
        "ui_modal_dialogs", "component_search", "report_env", "report_file", "inp_clean", "inp_outline",
        "activate", "model_library",
    )

    def _guard_call(self) -> None:
        """記下這次呼叫的開始時間；看守的執行緒還沒有就開一條。"""
        self._in_call = time.monotonic()
        if self._guard is None:
            self._guard = threading.Thread(target=self._guard_loop, name="aspen-guard", daemon=True)
            self._guard.start()

    def _guard_loop(self) -> None:
        """呼叫卡住又看到「An unexpected error has occurred. An error log has been generated in …ProcessDump….dmp」：那份 Aspen 已經壞了，
        視窗不關呼叫永遠不回來（2027-01-01 重建 Getting Started 固體範例時五個連線各卡了半小時）。按「確定」也只是讓它結束，
        所以直接結束那個行程，呼叫就立刻以 RPC 錯誤回來、伺服器說明 Aspen 當掉了。只看 Win32 視窗，不碰 COM。"""
        while True:
            time.sleep(3)
            began, pid = self._in_call, self._pid
            if (self._run_done is not None and not self._run_done.is_set()) or (began and time.monotonic() - began > 5):
                try:
                    self._excel_macros_off = _excel_notice() or self._excel_macros_off
                except Exception:
                    pass
            if not began or not pid or time.monotonic() - began < 12:
                continue
            try:
                if _fault_window(pid) and self._in_call == began:
                    _kill_pid(pid)
            except Exception:
                pass

    def execute(self, op: str, args: dict | None = None) -> dict:
        if op == "batch":
            return self.batch(**(args or {}))
        if op not in self.OPS:
            return _err("UNKNOWN_OP", op)
        self.op_count += 1
        if op in _STRUCTURE_OPS or op == "set" and not str((args or {}).get("path")).startswith(
                ("\\Data\\Blocks\\", "\\Data\\Streams\\")):
            self._long_options.clear()      # 物流、成分、區塊的清單可能變了
        if op in _UI_OPS:
            _BANNER.touch()          # 要動畫面了：提醒學生別碰滑鼠
        if op not in ("sleep", "fs_wait", "ui_wait"):
            self._guard_call()
        try:
            return getattr(self, op)(**(args or {}))
        except TypeError as exc:
            return _err("BAD_ARGS", repr(exc))
        except Exception as exc:
            return _err("COM_ERROR", repr(exc))
        finally:
            self._in_call = None

    def batch(self, ops: list, stop_on_error: bool = True,
              mode: str | None = None) -> dict:
        """一次送多個動作。mode 決定遇到成敗時要不要繼續。

            all            全部做完，不管成敗
            stop_on_error  失敗就停（預設）
            first_success  **成功就停** —— 給退回路徑用

        first_success 是為了 GUI 而加的。Aspen 精靈裡有些控制項只認舊式的
        MSAA 介面，有些只認現代 pattern，程式要「先試 Invoke，不行試
        DoDefaultAction，再不行用點的」。若每一次嘗試都要一趟往返，
        81 次互動就會變成兩百多趟。

        順序仍然由雲端決定，橋接層只是照著做到第一個成功為止 ——
        那是控制流程，不是判斷該用哪個方法。
        """
        if mode is None:
            mode = "stop_on_error" if stop_on_error else "all"
        if mode not in ("all", "stop_on_error", "first_success"):
            return _err("BAD_ARG", "mode must be all, stop_on_error or first_success")

        results = []
        for item in ops:
            res = self.execute(item.get("op"), item.get("args"))
            results.append(res)
            if mode == "stop_on_error" and not res["ok"]:
                break
            if mode == "first_success" and res["ok"]:
                break
        succeeded = next((i for i, r in enumerate(results) if r["ok"]), None)
        return _ok({"results": results, "executed": len(results),
                    "mode": mode, "first_ok": succeeded})
