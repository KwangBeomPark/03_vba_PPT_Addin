"""
Live verification for the v1.3 UX features of PL Tools:
  1. result feedback (the last-result text the add-in records; the ribbon no
     longer shows it)
  2. one Ctrl+Z per command (Application.Run path; with --keys also a real ribbon click)
  3. with --keys only: keytips drive the ribbon (Highlight: Minus and Copy Slide)
  4. Copy Slide as PNG places CF_BITMAP and the registered PNG format
  5. update button label state and the asynchronous daily check (start-up path)

Icons are verified by scripts/Test-Icons.ps1 and keytip assignment, read-only,
by scripts/test_adjust_tools_live.py. Use --keys only while nobody else is using
the PC: it brings PowerPoint to the front and sends keystrokes.

Precondition: PowerPoint is closed. Under test is the newest
release\\PLToolsPPTAddin_v<x_y_z>.ppam, loaded under a scratch name with
installed PL Tools add-ins unloaded for the session only.

Side effects: replaces the clipboard contents; temporarily rewrites
%LOCALAPPDATA%\\PLToolsPPTAddin\\update-check.ini and restores it afterwards;
makes one unauthenticated request to the public GitHub releases API.
Keystrokes are sent only while PowerPoint is the verified foreground window.
"""
import ctypes
import gc
import io
import os
import re
import shutil
import subprocess
import sys
import tempfile
import time
import threading
import xml.etree.ElementTree as ET
import zipfile
from datetime import datetime

import win32api
import win32clipboard
import win32con
import win32gui
import win32process
import win32com.client
from PIL import Image

sys.stdout.reconfigure(encoding="utf-8")

REPO = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
RED = 220 + 50 * 256 + 50 * 65536
DOWN, UP = "↓", "↑"
STATE_PATH = os.path.join(os.environ["LOCALAPPDATA"], "PLToolsPPTAddin", "update-check.ini")
CLIPBOARD_MARKER = "PLTOOLS_CLIPBOARD_MARKER"
SCRATCH = "PLToolsPPTAddin_v9_9_4"
# Keystroke tests steal focus and type into PowerPoint; opt in only on an idle PC.
USE_KEYS = "--keys" in sys.argv[1:]
results = []


def record(name, ok, detail):
    results.append((name, ok, detail))
    print(f"  -> {'PASS' if ok else 'FAIL'}: {name} | {detail}")


def latest_ppam():
    rel = os.path.join(REPO, "release")
    files = [f for f in os.listdir(rel) if re.match(r"PLToolsPPTAddin_v\d+_\d+_\d+\.ppam$", f)]
    key = lambda f: tuple(int(x) for x in re.findall(r"\d+", f))
    return os.path.join(rel, max(files, key=key))


def process_image_name(pid):
    handle = ctypes.windll.kernel32.OpenProcess(0x1000, False, pid)  # PROCESS_QUERY_LIMITED_INFORMATION
    if not handle:
        return ""
    try:
        buffer = ctypes.create_unicode_buffer(1024)
        size = ctypes.c_uint32(len(buffer))
        if ctypes.windll.kernel32.QueryFullProcessImageNameW(handle, 0, buffer, ctypes.byref(size)):
            return os.path.basename(buffer.value).upper()
        return ""
    finally:
        ctypes.windll.kernel32.CloseHandle(handle)


class DialogAutoDismisser:
    """Closes unexpected PowerPoint message boxes so a failing command cannot hang
    the run. Dialogs of every other process (the user's own apps) are never touched."""

    def __init__(self):
        self.stop_event = threading.Event()
        self.seen = []
        self.thread = threading.Thread(target=self._run, daemon=True)

    def _run(self):
        names = {}
        while not self.stop_event.is_set():
            def cb(hwnd, _):
                if not (win32gui.IsWindowVisible(hwnd) and win32gui.GetClassName(hwnd) == "#32770"):
                    return
                _, pid = win32process.GetWindowThreadProcessId(hwnd)
                if pid not in names:
                    names[pid] = process_image_name(pid)
                if names[pid] != "POWERPNT.EXE":
                    return
                title = win32gui.GetWindowText(hwnd)
                if is_powerpoint_prompt(title):
                    return
                body = ""
                try:
                    body = win32gui.GetWindowText(win32gui.GetDlgItem(hwnd, 0xFFFF))  # MessageBox text
                except Exception:
                    pass
                self.seen.append((title, body))
                win32gui.PostMessage(hwnd, win32con.WM_COMMAND, 1, 0)
                win32gui.PostMessage(hwnd, win32con.WM_CLOSE, 0, 0)
            try:
                win32gui.EnumWindows(cb, None)
            except Exception:
                pass
            time.sleep(0.1)


# --------------------------------------------------------------------------
# PowerPoint session handling
# --------------------------------------------------------------------------
def powerpoint_running():
    out = subprocess.run(["tasklist", "/FI", "IMAGENAME eq POWERPNT.EXE", "/NH"],
                         capture_output=True, text=True).stdout
    return "POWERPNT.EXE" in out.upper()


# PowerPoint's own prompts (save changes, file pickers, alerts) are left to the
# person at the keyboard: a presentation they open while a test runs joins the
# test's PowerPoint, and answering its save prompt could throw away their work.
# The add-in's message boxes never use these titles (Test-StaticChecks).
POWERPOINT_OWN_TITLES = ("Microsoft PowerPoint", "Microsoft Office", "Save As", "Open")


def is_powerpoint_prompt(title):
    return any(title.startswith(t) for t in POWERPOINT_OWN_TITLES)


def quit_if_empty(ppt):
    """Quits PowerPoint only when no presentation is open (each test closes its
    own). An open one, or a count that cannot be read, may be someone's work
    opened into the test session: PowerPoint is left running and False returned."""
    try:
        if ppt.Presentations.Count:
            return False
    except Exception:  # noqa: BLE001
        return False
    try:
        ppt.Quit()
    except Exception as e:  # noqa: BLE001
        print("[warn] Quit:", e)
    return True


LEFT_RUNNING = ("A presentation the test did not make is open in the test's PowerPoint, so PowerPoint "
                "was left running. Save that work, close PowerPoint, and run the test again.")


def wait_for_exit():
    """PowerPoint is single-instance: a session that has not fully exited would be
    reused by the next DispatchEx, carrying over the add-in's in-memory state.
    Callers must Quit and drop every COM reference first. PowerPoint is never
    killed (it may hold someone's work): returns False if it is still running
    after 20 s, so the caller can report it without hiding an error in flight."""
    gc.collect()
    for _ in range(40):
        if not powerpoint_running():
            return True
        time.sleep(0.5)
    print("[warn] PowerPoint did not exit within 20 s of Quit; it was left running.")
    return False


def add_scratch_addin(ppt, ppam, scratch):
    """Loads a copy of ppam as <scratch>.ppam and unloads the installed PL Tools
    add-ins for this session. Returns (installed, tmp) for remove_scratch_addin."""
    installed = {ppt.AddIns(i).Name: (bool(ppt.AddIns(i).Loaded), bool(ppt.AddIns(i).AutoLoad))
                 for i in range(1, ppt.AddIns.Count + 1)}
    tmp = tempfile.mkdtemp(prefix="pltools-test-")
    copy = os.path.join(tmp, scratch + ".ppam")
    shutil.copyfile(ppam, copy)
    for name, (loaded, _) in installed.items():
        if loaded and "pltools" in name.lower():
            ppt.AddIns(name).Loaded = False
    ppt.AddIns.Add(copy).Loaded = True
    return installed, tmp


def remove_scratch_addin(ppt, scratch, installed):
    """The scratch registration goes from inside PowerPoint: Office does not see
    registry changes other processes make, and AddIns.Remove alone does not persist."""
    try:
        for i in range(1, ppt.AddIns.Count + 1):
            if ppt.AddIns(i).Name == scratch:
                ppt.AddIns(scratch).Loaded = False
                ppt.AddIns.Remove(scratch)
                break
        helper = ppt.Presentations.Add(False)
        key = "HKCU\\Software\\Microsoft\\Office\\16.0\\PowerPoint\\AddIns\\" + scratch + "\\"
        helper.VBProject.VBComponents.Add(1).CodeModule.AddFromString(
            'Function DelKey() As String\n  On Error Resume Next\n  CreateObject("WScript.Shell").RegDelete "'
            + key + '"\n  DelKey = CStr(Err.Number)\nEnd Function\n')
        ppt.Run(helper.Name + "!DelKey")
        helper.Saved = True
        helper.Close()
    except Exception as e:  # noqa: BLE001
        print("[warn] removing the scratch add-in:", e)
    for name, (loaded, autoload) in installed.items():
        try:
            ppt.AddIns(name).Loaded = loaded
            ppt.AddIns(name).AutoLoad = autoload
        except Exception as e:  # noqa: BLE001
            print("[warn] restoring add-in", name, e)


def ribbon_keys(ppam, control_id):
    """The letters to press after Alt for a control, or for the menu it is in:
    the tab's and its own keytips, read from the ribbon of the add-in under test."""
    ns = "{http://schemas.microsoft.com/office/2009/07/customui}"
    with zipfile.ZipFile(ppam) as z:
        root = ET.fromstring(z.read("customUI/customUI14.xml"))
    parents = {child: parent for parent in root.iter() for child in parent}
    node = next(e for e in root.iter() if e.get("id") == control_id)
    keys = ""
    # Letters typed into an open menu did not reach it on the PC this was written
    # on (the menu itself opens), so menu items are reached with arrow_presses.
    if parents[node].tag == ns + "menu":
        node = parents[node]
    while node is not None and node.tag != ns + "tabs":
        if node.get("keytip"):
            keys = node.get("keytip") + keys
        elif node.get("idMso") == "TabHome":
            keys = "H" + keys
        node = parents.get(node)
    return keys


def arrow_presses(ppam, control_id):
    """Down-arrow presses from a menu's first item to this one."""
    ns = "{http://schemas.microsoft.com/office/2009/07/customui}"
    with zipfile.ZipFile(ppam) as z:
        root = ET.fromstring(z.read("customUI/customUI14.xml"))
    for menu in root.iter(ns + "menu"):
        items = [c.get("id") for c in menu if c.tag != ns + "menuSeparator"]
        if control_id in items:
            return items.index(control_id)
    raise SystemExit(f"{control_id} is not in a menu.")


def start_powerpoint(ppam):
    if powerpoint_running():
        raise SystemExit("PowerPoint is already running; close it before running this test.")
    ppt = win32com.client.DispatchEx("PowerPoint.Application")
    ppt.Visible = True
    installed, tmp = add_scratch_addin(ppt, ppam, SCRATCH)
    return ppt, installed, tmp


def run_session(ppam, body):
    """Starts PowerPoint, runs body(ppt, run), then fully shuts PowerPoint down.
    Keeping the session's COM objects local to body lets Quit actually exit."""
    ppt, installed, tmp = start_powerpoint(ppam)
    try:
        body(ppt, lambda macro, *a: ppt.Run(f"{SCRATCH}!{macro}", *a))
    finally:
        remove_scratch_addin(ppt, SCRATCH, installed)
        # Recorded, not raised, so an error in flight is not hidden; the next
        # session then stops at "PowerPoint is already running".
        quit_ok = quit_if_empty(ppt)
        ppt = None
        if not quit_ok:
            record("PowerPoint quits after the session", False, LEFT_RUNNING)
        elif not wait_for_exit():
            record("PowerPoint quits after the session", False, "still running after Quit")
        shutil.rmtree(tmp, ignore_errors=True)


def red_chars(text_range):
    return sum(1 for i in range(1, text_range.Length + 1)
               if text_range.Characters(i, 1).Font.Color.RGB == RED)


# --------------------------------------------------------------------------
# Keyboard helpers: every key press re-checks the foreground window.
# --------------------------------------------------------------------------
class ForegroundLost(Exception):
    pass


def bring_to_front(hwnd):
    """Windows may refuse a foreground change; retry, and let tap() refuse to type
    if PowerPoint still is not in front."""
    for _ in range(6):
        win32api.keybd_event(win32con.VK_MENU, 0, 0, 0)
        try:
            win32gui.ShowWindow(hwnd, win32con.SW_MAXIMIZE)
            win32gui.BringWindowToTop(hwnd)
            win32gui.SetForegroundWindow(hwnd)
        except Exception:
            pass
        finally:
            win32api.keybd_event(win32con.VK_MENU, 0, win32con.KEYEVENTF_KEYUP, 0)
        time.sleep(0.7)
        if win32gui.GetForegroundWindow() == hwnd:
            return


def settle_saved(pres):
    """Saved=True set right after edits is undone when PowerPoint commits them."""
    for _ in range(10):
        time.sleep(0.5)
        pres.Saved = True
        time.sleep(0.5)
        if pres.Saved:
            return True
    return False


def tap(hwnd, vk, modifier=None):
    # An open ribbon menu is a window of its own, so compare the process.
    if win32process.GetWindowThreadProcessId(win32gui.GetForegroundWindow())[1] != win32process.GetWindowThreadProcessId(hwnd)[1]:
        raise ForegroundLost("PowerPoint is not the foreground window; no key was sent.")
    if modifier:
        win32api.keybd_event(modifier, 0, 0, 0)
    win32api.keybd_event(vk, 0, 0, 0)
    time.sleep(0.05)
    win32api.keybd_event(vk, 0, win32con.KEYEVENTF_KEYUP, 0)
    if modifier:
        win32api.keybd_event(modifier, 0, win32con.KEYEVENTF_KEYUP, 0)
    time.sleep(0.45)


def keytip_sequence(hwnd, letters):
    tap(hwnd, win32con.VK_MENU)
    for ch in letters:
        tap(hwnd, ord(ch))
    time.sleep(1.0)


# --------------------------------------------------------------------------
# Clipboard and state-file helpers
# --------------------------------------------------------------------------
def open_clipboard():
    for _ in range(20):
        try:
            win32clipboard.OpenClipboard()
            return
        except Exception:
            time.sleep(0.1)
    raise RuntimeError("clipboard stayed locked")


def put_clipboard_marker():
    open_clipboard()
    try:
        win32clipboard.EmptyClipboard()
        win32clipboard.SetClipboardText(CLIPBOARD_MARKER, win32clipboard.CF_UNICODETEXT)
    finally:
        win32clipboard.CloseClipboard()


def read_clipboard():
    open_clipboard()
    try:
        formats, fmt = [], 0
        while True:
            fmt = win32clipboard.EnumClipboardFormats(fmt)
            if not fmt:
                break
            formats.append(fmt)
        png_id = win32clipboard.RegisterClipboardFormat("PNG")
        png_bytes = win32clipboard.GetClipboardData(png_id) if png_id in formats else None
        text = win32clipboard.GetClipboardData(win32clipboard.CF_UNICODETEXT) \
            if win32clipboard.CF_UNICODETEXT in formats else None
        return formats, png_bytes, text
    finally:
        win32clipboard.CloseClipboard()


def write_state(last_check, latest, auto):
    os.makedirs(os.path.dirname(STATE_PATH), exist_ok=True)
    with open(STATE_PATH, "w", encoding="ascii", newline="\r\n") as f:
        f.write(f"LastCheck={last_check}\nLatestVersion={latest}\nAutoCheck={auto}\n")


def read_state():
    data = {}
    if os.path.exists(STATE_PATH):
        with open(STATE_PATH, encoding="ascii") as f:
            for line in f:
                if "=" in line:
                    k, v = line.strip().split("=", 1)
                    data[k] = v
    return data


# --------------------------------------------------------------------------
# Sessions
# --------------------------------------------------------------------------
def table_red(table):
    return red_chars(table.Cell(1, 1).Shape.TextFrame.TextRange) + red_chars(table.Cell(1, 2).Shape.TextFrame.TextRange)


def session_ui(ppt, run):
    pres = ppt.Presentations.Add(True)
    try:
        sld = pres.Slides.Add(1, 12)
        win = pres.Windows(1)
        win.Activate()
        win.View.GotoSlide(1)
        table_shape = sld.Shapes.AddTable(2, 2, 40, 60, 400, 120)
        table = table_shape.Table
        table.Cell(1, 1).Shape.TextFrame.TextRange.Text = "-1.1%p"
        table.Cell(1, 2).Shape.TextFrame.TextRange.Text = f"3{DOWN}"
        table.Cell(2, 1).Shape.TextFrame.TextRange.Text = f"5{UP}"
        table.Cell(2, 2).Shape.TextFrame.TextRange.Text = "7%"
        note = sld.Shapes.AddTextbox(1, 40, 300, 300, 40)
        note.TextFrame.TextRange.Text = "plain words"
        time.sleep(0.5)

        print("\n[1] Result feedback")
        statuses = []

        def check_status(name, pattern):
            status = run("RibbonState_GetToolStatus")
            statuses.append(status)
            record(name, re.fullmatch(pattern, status) is not None, repr(status))

        table_shape.Select()
        run("ApplyRedSelectedMinus")
        check_status("Highlight reports count", r"✓ 2 colored \d\d:\d\d")

        note.Select()
        run("ApplyRedSelectedUp")
        check_status("No-match reports a warning", r"⚠ No matches \d\d:\d\d")

        run("ApplyFontToCurrentSlide")
        check_status("Apply Font (current slide) reports texts", r"✓ Font: \d+ texts \d\d:\d\d")

        run("RibbonState_SetToolStatus", "", False)   # the next result must be new, not left over
        run("ApplyFontToAllText")
        check_status("Progress text is replaced by the result", r"✓ Font: \d+ texts \d\d:\d\d")

        sld.Select()
        run("AddSlideTitleLine")
        check_status("Add Title reports slides", r"✓ Title: 1 slides \d\d:\d\d")

        # 25 characters is the measured limit before Export & Tools widens.
        longest = max(statuses, key=len)
        record("Status texts stay within 25 characters", len(longest) <= 25, f"longest={longest!r} ({len(longest)})")

        print("\n[2] One undo per command (Application.Run path)")
        for r in range(1, 3):
            for c in range(1, 3):
                table.Cell(r, c).Shape.TextFrame.TextRange.Font.Color.RGB = 0
        note.TextFrame.TextRange.Text = "user edit"
        time.sleep(0.4)
        table_shape.Select()
        run("ApplyRedSelectedMinus")
        before = table_red(table)
        ppt.CommandBars.ExecuteMso("Undo")
        time.sleep(0.5)
        after = table_red(table)
        record("Single Undo reverts the whole command", before > 0 and after == 0, f"red chars {before} -> {after}")
        record("Single Undo keeps the previous edit", note.TextFrame.TextRange.Text == "user edit",
               repr(note.TextFrame.TextRange.Text))

        put_clipboard_marker()
        via = "Application.Run"
        if USE_KEYS:
            print("\n[3] Keytips + undo through a real ribbon click")
            hwnd = win32gui.FindWindow("PPTFrameClass", None)
            try:
                note.TextFrame.TextRange.Text = "second edit"
                time.sleep(0.4)
                bring_to_front(hwnd)
                tap(hwnd, win32con.VK_ESCAPE)
                tap(hwnd, win32con.VK_ESCAPE)
                table_shape.Select()  # after the Esc keys: they would deselect it
                time.sleep(0.4)
                keytip_sequence(hwnd, ribbon_keys(latest_ppam(), "btnRedSelectedMinus"))
                time.sleep(1.0)
                via_ribbon = table_red(table)
                record("Keytips run Highlight Minus", via_ribbon > 0, f"red chars={via_ribbon}")
                if via_ribbon > 0:
                    tap(hwnd, ord("Z"), win32con.VK_CONTROL)
                    time.sleep(0.6)
                    undone = table_red(table)
                    record("Ctrl+Z once reverts the ribbon command", undone == 0, f"red chars {via_ribbon} -> {undone}")
                    record("Ctrl+Z keeps the edit made before the click",
                           note.TextFrame.TextRange.Text == "second edit", repr(note.TextFrame.TextRange.Text))

                # The arrow menu of a split button starts with the usual thing:
                # Alt, PL, AF, Enter is a click on Apply Font.
                note.TextFrame.TextRange.Font.Name = "Courier New"
                time.sleep(0.4)
                bring_to_front(hwnd)
                tap(hwnd, win32con.VK_ESCAPE)
                keytip_sequence(hwnd, ribbon_keys(latest_ppam(), "btnApplyFontCurrentSlide"))
                for _ in range(arrow_presses(latest_ppam(), "btnApplyFontCurrentSlide")):
                    tap(hwnd, win32con.VK_DOWN)
                tap(hwnd, win32con.VK_RETURN)
                time.sleep(1.5)
                font = note.TextFrame.TextRange.Font.Name
                record("Keytips and Enter run Apply Font", font != "Courier New", font)

                print("\n[4] Copy Slide as PNG (keytips)")
                win.View.GotoSlide(1)
                record("Presentation settles as saved before copying", settle_saved(pres), f"Saved={pres.Saved}")
                bring_to_front(hwnd)
                tap(hwnd, win32con.VK_ESCAPE)
                tap(hwnd, win32con.VK_ESCAPE)
                keytip_sequence(hwnd, ribbon_keys(latest_ppam(), "btnCopySlidePng"))
                time.sleep(1.0)
                via = "keytip"
            except ForegroundLost as exc:
                record("Keytip tests", False, str(exc))

        if via != "keytip":
            if not USE_KEYS:
                print("\n[3] Keystroke tests skipped: they need an idle PC (pass --keys). "
                      "Keytip assignment is verified read-only by test_adjust_tools_live.py.")
            print("\n[4] Copy Slide as PNG (Application.Run)")
            win.View.GotoSlide(1)
            record("Presentation settles as saved before copying", settle_saved(pres), f"Saved={pres.Saved}")
            run("CopyCurrentSlideAsPng")

        formats, png_bytes, text = read_clipboard()
        record(f"Copy replaced the clipboard ({via})", text != CLIPBOARD_MARKER, f"formats={formats}")
        record("Clipboard has a bitmap", 2 in formats or 8 in formats, f"formats={formats}")
        ok_png = bool(png_bytes) and png_bytes[:8] == b"\x89PNG\r\n\x1a\n"
        size = Image.open(io.BytesIO(png_bytes)).size if ok_png else None
        # Copy Slide uses the Send group's Slide Width, 1000 px by default in a new session.
        record("Clipboard has the registered PNG format at the 1000 px Slide Width", ok_png and size[0] == 1000, f"size={size}")
        status = run("RibbonState_GetToolStatus")
        record("Copy reports the slide number", re.fullmatch(r"✓ Slide 1 copied \d\d:\d\d", status) is not None, repr(status))
        record("Copy does not modify the presentation", bool(pres.Saved), f"Saved={pres.Saved}")
    finally:
        pres.Saved = True
        pres.Close()


def session_badge_disabled(ppt, run):
    print("\n[5] Update button label and daily check")
    record("Cached newer version is named on the update button", bool(run("Update_IsNewerVersionKnown")),
           f"known={run('Update_GetKnownLatestVersion')}")
    record("Automatic check reads as disabled", run("Update_GetAutoCheckEnabled") is False, "AutoCheck=False seeded")
    time.sleep(6)
    processed = run("Update_PollBackgroundCheck")
    state = read_state()
    record("Disabled daily check sends no request",
           not processed and state.get("LastCheck") == "20200101000000", f"poll={processed}, state={state}")


def session_badge_due(ppt, run):
    # The answer may be picked up by the add-in's own PowerPoint events or a
    # ribbon callback before this test polls; the poll that does it writes
    # LastCheck (a valid stamp other than the one seeded), so that is what
    # counts as finished.
    def stamp_changed(before):
        stamp = read_state().get("LastCheck", "")
        return bool(re.match(r"^\d{14}$", stamp)) and stamp != before
    processed, waited = False, 0
    while waited < 30 and not processed:
        time.sleep(1)
        waited += 1
        processed = bool(run("Update_PollBackgroundCheck")) or stamp_changed("20200101000000")
    state = read_state()
    today = datetime.now().strftime("%Y%m%d")
    record("Due check starts on load and completes asynchronously",
           processed and state.get("LastCheck", "").startswith(today), f"after {waited}s, state={state}")
    known = run("Update_GetKnownLatestVersion")
    record("Published release replaces the cached version",
           bool(re.match(r"^\d+\.\d+\.\d+$", known)) and known != "9.9.9",
           f"known={known}, badge={run('Update_IsNewerVersionKnown')}")

    # The request must be sent asynchronously and the poll must not wait for it:
    # both calls return long before a TLS round trip to GitHub could finish.
    time.sleep(1.1)  # the forced check's LastCheck falls in a later second
    before = read_state().get("LastCheck", "")
    started = time.perf_counter()
    run("Update_StartBackgroundCheck", True)
    start_ms = (time.perf_counter() - started) * 1000
    started = time.perf_counter()
    first_poll = bool(run("Update_PollBackgroundCheck"))
    poll_ms = (time.perf_counter() - started) * 1000
    record("Starting a check and polling it do not block",
           not first_poll and start_ms < 150 and poll_ms < 100,
           f"start={start_ms:.0f} ms, first poll={first_poll} in {poll_ms:.0f} ms")
    finished, waited = False, 0
    while waited < 30 and not finished:
        time.sleep(0.5)
        waited += 0.5
        finished = bool(run("Update_PollBackgroundCheck")) or stamp_changed(before)
    record("The forced check completes in the background", finished, f"after {waited:.1f}s")


def main():
    ppam = latest_ppam()
    print(f"[info] add-in under test: {os.path.basename(ppam)}")
    state_backup = None
    if os.path.exists(STATE_PATH):
        with open(STATE_PATH, "rb") as f:
            state_backup = f.read()
    dismisser = DialogAutoDismisser()
    dismisser.thread.start()

    try:
        write_state("20200101000000", "", "False")        # UI session stays offline
        run_session(ppam, session_ui)
        write_state("20200101000000", "9.9.9", "False")   # badge from cache, auto check off
        run_session(ppam, session_badge_disabled)
        write_state("20200101000000", "9.9.9", "True")    # overdue: must start on load
        run_session(ppam, session_badge_due)
    finally:
        dismisser.stop_event.set()
        if state_backup is None:
            if os.path.exists(STATE_PATH):
                os.remove(STATE_PATH)
        else:
            with open(STATE_PATH, "wb") as f:
                f.write(state_backup)

    # The only expected dialog is the Red Selected "no matching numbers" notice
    # (the ribbon has no status label any more). Any other dialog that appeared
    # (and was auto-closed) is itself a regression, even if the other checks passed.
    def is_no_match_notice(dialog):
        title, body = dialog
        return title == "Highlight Numbers" and body.startswith("No matching numbers")
    no_match_notices = sum(1 for d in dismisser.seen if is_no_match_notice(d))
    record("No-match shows the Red Selected notice exactly once", no_match_notices == 1,
           f"count={no_match_notices}, auto-closed={dismisser.seen}")
    unexpected = [d for d in dismisser.seen if not is_no_match_notice(d)]
    record("No unexpected PowerPoint dialog appeared", not unexpected, f"auto-closed={dismisser.seen}")

    print("\n" + "=" * 70)
    failed = [r for r in results if not r[1]]
    for name, ok, _ in results:
        print(f"{'PASS' if ok else 'FAIL'}  {name}")
    print(f"{len(results) - len(failed)}/{len(results)} checks passed")
    sys.exit(1 if failed else 0)


if __name__ == "__main__":
    main()
