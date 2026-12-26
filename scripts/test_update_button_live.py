"""
Live check of the update button in real PowerPoint: always on the PL Tools tab,
and on the Home tab only while a newer version is known.

1. A newer version already known (update-check.ini says 9.9.9): the button on
   the real ribbon, on both tabs, reads New v9.9.9 (read through UI Automation) and its icon
   is the red HighImportance "!": the callback's answer, and red pixels in the
   button's icon area on screen (none once it is back to the blue Info icon).
   A screenshot of the ribbon is saved for a look as well.
2. The background check's answer reaches the button without a PL Tools click:
   a check is started, nothing is touched for 6 s (the button must not change
   by itself), then a shape on the slide is clicked through COM, which fires
   PowerPoint's WindowSelectionChange event. The published version (older
   than 9.9.9) must replace the known one and the ribbon must read
   Check Updates again on the PL Tools tab and be gone from the Home tab. The
   same once more with a new presentation instead
   of a click. That step checks behaviour only: a new window also makes
   PowerPoint call the ribbon callbacks, which poll too, so the build before
   the events were added passes it as well (it fails steps 1 and 2).

Why: before 1.6.1 the answer was picked up only by the next PL Tools ribbon
callback, so on the first start of a day the button stayed unchanged until
the user happened to use PL Tools.

Usage (PowerPoint closed; it shows PowerPoint, sends no keystrokes):
    python scripts/test_update_button_live.py [--ppam release\\PLToolsPPTAddin_v1_6_1.ppam] [--shot file.png]
Default: the newest release\\PLToolsPPTAddin_v<x_y_z>.ppam.

Side effects, all put back: the add-in is loaded under a scratch name
(PLToolsPPTAddin_v9_9_6) with installed PL Tools add-ins unloaded for the
session only; %LOCALAPPDATA%\\PLToolsPPTAddin\\update-check.ini is rewritten
and restored after PowerPoint has exited. Makes two unauthenticated requests
to the public GitHub releases API (it needs the network).
"""
import argparse
import os
import re
import shutil
import subprocess
import sys
import tempfile
import time
import traceback
from datetime import datetime

import win32com.client
import win32gui
from PIL import ImageGrab

sys.stdout.reconfigure(encoding="utf-8")
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import test_ux_features_live as live  # noqa: E402

SCRATCH = "PLToolsPPTAddin_v9_9_6"
KNOWN = "9.9.9"
results = []
SESSION = {}

# Names and screen rectangles of the buttons on the PowerPoint frame's ribbon,
# through UI Automation (no keystrokes), after opening a tab: PL Tools, or the one
# before it (Home, whose name depends on the Office language).
UIA_SCRIPT = r"""
Add-Type -AssemblyName UIAutomationClient
Add-Type -AssemblyName UIAutomationTypes
$A = [System.Windows.Automation.AutomationElement]
$frame = $A::RootElement.FindFirst([System.Windows.Automation.TreeScope]::Children,
    (New-Object System.Windows.Automation.PropertyCondition($A::ClassNameProperty, 'PPTFrameClass')))
if ($null -eq $frame) { Write-Output '<no frame>'; exit }
$tabs = @($frame.FindAll([System.Windows.Automation.TreeScope]::Descendants,
    (New-Object System.Windows.Automation.PropertyCondition($A::ControlTypeProperty, [System.Windows.Automation.ControlType]::TabItem))))
$i = [array]::IndexOf(@($tabs | ForEach-Object { $_.Current.Name }), 'PL Tools')
if ($i -lt 1) { Write-Output '<no PL Tools tab>'; exit }
if ($env:PLT_TAB -eq 'Home') { $i-- }
$tabs[$i].GetCurrentPattern([System.Windows.Automation.SelectionItemPattern]::Pattern).Select()
Start-Sleep -Milliseconds 700
$cond = New-Object System.Windows.Automation.PropertyCondition($A::ControlTypeProperty, [System.Windows.Automation.ControlType]::Button)
foreach ($b in $frame.FindAll([System.Windows.Automation.TreeScope]::Descendants, $cond)) {
    $r = $b.Current.BoundingRectangle
    Write-Output ('{0}|{1}|{2}|{3}|{4}' -f $b.Current.Name, [int]$r.Left, [int]$r.Top, [int]$r.Right, [int]$r.Bottom)
}
"""


def record(name, ok, detail):
    results.append((name, bool(ok), detail))
    print(f"  -> {'PASS' if ok else 'FAIL'}: {name} | {detail}")


def update_buttons_on_ribbon(tab):
    """(name, (left, top, right, bottom)) of every update button on a tab
    ("PL Tools" or "Home")."""
    out = subprocess.run(["powershell", "-NoProfile", "-Command", UIA_SCRIPT],
                         capture_output=True, text=True, encoding="utf-8", errors="replace",
                         env={**os.environ, "PLT_TAB": tab}).stdout
    found = []
    for line in out.splitlines():
        parts = line.rsplit("|", 4)
        if len(parts) == 5 and re.match(r"^(?:Check Updates|New v\d+\.\d+\.\d+|Update v\d+\.\d+\.\d+)$", parts[0]):
            found.append((parts[0], tuple(int(v) for v in parts[1:])))
    return found


def ribbon_update_buttons(tab):
    return [name for name, _ in update_buttons_on_ribbon(tab)]


def red_pixels_in_icon(hwnd, tab):
    """Red pixels in the icon area (the left square, or the upper half of the
    large button) of the one update button on a tab, or None when there is not
    exactly one."""
    # In front and maximized first: maximizing lays the ribbon out again, so
    # the button is found only after that.
    live.bring_to_front(hwnd)
    time.sleep(0.8)
    if win32gui.GetForegroundWindow() != hwnd:
        return None
    buttons = update_buttons_on_ribbon(tab)
    if len(buttons) != 1:
        return None
    left, top, right, bottom = buttons[0][1]
    if tab == "PL Tools":
        bottom = (top + bottom) // 2
    else:
        right = min(right, left + bottom - top)
    img = ImageGrab.grab((left, top, right, bottom), all_screens=True).convert("RGB")
    return sum(1 for r, g, b in (img.getpixel((x, y)) for x in range(img.width) for y in range(img.height)) if r > 170 and g < 90 and b < 90)


def stamp_now():
    return datetime.now().strftime("%Y%m%d%H%M%S")


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--ppam", default=None)
    ap.add_argument("--shot", default=os.path.join(tempfile.gettempdir(), "pltools-update-button.png"))
    args = ap.parse_args()
    ppam = os.path.abspath(args.ppam) if args.ppam else live.latest_ppam()
    print(f"[info] add-in under test: {ppam}")
    if live.powerpoint_running():
        raise SystemExit("PowerPoint is running; close it before running this test.")
    backup = None
    if os.path.exists(live.STATE_PATH):
        with open(live.STATE_PATH, "rb") as f:
            backup = f.read()
    SESSION["backup"] = backup
    error = None
    try:
        try:
            # Checked just now, so loading starts no request; a newer version is known.
            live.write_state(stamp_now(), KNOWN, "True")
            run_test(ppam, os.path.abspath(args.shot))
        except Exception:  # noqa: BLE001
            error = traceback.format_exc()
        try:
            finish_session()
        except Exception:  # noqa: BLE001
            record("PowerPoint closed, add-ins and update state restored", False,
                   traceback.format_exc().strip().splitlines()[-1])
    finally:
        # Also on Ctrl+C: the test's 9.9.9 must not stay in the user's state file.
        restore_state()
        if live.powerpoint_running():
            print("[warn] PowerPoint is still running (the test was stopped early). Close it, then check "
                  f"{live.STATE_PATH}: the scratch add-in may have written it again after it was restored.")
    if error:
        print(error)
        record("Test ran to the end without an error", False, error.strip().splitlines()[-1])
    failed = [r for r in results if not r[1]]
    print(f"{len(results) - len(failed)}/{len(results)} checks passed")
    sys.exit(1 if failed else 0)


def run_test(ppam, shot):
    tmp = tempfile.mkdtemp(prefix="update-button-")
    copy = os.path.join(tmp, SCRATCH + ".ppam")
    shutil.copyfile(ppam, copy)
    ppt = win32com.client.DispatchEx("PowerPoint.Application")
    ppt.Visible = True
    time.sleep(2)
    SESSION.update(installed=None, tmp=tmp, quit=False)
    installed = {}
    pres = None
    pres2 = None

    def run(macro, *a):
        try:
            return ppt.Run(f"{SCRATCH}!{macro}", *a)
        except Exception as e:  # noqa: BLE001  (an older build lacks a macro)
            return f"<error: {str(e)[:80]}>"

    try:
        installed = {ppt.AddIns(i).Name: (bool(ppt.AddIns(i).Loaded), bool(ppt.AddIns(i).AutoLoad))
                     for i in range(1, ppt.AddIns.Count + 1)}
        SESSION["installed"] = installed
        for n, (loaded, _) in installed.items():
            if loaded and n.lower().startswith(("pltoolspptaddin", "app03")):
                ppt.AddIns(n).Loaded = False
        a = ppt.AddIns.Add(copy)
        a.Loaded = True
        a = None
        pres = ppt.Presentations.Add(True)
        sld = pres.Slides.Add(1, 12)
        shapes = [sld.Shapes.AddShape(1, 100 + 250 * i, 150, 150, 100) for i in range(2)]
        win = pres.Windows(1)
        win.Activate()
        win.ViewType = 9  # ppViewNormal
        time.sleep(2)

        print("\n[1] A newer version is known")
        record("Label is New v9.9.9", run("RibbonState_HomeUpdateLabel") == "New v" + KNOWN,
               run("RibbonState_HomeUpdateLabel"))
        record("Icon is the red HighImportance", run("RibbonState_HomeUpdateImage") == "HighImportance",
               run("RibbonState_HomeUpdateImage"))
        hwnd = win32gui.FindWindow("PPTFrameClass", None)
        # PowerPoint opens at its last window size; in a small window the ribbon
        # folds the button away, so maximize before reading it.
        live.bring_to_front(hwnd)
        time.sleep(0.8)
        for tab in ("PL Tools", "Home"):
            names = ribbon_update_buttons(tab)
            record(f"The {tab} tab reads New v9.9.9", names == ["New v" + KNOWN], names)
            red = red_pixels_in_icon(hwnd, tab)
            record("  its icon is red on screen", red is not None and red >= 8, f"red pixels={red}")
        live.bring_to_front(hwnd)
        time.sleep(1)
        l, t, r, _ = win32gui.GetWindowRect(hwnd)
        ImageGrab.grab((l, t, r, t + 260)).save(shot)
        print(f"  [info] ribbon screenshot: {shot}")

        print("\n[2] The answer reaches the button through a click on the slide")
        run("Update_StartBackgroundCheck", True)
        time.sleep(6)
        record("Without a click nothing picks the answer up", run("Update_GetKnownLatestVersion") == KNOWN,
               run("Update_GetKnownLatestVersion"))
        known, waited, i = KNOWN, 0.0, 0
        while known == KNOWN and waited < 20:
            shapes[i % 2].Select()
            i += 1
            time.sleep(1)
            waited += 1
            known = run("Update_GetKnownLatestVersion")
        record("A click on a shape picks up the published version",
               bool(re.match(r"^\d+\.\d+\.\d+$", str(known))) and known != KNOWN,
               f"known={known} after {i} click(s)")
        time.sleep(1)
        names = ribbon_update_buttons("Home")
        record("The button is gone from the Home tab", names == [], names)
        names = ribbon_update_buttons("PL Tools")
        record("The PL Tools tab reads Check Updates again", names == ["Check Updates"], names)
        record("Icon is Info again", run("RibbonState_HomeUpdateImage") == "Info", run("RibbonState_HomeUpdateImage"))
        red = red_pixels_in_icon(hwnd, "PL Tools")
        record("The button's icon has no red on screen any more", red == 0, f"red pixels={red}")

        print("\n[3] The answer reaches the button when a presentation is made")
        # The known version is already the published one, so this step reads
        # the state file instead: the poll that finishes a check writes
        # LastCheck. A new check runs, nothing is touched for 6 s, then a new
        # presentation (no click, no PL Tools) must finish it.
        time.sleep(1.5)  # a later LastCheck second than step 2 wrote
        run("Update_StartBackgroundCheck", True)
        time.sleep(6)
        state_before = live.read_state().get("LastCheck", "")
        pres2 = ppt.Presentations.Add(True)
        time.sleep(2)
        state_after = live.read_state().get("LastCheck", "")
        record("A new presentation finishes the check (state file written)",
               state_after != state_before and state_after.startswith(datetime.now().strftime("%Y%m%d")),
               f"LastCheck {state_before} -> {state_after}")

        for p in (pres2, pres):
            p.Saved = True
            p.Close()
        pres = pres2 = None
    finally:
        for p in (pres2, pres):  # only the presentations this test made
            if p is not None:
                try:
                    p.Saved = True
                    p.Close()
                except Exception as e:  # noqa: BLE001
                    print("[warn] closing a test presentation:", e)
        pres = pres2 = None
        try:
            for i in range(1, ppt.AddIns.Count + 1):
                if ppt.AddIns(i).Name == SCRATCH:
                    ppt.AddIns(SCRATCH).Loaded = False
                    ppt.AddIns.Remove(SCRATCH)
                    break
            helper = ppt.Presentations.Add(False)
            mod = helper.VBProject.VBComponents.Add(1)
            key = "HKCU\\Software\\Microsoft\\Office\\16.0\\PowerPoint\\AddIns\\" + SCRATCH + "\\"
            mod.CodeModule.AddFromString(
                'Function DelKey() As String\n  On Error Resume Next\n  CreateObject("WScript.Shell").RegDelete "'
                + key + '"\n  DelKey = CStr(Err.Number)\nEnd Function\n')
            ppt.Run(helper.Name + "!DelKey")
            helper.Saved = True
            helper.Close()
        except Exception as e:  # noqa: BLE001
            print("[warn] removing the scratch add-in:", e)
        for n, (loaded, autoload) in installed.items():
            try:
                ppt.AddIns(n).Loaded = loaded
                ppt.AddIns(n).AutoLoad = autoload
            except Exception as e:  # noqa: BLE001
                print("[warn] restoring add-in", n, e)
        SESSION["quit"] = live.quit_if_empty(ppt)
        ppt = None


def finish_session():
    """After run_test: waits for PowerPoint to exit, puts the update state file
    back, and checks in a fresh session that the add-ins list is as it was."""
    try:
        if not SESSION.get("quit"):
            record("PowerPoint quits after the test", False, live.LEFT_RUNNING)
            return
        if not live.wait_for_exit():
            record("PowerPoint quits after the test", False, "still running after Quit")
            return
    finally:
        restore_state()
    after = None
    ppt = win32com.client.DispatchEx("PowerPoint.Application")
    try:
        time.sleep(2)
        after = {ppt.AddIns(i).Name: (bool(ppt.AddIns(i).Loaded), bool(ppt.AddIns(i).AutoLoad))
                 for i in range(1, ppt.AddIns.Count + 1)}
    finally:
        quit_ok = live.quit_if_empty(ppt)
        ppt = None
    if not (quit_ok and live.wait_for_exit()):
        record("PowerPoint quits after the add-ins check", False,
               live.LEFT_RUNNING if not quit_ok else "still running after Quit")
    installed = SESSION.get("installed")
    record("Add-ins list back to the start state", installed is not None and after == installed, (installed, after))
    # The add-ins check session may itself write the state file (a due daily
    # check); put it back once more.
    restore_state()
    shutil.rmtree(SESSION.get("tmp", ""), ignore_errors=True)


def restore_state():
    backup = SESSION.get("backup")
    if backup is None:
        if os.path.exists(live.STATE_PATH):
            os.remove(live.STATE_PATH)
    else:
        with open(live.STATE_PATH, "wb") as f:
            f.write(backup)


if __name__ == "__main__":
    main()
