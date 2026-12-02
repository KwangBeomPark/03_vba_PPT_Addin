"""
Live check that Template Tools > Add Badge works when pressed through the real
PowerPoint ribbon, not only when its macro is run directly.

Why: in 1.5.4 the button used idQ and PowerPoint never called its VBA
callback, while every test passed because the tests ran the macro with
Application.Run. This test presses the button the way a user does: Alt, H, Y, P
opens Template Tools, the arrow keys move to Add Badge and Enter presses it,
with the mouse resting over the slide. It checks that badges 1 and 2 appear at
the mouse pointer and that the new badge is selected.

Usage (PowerPoint closed, nobody else using the PC: it brings PowerPoint to the
front and sends keystrokes):
    python scripts/test_badge_ribbon_live.py [--ppam release\\PLToolsPPTAddin-v1.5.5.ppam]
Default: the newest release\\PLToolsPPTAddin_v<x_y_z>.ppam.

The add-in is loaded for this session under a scratch name
(PLToolsPPTAddin_v9_9_7) so the installed PL Tools is untouched: installed
PL Tools add-ins are unloaded for the session only and restored, the badge
style is set to 1, 2, 3 and restored, and the scratch registration is removed
from inside PowerPoint (registry changes made by other processes are not seen
by Office, and AddIns.Remove alone does not persist).
"""
import argparse
import os
import shutil
import sys
import tempfile
import time
import zipfile
import xml.etree.ElementTree as ET

import win32api
import win32con
import win32com.client
import win32gui
import win32process

sys.stdout.reconfigure(encoding="utf-8")
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import test_ux_features_live as live  # noqa: E402

SCRATCH = "PLToolsPPTAddin_v9_9_7"
NS = "{http://schemas.microsoft.com/office/2009/07/customui}"
POINTS = [(300, 200), (600, 350)]
results = []


def record(name, ok, detail):
    results.append((name, bool(ok), detail))
    print(f"  -> {'PASS' if ok else 'FAIL'}: {name} | {detail}")


def tap(pid, vk):
    """Sends one key only while a PowerPoint window (the frame or an open ribbon
    menu, which is its own window) is in front."""
    _, fg_pid = win32process.GetWindowThreadProcessId(win32gui.GetForegroundWindow())
    if fg_pid != pid:
        raise live.ForegroundLost("PowerPoint is not the foreground window; no key was sent.")
    win32api.keybd_event(vk, 0, 0, 0)
    time.sleep(0.05)
    win32api.keybd_event(vk, 0, win32con.KEYEVENTF_KEYUP, 0)
    time.sleep(0.45)


def add_badge_position(ppam):
    """Down-arrow presses from the first Template Tools item to Add Badge,
    read from the ribbon inside the add-in under test."""
    with zipfile.ZipFile(ppam) as z:
        root = ET.fromstring(z.read("customUI/customUI14.xml"))
    template = next(m for m in root.iter(NS + "menu") if m.get("id") == "mnuTemplate")
    items = [c for c in template if c.tag != NS + "menuSeparator"]
    for i, c in enumerate(items):
        if c.get("onAction") == "OnAction_AddNumberBadge":
            return i
    raise SystemExit("Add Badge (onAction OnAction_AddNumberBadge) is not in Template Tools.")


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--ppam", default=None)
    args = ap.parse_args()
    ppam = os.path.abspath(args.ppam) if args.ppam else live.latest_ppam()
    print(f"[info] add-in under test: {ppam}")
    downs = add_badge_position(ppam)
    if live.powerpoint_running():
        raise SystemExit("PowerPoint is running; close it before running this test.")

    tmp = tempfile.mkdtemp(prefix="badge-ribbon-")
    copy = os.path.join(tmp, SCRATCH + ".ppam")
    shutil.copyfile(ppam, copy)
    ppt = win32com.client.DispatchEx("PowerPoint.Application")
    ppt.Visible = True
    time.sleep(2)
    installed = {ppt.AddIns(i).Name: (bool(ppt.AddIns(i).Loaded), bool(ppt.AddIns(i).AutoLoad))
                 for i in range(1, ppt.AddIns.Count + 1)}
    for n, (loaded, _) in installed.items():
        if loaded and n.lower().startswith(("pltoolspptaddin", "app03")):
            ppt.AddIns(n).Loaded = False
    a = ppt.AddIns.Add(copy)
    a.Loaded = True
    a = None
    run = lambda m, *x: ppt.Run(f"{SCRATCH}!{m}", *x)  # noqa: E731
    style = run("Settings_GetBadgeStyle")
    pres = None
    try:
        run("Settings_SaveBadgeStyle", "number")
        pres = ppt.Presentations.Add(True)
        sld = pres.Slides.Add(1, 12)
        win = pres.Windows(1)
        win.Activate()
        win.ViewType = 9  # ppViewNormal
        win.View.GotoSlide(1)
        time.sleep(1.5)
        hwnd = win32gui.FindWindow("PPTFrameClass", None)
        _, pid = win32process.GetWindowThreadProcessId(hwnd)

        def badges():
            return [sld.Shapes(i) for i in range(1, sld.Shapes.Count + 1)
                    if sld.Shapes(i).Name.startswith("PL_Badge")]

        for px, py in POINTS:
            live.bring_to_front(hwnd)
            win32api.SetCursorPos((int(win.PointsToScreenPixelsX(px)), int(win.PointsToScreenPixelsY(py))))
            time.sleep(0.3)
            tap(pid, win32con.VK_ESCAPE)
            tap(pid, win32con.VK_ESCAPE)
            tap(pid, win32con.VK_MENU)
            for ch in "HYP":
                tap(pid, ord(ch))
            time.sleep(0.8)
            for _ in range(downs):
                tap(pid, win32con.VK_DOWN)
            tap(pid, win32con.VK_RETURN)
            time.sleep(1.0)

        b = badges()
        texts = [x.TextFrame.TextRange.Text for x in b]
        centers = [(round(x.Left + x.Width / 2), round(x.Top + x.Height / 2)) for x in b]
        record("Add Badge pressed through the ribbon adds badges 1 and 2", texts == ["1", "2"], texts)
        record("Badges appear at the mouse pointer",
               len(centers) == 2 and all(abs(c[0] - e[0]) <= 3 and abs(c[1] - e[1]) <= 3
                                         for c, e in zip(centers, POINTS)), centers)
        sel = ppt.ActiveWindow.Selection
        record("The new badge is selected",
               sel.Type == 2 and sel.ShapeRange(1).TextFrame.TextRange.Text == "2", sel.Type)
        pres.Saved = True
        pres.Close()
        pres = None
    finally:
        try:
            run("Settings_SaveBadgeStyle", style)
            record("Badge style restored", run("Settings_GetBadgeStyle") == style, style)
        except Exception as e:  # noqa: BLE001
            record("Badge style restored", False, str(e))
        try:
            for p in list(ppt.Presentations):
                p.Saved = True
                p.Close()
            ppt.AddIns(SCRATCH).Loaded = False
            ppt.AddIns.Remove(SCRATCH)
            helper = ppt.Presentations.Add(False)
            mod = helper.VBProject.VBComponents.Add(1)
            key = "HKCU\\Software\\Microsoft\\Office\\16.0\\PowerPoint\\AddIns\\" + SCRATCH + "\\"
            mod.CodeModule.AddFromString(
                'Function DelKey() As String\n  On Error Resume Next\n  CreateObject("WScript.Shell").RegDelete "'
                + key + '"\n  DelKey = CStr(Err.Number)\nEnd Function\n')
            ppt.Run(helper.Name + "!DelKey")
            helper.Saved = True
            helper.Close()
            for n, (loaded, autoload) in installed.items():
                ppt.AddIns(n).Loaded = loaded
                ppt.AddIns(n).AutoLoad = autoload
        except Exception as e:  # noqa: BLE001
            print("[warn] cleanup error:", e)
        ppt.Quit()
        ppt = None
        live.wait_for_exit()

    ppt = win32com.client.DispatchEx("PowerPoint.Application")
    time.sleep(2)
    after = {ppt.AddIns(i).Name: (bool(ppt.AddIns(i).Loaded), bool(ppt.AddIns(i).AutoLoad))
             for i in range(1, ppt.AddIns.Count + 1)}
    ppt.Quit()
    ppt = None
    live.wait_for_exit()
    record("Add-ins list back to the start state", after == installed, (installed, after))
    shutil.rmtree(tmp, ignore_errors=True)

    failed = [r for r in results if not r[1]]
    print(f"{len(results) - len(failed)}/{len(results)} checks passed")
    sys.exit(1 if failed else 0)


if __name__ == "__main__":
    main()
