"""
Live check of Manual > Add Notes Box and Add Highlight Box (1.6.1) in real
PowerPoint, with both buttons pressed through the ribbon at least once.

What it checks:
  - Add Notes Box (ribbon: Alt, H, the Manual KeyTip, arrow keys, Enter; a
    letter typed into the open menu did not reach it here) on a slide with badges
    1-3: a box in the right 30% (0.5 pt black outline, no fill), its parts
    left ungrouped and all selected, with one row per badge in order, each a
    badge copy and an 11 pt text box in the Apply Font fonts, all text boxes
    the same width.
  - Badge copies inside the box do not count: the next Add Badge gives 4.
  - Run again with badge 4 and a long description in row 1: asks (answered
    Yes), adds row 4, keeps the description, and rows no longer overlap.
  - Badge 2 deleted from the slide: row 2 is kept and reported.
  - Nothing missing: reports that all badges are already listed.
  - Cancel on the question changes nothing.
  - A row whose text box, or whose badge copy, was deleted gets the part back
    (answer No: no new row); the text kept in row 4 stays; the box stays
    ungrouped and a fade and alt text on a loose text box stay on it.
  - A bigger badge (0.3 in) added as row 5: every text box still starts at the
    same left edge.
  - The frame deleted from a box narrowed and moved to the left: one box
    again, same rows, texts kept, and the new frame is drawn where the box was
    moved to, as narrow as it was; the same with only descriptions left, in
    a box that is a group (grouped again), with the badge copies deleted too
    (the descriptions do not move), and with only badge copies left in a
    narrowed box at the right (it stays there and as narrow).
  - A text box copied in with a row id already taken gets a row of its own.
  - A box narrowed and pushed past the right edge widens to fit the text
    column and comes back onto the slide; a frame wider than the slide is cut
    to the slide width.
  - A badge copy with a taken row id, sent to the back: row 3 keeps its own
    description (pairing does not depend on shape order).
  - A box grouped by hand (as 1.6.0 made it) is lined up inside its group:
    the group, a fade, a click trigger on it and its alt text stay.
  - A box split into two animated groups is grouped again: the effects keep
    their places among other shapes' effects (box, X, box, Y) and the fly-in
    its direction; both alt texts are kept and the lost click trigger is reported.
  - Row 3's badge copy edited to read 8 and a badge with row id 3 reading 3
    pasted on top of the description: it stays with the badge beside it, and
    the box, a group, stays one group.
  - A badge copy stretched nearly as wide as the slide: no error, and the user
    is told the descriptions have no room.
  - Every badge gone (on the slide and in the box): the loose box is lined
    up in place and keeps its parts, a click trigger and its texts.
  - Every badge copy deleted and one badge left: all copies come back in one
    run, and the next run has nothing to repair.
  - Numbering without a remembered number (presentation saved under a new
    name): a badge grouped with another shape counts, a badge copy in the box
    edited to 9 does not, and the new badge sits next to the grouped one.
  - A notes box grouped with another shape: the slide is skipped and reported,
    for a loose box and for a box that is a group (a group inside a group).
  - Clear Content Below Divider with a loose box whose frame starts above the
    divider and whose rows are below it: the box stays whole, as a group would.
  - One undo removes a newly built notes box.
  - Add Highlight Box (ribbon): centered, 1.5 pt outline in the badge color, no
    fill, selected.
  - A light badge color gets a black number.
Not covered: several slides selected in the thumbnail pane.

For the run, the Korean font setting is switched to Malgun Gothic (installed on
every Korean Windows) and restored afterwards: PowerPoint drops an Asian font
name that is not installed, so the configured font could not be checked on a
PC without it.

Usage (PowerPoint closed, nobody else using the PC: it brings PowerPoint to the
front and sends keystrokes):
    python scripts/test_manual_tools_live.py [--ppam release\\PLToolsPPTAddin-v1.6.1.ppam]
Default: the newest release\\PLToolsPPTAddin_v<x_y_z>.ppam.

The add-in is loaded under a scratch name (PLToolsPPTAddin_v9_9_6) so the
installed PL Tools is untouched; installed PL Tools add-ins are unloaded for the
session only and restored, and the badge style and color are restored. Only
the presentations the test made are closed; if another one is open in the
session (or the count cannot be read), PowerPoint is left running and that is
reported as a failure. PowerPoint's own prompts (save changes ...) are never
answered, and PowerPoint is never killed.
"""
import argparse
import os
import shutil
import sys
import tempfile
import threading
import time
import traceback
import zipfile
import xml.etree.ElementTree as ET

import winreg

import win32api
import win32con
import win32com.client
import win32gui
import win32process

sys.stdout.reconfigure(encoding="utf-8")
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import test_ux_features_live as live  # noqa: E402

SCRATCH = "PLToolsPPTAddin_v9_9_6"
SETTINGS_KEY = r"Software\VB and VBA Program Settings\PL_Suite\App_PPT"
TEST_KOREAN_FONT = "Malgun Gothic"
NS = "{http://schemas.microsoft.com/office/2009/07/customui}"
IDOK, IDCANCEL, IDYES, IDNO = 1, 2, 6, 7
results = []
# What finish_session needs once run_test has returned: whether PowerPoint was
# asked to quit, the add-ins at the start, the temp folder.
SESSION = {}


def record(name, ok, detail):
    results.append((name, bool(ok), detail))
    print(f"  -> {'PASS' if ok else 'FAIL'}: {name} | {detail}")


class DialogAnswerer:
    """Answers PowerPoint message boxes with the button set in .answer (IDYES,
    IDOK ...) and keeps their text. Other processes' windows are never touched."""

    def __init__(self):
        self.answer = IDOK
        self.seen = []
        self.stop_event = threading.Event()
        self.thread = threading.Thread(target=self._run, daemon=True)

    def _run(self):
        names = {}
        first_seen = {}
        while not self.stop_event.is_set():
            def cb(hwnd, _):
                if not (win32gui.IsWindowVisible(hwnd) and win32gui.GetClassName(hwnd) == "#32770"):
                    return
                _, pid = win32process.GetWindowThreadProcessId(hwnd)
                if pid not in names:
                    names[pid] = live.process_image_name(pid)
                if names[pid] != "POWERPNT.EXE":
                    return
                title = win32gui.GetWindowText(hwnd)
                if live.is_powerpoint_prompt(title):
                    return  # PowerPoint's own prompt (save changes ...): left alone
                body = ""
                try:
                    body = win32gui.GetWindowText(win32gui.GetDlgItem(hwnd, 0xFFFF))
                except Exception:  # noqa: BLE001
                    pass
                key = (hwnd, body)
                if not self.seen or self.seen[-1][2] != key:
                    self.seen.append((title, body, key))
                    first_seen[key] = time.time()
                win32gui.PostMessage(hwnd, win32con.WM_COMMAND, self.answer, 0)
                # An OK-only message box ignores WM_COMMAND IDOK; it closes on
                # WM_CLOSE. A box that does not offer the set answer (an error
                # box while Yes is set) is closed too after a few seconds.
                if self.answer == IDOK or time.time() - first_seen[key] > 3:
                    win32gui.PostMessage(hwnd, win32con.WM_CLOSE, 0, 0)
            try:
                win32gui.EnumWindows(cb, None)
            except Exception:  # noqa: BLE001
                pass
            time.sleep(0.15)

    def texts_since(self, start):
        return [f"{t}: {b}" for t, b, _ in self.seen[start:]]


def tap(pid, vk):
    """One key, only while a PowerPoint window (frame or open ribbon menu) is in front."""
    _, fg_pid = win32process.GetWindowThreadProcessId(win32gui.GetForegroundWindow())
    if fg_pid != pid:
        raise live.ForegroundLost("PowerPoint is not the foreground window; no key was sent.")
    win32api.keybd_event(vk, 0, 0, 0)
    time.sleep(0.05)
    win32api.keybd_event(vk, 0, win32con.KEYEVENTF_KEYUP, 0)
    time.sleep(0.45)


def manual_keys(ppam):
    """The Manual menu KeyTip and the down-arrow presses from its first item to
    Add Notes Box and to Add Highlight Box, read from the add-in under test."""
    with zipfile.ZipFile(ppam) as z:
        root = ET.fromstring(z.read("customUI/customUI14.xml"))
    menu = next(m for m in root.iter(NS + "menu") if m.get("id") == "mnuManual")
    items = [c.get("id") for c in menu if c.tag != NS + "menuSeparator"]
    return menu.get("keytip"), items.index("btnAddNotesBox"), items.index("btnAddHighlightBox")


def press(hwnd, pid, menu_tip, downs):
    """Alt, H, the menu KeyTip, then Down x downs and Enter."""
    live.bring_to_front(hwnd)
    tap(pid, win32con.VK_ESCAPE)
    tap(pid, win32con.VK_ESCAPE)
    tap(pid, win32con.VK_MENU)
    for ch in "H" + menu_tip:
        tap(pid, ord(ch))
    time.sleep(0.8)
    for _ in range(downs):
        tap(pid, win32con.VK_DOWN)
    tap(pid, win32con.VK_RETURN)
    time.sleep(1.5)


def tag(shp, name):
    try:
        return shp.Tags(name)
    except Exception:  # noqa: BLE001
        return ""


def notes_groups(sld):
    return [sld.Shapes(i) for i in range(1, sld.Shapes.Count + 1) if tag(sld.Shapes(i), "PL_NOTES") == "group"]


NOTES_PARTS = ("frame", "badge", "text")


def loose_parts(sld):
    """Notes parts at the top level of the slide (not in a group)."""
    return [sld.Shapes(i) for i in range(1, sld.Shapes.Count + 1) if tag(sld.Shapes(i), "PL_NOTES") in NOTES_PARTS]


def notes_parts(sld):
    """Every notes part on the slide, top level or inside a group."""
    out = []
    for i in range(1, sld.Shapes.Count + 1):
        shp = sld.Shapes(i)
        if shp.Type == 6:  # msoGroup
            out += [shp.GroupItems(k) for k in range(1, shp.GroupItems.Count + 1)
                    if tag(shp.GroupItems(k), "PL_NOTES") in NOTES_PARTS]
        elif tag(shp, "PL_NOTES") in NOTES_PARTS:
            out.append(shp)
    return out


def group_by_hand(sld):
    """Groups the loose box the way 1.6.0 did (name and tag), for the tests of
    a box that is a group."""
    grp = sld.Shapes.Range([p.ZOrderPosition for p in loose_parts(sld)]).Group()
    grp.Name = "PL_NotesBox"
    grp.Tags.Add("PL_NOTES", "group")
    return grp


def box_rows(sld):
    return rows_of(notes_parts(sld))


def rows_of(items):
    """(label, badge, text) per row, top to bottom, and the frame."""
    frame = next((s for s in items if tag(s, "PL_NOTES") == "frame"), None)
    badges = {tag(s, "PL_NOTES_ROW"): s for s in items if tag(s, "PL_NOTES") == "badge"}
    texts = {tag(s, "PL_NOTES_ROW"): s for s in items if tag(s, "PL_NOTES") == "text"}
    rows = [(badges[k].TextFrame.TextRange.Text, badges[k], texts[k]) for k in badges if k in texts]
    rows.sort(key=lambda r: r[1].Top)
    return rows, frame


def slide_badges(sld):
    return [sld.Shapes(i) for i in range(1, sld.Shapes.Count + 1)
            if sld.Shapes(i).Name.startswith("PL_Badge")]


def read_korean_font():
    try:
        with winreg.OpenKey(winreg.HKEY_CURRENT_USER, SETTINGS_KEY) as k:
            return winreg.QueryValueEx(k, "KoreanFont")[0]
    except OSError:
        return None


def write_korean_font(value):
    with winreg.CreateKey(winreg.HKEY_CURRENT_USER, SETTINGS_KEY) as k:
        if value is None:
            try:
                winreg.DeleteValue(k, "KoreanFont")
            except OSError:
                pass
        else:
            winreg.SetValueEx(k, "KoreanFont", 0, winreg.REG_SZ, value)


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--ppam", default=None)
    args = ap.parse_args()
    ppam = os.path.abspath(args.ppam) if args.ppam else live.latest_ppam()
    print(f"[info] add-in under test: {ppam}")
    menu_tip, notes_downs, highlight_downs = manual_keys(ppam)
    print(f"[info] Manual: Alt, H, {menu_tip}; Down x {notes_downs} notes, x {highlight_downs} highlight")
    if live.powerpoint_running():
        raise SystemExit("PowerPoint is running; close it before running this test.")

    saved_font = read_korean_font()
    error = None
    try:
        run_test(ppam, menu_tip, notes_downs, highlight_downs)
    except Exception:  # noqa: BLE001
        error = traceback.format_exc()
    # run_test has returned (and the error, if any, is now text), so its
    # PowerPoint objects are released and PowerPoint can exit.
    try:
        finish_session()
    except Exception:  # noqa: BLE001
        # Recorded, so what follows (font restore, the run's own error) still happens.
        record("PowerPoint closed and add-ins checked after the test", False,
               traceback.format_exc().strip().splitlines()[-1])
        live.wait_for_exit()
    # Backstop if PowerPoint could not restore it.
    if read_korean_font() != saved_font:
        write_korean_font(saved_font)
    record("Korean font setting restored", read_korean_font() == saved_font, "restored")
    if error:
        print(error)
        record("Test ran to the end without an error", False, error.strip().splitlines()[-1])
    failed = [r for r in results if not r[1]]
    print(f"{len(results) - len(failed)}/{len(results)} checks passed")
    sys.exit(1 if failed else 0)


def run_test(ppam, menu_tip, notes_downs, highlight_downs):
    tmp = tempfile.mkdtemp(prefix="manual-tools-")
    copy = os.path.join(tmp, SCRATCH + ".ppam")
    shutil.copyfile(ppam, copy)
    ppt = win32com.client.DispatchEx("PowerPoint.Application")
    ppt.Visible = True
    time.sleep(2)
    SESSION.update(installed=None, tmp=tmp, quit=False)
    installed = {}
    run = lambda m, *x: ppt.Run(f"{SCRATCH}!{m}", *x)  # noqa: E731
    style = fill = size = None
    font_helper = None
    saved_font = read_korean_font() or ""
    dialogs = DialogAnswerer()
    dialogs.thread.start()
    pres = None
    # Everything below changes state that the finally block puts back, each
    # part on its own, even when setup fails half way.
    try:
        installed = {ppt.AddIns(i).Name: (bool(ppt.AddIns(i).Loaded), bool(ppt.AddIns(i).AutoLoad))
                     for i in range(1, ppt.AddIns.Count + 1)}
        SESSION["installed"] = installed
        for n, (loaded, _) in installed.items():
            if loaded and n.lower().startswith(("pltoolspptaddin", "app03")):
                ppt.AddIns(n).Loaded = False
        # The font is switched from inside PowerPoint (Office does not see
        # registry changes other processes make) and before the add-in loads
        # and caches it.
        font_helper = ppt.Presentations.Add(False)
        font_helper.VBProject.VBComponents.Add(1).CodeModule.AddFromString(
            'Sub PLTestSetKoreanFont(ByVal v As String)\n'
            '  If v = "" Then\n'
            '    On Error Resume Next\n'
            '    DeleteSetting "PL_Suite", "App_PPT", "KoreanFont"\n'
            '  Else\n'
            '    SaveSetting "PL_Suite", "App_PPT", "KoreanFont", v\n'
            '  End If\n'
            'End Sub\n')
        ppt.Run(font_helper.Name + "!PLTestSetKoreanFont", TEST_KOREAN_FONT)
        a = ppt.AddIns.Add(copy)
        a.Loaded = True
        a = None
        style = run("Settings_GetBadgeStyle")
        fill = run("Settings_GetBadgeFillColor")
        size = run("Settings_GetBadgeSize")
        run("Settings_SaveBadgeStyle", "number")
        run("Settings_SaveBadgeFillColor", "#C00000")
        # The checks assume the default 0.2 in badge (row 5 is made bigger);
        # the user's own size is put back at the end.
        run("Settings_SaveBadgeSize", "0.2")
        korean_font = run("Settings_GetKoreanFont")
        record("Test Korean font in effect", korean_font == TEST_KOREAN_FONT, korean_font)
        english_font = run("Settings_GetEnglishFont")
        pres = ppt.Presentations.Add(True)
        sld = pres.Slides.Add(1, 12)
        sld2 = pres.Slides.Add(2, 12)
        sld3 = pres.Slides.Add(3, 12)
        win = pres.Windows(1)
        win.Activate()
        win.ViewType = 9  # ppViewNormal
        win.View.GotoSlide(1)
        time.sleep(1.5)
        hwnd = win32gui.FindWindow("PPTFrameClass", None)
        _, pid = win32process.GetWindowThreadProcessId(hwnd)
        slide_w = pres.PageSetup.SlideWidth
        slide_h = pres.PageSetup.SlideHeight
        # Mouse away from the slide so badges are placed by the ribbon rule.
        win32api.SetCursorPos((5, 5))

        for _ in range(3):
            run("AddNumberBadge")
        record("Three slide badges", [b.TextFrame.TextRange.Text for b in slide_badges(sld)] == ["1", "2", "3"],
               [b.TextFrame.TextRange.Text for b in slide_badges(sld)])

        # 1. Add Notes Box through the ribbon.
        mark = len(dialogs.seen)
        dialogs.answer = IDOK
        press(hwnd, pid, menu_tip, notes_downs)
        parts = loose_parts(sld)
        record("Ribbon Add Notes Box leaves its 7 parts ungrouped", notes_groups(sld) == [] and len(parts) == 7,
               (len(notes_groups(sld)), sorted(tag(p, "PL_NOTES") for p in parts)))
        sel = win.Selection
        record("The new box is selected as all its parts",
               sel.Type == 2 and sorted(sel.ShapeRange(i).Id for i in range(1, sel.ShapeRange.Count + 1))
               == sorted(p.Id for p in parts), sel.Type)
        record("No message on a plain first build", dialogs.texts_since(mark) == [], dialogs.texts_since(mark))
        rows, frame = box_rows(sld)
        record("Rows 1, 2, 3 top to bottom", [r[0] for r in rows] == ["1", "2", "3"], [r[0] for r in rows])
        record("Frame in the right 30%: 0.5 pt black outline, no fill",
               abs(frame.Left - slide_w * 0.7) < 0.6 and abs(frame.Left + frame.Width - (slide_w - 18)) < 0.6
               and abs(frame.Line.Weight - 0.5) < 0.01 and frame.Line.ForeColor.RGB == 0 and not frame.Fill.Visible,
               (round(frame.Left, 1), round(frame.Width, 1), frame.Line.Weight, frame.Line.ForeColor.RGB, frame.Fill.Visible))
        texts = [r[2] for r in rows]
        record("Text boxes: 11 pt, Apply Font fonts, one width",
               all(abs(t.TextFrame.TextRange.Font.Size - 11) < 0.01 and t.TextFrame.TextRange.Font.NameFarEast == korean_font
                   and t.TextFrame.TextRange.Font.NameAscii == english_font for t in texts)
               and max(t.Width for t in texts) - min(t.Width for t in texts) < 0.1,
               [(t.TextFrame.TextRange.Font.Size, t.TextFrame.TextRange.Font.NameFarEast, t.TextFrame.TextRange.Font.NameAscii,
                 round(t.Width, 1)) for t in texts])
        record("Each text box sits right of its badge, inside the frame",
               all(t.Left >= b.Left + b.Width and t.Left + t.Width <= frame.Left + frame.Width + 0.1 for _, b, t in rows)
               and rows[-1][1].Top + rows[-1][1].Height <= frame.Top + frame.Height + 0.1,
               [(round(b.Left), round(t.Left), round(t.Width)) for _, b, t in rows])
        record("Badge copies look like the slide badges",
               all(b.Fill.ForeColor.RGB == slide_badges(sld)[0].Fill.ForeColor.RGB
                   and abs(b.Width - slide_badges(sld)[0].Width) < 0.1 for _, b, _ in rows), None)

        # 2. Badge copies do not count: the next badge is 4.
        run("AddNumberBadge")
        record("Next badge after the notes box is 4",
               [b.TextFrame.TextRange.Text for b in slide_badges(sld)] == ["1", "2", "3", "4"],
               [b.TextFrame.TextRange.Text for b in slide_badges(sld)])

        # 3. Long description in row 1, then add the missing badge 4 (answer Yes).
        long_text = "Click File, then Options, then choose the Advanced page and scroll down to Display."
        rows[0][2].TextFrame.TextRange.Text = long_text
        mark = len(dialogs.seen)
        dialogs.answer = IDYES
        run("AddNotesBox")
        asked = dialogs.texts_since(mark)
        record("Asks before adding badge 4", any("Slide 1: 4" in t and "Add them?" in t for t in asked), asked)
        rows, frame = box_rows(sld)
        record("Row 4 added, still ungrouped", notes_groups(sld) == [] and [r[0] for r in rows] == ["1", "2", "3", "4"],
               ([r[0] for r in rows], len(notes_groups(sld))))
        record("Row 1 description kept", rows[0][2].TextFrame.TextRange.Text == long_text, rows[0][2].TextFrame.TextRange.Text)
        tops = [(min(b.Top, t.Top), max(b.Top + b.Height, t.Top + t.Height)) for _, b, t in rows]
        record("Wrapped row 1 pushes row 2 down (no overlap)",
               rows[0][2].Height > rows[0][1].Height and all(tops[i][1] <= tops[i + 1][0] + 0.1 for i in range(len(tops) - 1)),
               [(round(a), round(b)) for a, b in tops])
        record("Frame grows to the last row", rows[-1][1].Top + rows[-1][1].Height <= frame.Top + frame.Height + 0.1,
               (round(frame.Top + frame.Height, 1), round(rows[-1][1].Top + rows[-1][1].Height, 1)))

        # 4. Badge 2 deleted from the slide: row kept and reported.
        next(b for b in slide_badges(sld) if b.TextFrame.TextRange.Text == "2").Delete()
        mark = len(dialogs.seen)
        dialogs.answer = IDOK
        run("AddNotesBox")
        said = dialogs.texts_since(mark)
        rows, frame = box_rows(sld)
        record("Row 2 kept after its badge is deleted", [r[0] for r in rows] == ["1", "2", "3", "4"], [r[0] for r in rows])
        record("Reports the row without a badge", any("no longer on the slide" in t and "Slide 1: 2" in t for t in said), said)
        record("Reports that all badges are listed", any("already in the notes box" in t for t in said), said)

        # 4b. Cancel on the question changes nothing.
        win.Selection.Unselect()
        run("Settings_SaveBadgeSize", "0.3")
        run("AddNumberBadge")  # badge 5, bigger
        run("Settings_SaveBadgeSize", "0.2")

        def snapshot():
            return sorted((sld.Shapes(i).Name, round(sld.Shapes(i).Left, 1), round(sld.Shapes(i).Top, 1),
                           sld.Shapes(i).Type) for i in range(1, sld.Shapes.Count + 1))
        before = snapshot()
        mark = len(dialogs.seen)
        dialogs.answer = IDCANCEL
        run("AddNotesBox")
        asked = dialogs.texts_since(mark)
        record("Cancel on the question changes nothing",
               any("Slide 1: 5" in t for t in asked) and snapshot() == before, asked)

        # 4c. Lost parts come back; No adds no row.
        rows, frame = box_rows(sld)
        rows[3][2].TextFrame.TextRange.Text = "row four"
        rows[2][2].Delete()   # text box of row 3
        rows[3][1].Delete()   # badge copy of row 4
        faded_id = rows[0][2].Id
        rows[0][2].AlternativeText = "row one alt"
        sld.TimeLine.MainSequence.AddEffect(rows[0][2], 10, 0, 1)  # fade on the loose text box of row 1
        mark = len(dialogs.seen)
        dialogs.answer = IDNO
        run("AddNotesBox")
        said = dialogs.texts_since(mark)
        rows, frame = box_rows(sld)
        record("Lost text box and badge copy come back, No adds no row",
               [r[0] for r in rows] == ["1", "2", "3", "4"] and rows[3][2].TextFrame.TextRange.Text == "row four"
               and rows[0][2].TextFrame.TextRange.Text == long_text and any("every description was kept" in t for t in said),
               ([r[0] for r in rows], said))
        ms = sld.TimeLine.MainSequence
        on_parts = [(ms(i).Shape.Id, ms(i).EffectType) for i in range(1, ms.Count + 1)]
        record("Loose box repaired without grouping: the fade and alt text stay on its text box",
               notes_groups(sld) == [] and on_parts == [(faded_id, 10)] and rows[0][2].Id == faded_id
               and rows[0][2].AlternativeText == "row one alt" and not any("grouped again" in t for t in said),
               (len(notes_groups(sld)), on_parts, faded_id, said))
        while ms.Count:
            ms(1).Delete()

        # 4d. Row 5 with a bigger badge: one text column.
        mark = len(dialogs.seen)
        dialogs.answer = IDYES
        run("AddNotesBox")
        rows, frame = box_rows(sld)
        lefts = [round(r[2].Left, 1) for r in rows]
        centers = [round(r[1].Left + r[1].Width / 2, 1) for r in rows]
        record("Mixed badge sizes: one text column, badges centered",
               [r[0] for r in rows] == ["1", "2", "3", "4", "5"] and max(lefts) - min(lefts) < 0.1
               and max(centers) - min(centers) < 0.1 and abs(rows[4][1].Width - rows[0][1].Width) > 3
               and all(r[2].Left >= r[1].Left + r[1].Width for r in rows),
               (lefts, centers, [round(r[1].Width, 1) for r in rows]))

        # 4f. Frame deleted from the box: still one box, no duplicate rows.
        texts_before = sorted(p.TextFrame.TextRange.Text for p in notes_parts(sld) if tag(p, "PL_NOTES") == "text")
        next(p for p in loose_parts(sld) if tag(p, "PL_NOTES") == "frame").Width = 160  # narrowed
        run("AddNotesBox")
        for p in loose_parts(sld):  # the whole box moved 300 pt to the left
            p.Left = p.Left - 300
        old_frame = next(p for p in notes_parts(sld) if tag(p, "PL_NOTES") == "frame")
        moved_at = (old_frame.Left, old_frame.Top, old_frame.Width)
        old_frame.Delete()
        mark = len(dialogs.seen)
        dialogs.answer = IDOK
        run("AddNotesBox")
        rows, frame = box_rows(sld)
        frames = [p for p in notes_parts(sld) if tag(p, "PL_NOTES") == "frame"]
        record("Frame deleted: one box again, same rows, texts kept, still ungrouped",
               notes_groups(sld) == [] and len(frames) == 1 and [r[0] for r in rows] == ["1", "2", "3", "4", "5"]
               and sorted(r[2].TextFrame.TextRange.Text for r in rows) == texts_before,
               ([r[0] for r in rows], len(frames), len(notes_groups(sld))))
        record("The new frame is drawn where the moved box is, as narrow as it was",
               abs(frame.Left - moved_at[0]) < 1 and abs(frame.Top - moved_at[1]) < 1
               and abs(frame.Width - moved_at[2]) < 1 and moved_at[2] < 200,
               ((round(frame.Left, 1), round(frame.Top, 1), round(frame.Width, 1)), tuple(round(v, 1) for v in moved_at)))
        for p in loose_parts(sld):  # back to its place for the steps below
            p.Left = p.Left + 300

        # 4g. A text box copied in with a row id already taken: its own row.
        dup = sld.Shapes.AddTextbox(1, 40, 300, 120, 20)
        dup.TextFrame.TextRange.Text = "copied in"
        dup.Tags.Add("PL_NOTES", "text")
        dup.Tags.Add("PL_NOTES_ROW", "3")
        run("AddNotesBox")
        text_parts = [p for p in notes_parts(sld) if tag(p, "PL_NOTES") == "text"]
        rows, frame = box_rows(sld)
        record("Copied-in text box with a taken row id gets a row of its own",
               len(text_parts) == len(rows) == 6 and any(r[2].TextFrame.TextRange.Text == "copied in" for r in rows)
               and [r[0] for r in rows].count("3") == 2,
               ([r[0] for r in rows], len(text_parts)))

        # 4j. A badge copy with row id 3 (shows 8) sent to the back: row 3 keeps
        # its description, the copy gets a row of its own.
        rows, frame = box_rows(sld)
        row3 = next(r for r in rows if r[0] == "3" and r[2].TextFrame.TextRange.Text != "copied in")
        row3[2].TextFrame.TextRange.Text = "row three"
        stray = sld.Shapes.AddShape(9, 40, 360, 14.4, 14.4)
        stray.TextFrame.TextRange.Text = "8"
        stray.Tags.Add("PL_NOTES", "badge")
        stray.Tags.Add("PL_NOTES_ROW", "3")
        stray.ZOrder(1)  # msoSendToBack
        run("AddNotesBox")
        rows, frame = box_rows(sld)
        pairs = {(r[0], r[2].TextFrame.TextRange.Text) for r in rows}
        record("Badge copy with a taken row id at the back: row 3 keeps its description",
               ("3", "row three") in pairs and ("3", "copied in") in pairs and ("8", "") in pairs,
               sorted(pairs))

        # 4k. A box that is a group (as 1.6.0 made it, or grouped by hand) is
        # lined up inside its group: the group itself, its fade, a click-trigger
        # effect on it and its alt text all stay.
        group = group_by_hand(sld)
        group_id = group.Id
        group.AlternativeText = "steps for the dialog"
        sld.TimeLine.MainSequence.AddEffect(group, 10, 0, 1)  # fade, on click
        trig = sld.Shapes.AddShape(1, 20, 20, 30, 30)
        sld.TimeLine.InteractiveSequences.Add().AddTriggerEffect(group, 10, 4, trig)  # on click of trig
        mark = len(dialogs.seen)
        run("AddNotesBox")
        said = dialogs.texts_since(mark)
        group = notes_groups(sld)[0]
        ms = sld.TimeLine.MainSequence
        on_box = [(ms(i).Shape.Name, ms(i).EffectType) for i in range(1, ms.Count + 1)]
        inter = [(s.Item(1).Shape.Id, s.Item(1).Timing.TriggerShape.Name)
                 for s in [sld.TimeLine.InteractiveSequences(k)
                           for k in range(1, sld.TimeLine.InteractiveSequences.Count + 1)]]
        record("Whole box lined up in place: group, animation, click trigger, alt text kept",
               group.Id == group_id and on_box == [("PL_NotesBox", 10)] and inter == [(group_id, trig.Name)]
               and group.AlternativeText == "steps for the dialog" and not any("grouped again" in t for t in said),
               (group.Id == group_id, on_box, inter, group.AlternativeText, said))

        # 4l. A box split into two groups is grouped again: the effects of both
        # groups keep their places in the sequence (box, X, box, Y), the fly-in
        # keeps its direction, and the lost click trigger is reported.
        ungrouped = group.Ungroup()
        parts = [ungrouped(i) for i in range(1, ungrouped.Count + 1)]
        texts_before = sorted(p.TextFrame.TextRange.Text for p in parts if tag(p, "PL_NOTES") == "text")
        # By z-order position (part names need not be unique), read again after
        # the first group, which renumbers the positions.
        rest_pos = [p.ZOrderPosition for p in parts if tag(p, "PL_NOTES_ROW") != "4"]
        group_a = sld.Shapes.Range(rest_pos).Group()
        group_a.AlternativeText = "steps for the dialog"
        row4_pos = [i for i in range(1, sld.Shapes.Count + 1)
                    if tag(sld.Shapes(i), "PL_NOTES") in ("badge", "text") and tag(sld.Shapes(i), "PL_NOTES_ROW") == "4"]
        group_b = sld.Shapes.Range(row4_pos).Group()
        group_b.AlternativeText = "row four note"
        shape_x = sld.Shapes.AddShape(1, 20, 60, 30, 30)
        shape_y = sld.Shapes.AddShape(1, 20, 100, 30, 30)
        ms = sld.TimeLine.MainSequence
        while ms.Count:
            ms(1).Delete()
        ms.AddEffect(group_a, 10, 0, 1)
        ms.AddEffect(shape_x, 1, 0, 1)
        fly = ms.AddEffect(group_b, 2, 0, 1)
        fly.EffectParameters.Direction = 4
        fly_direction = fly.EffectParameters.Direction
        ms.AddEffect(shape_y, 1, 0, 1)
        sld.TimeLine.InteractiveSequences.Add().AddTriggerEffect(group_a, 10, 4, trig)
        mark = len(dialogs.seen)
        dialogs.answer = IDOK
        run("AddNotesBox")
        said = dialogs.texts_since(mark)
        groups = notes_groups(sld)
        rows, frame = box_rows(sld)
        ms = sld.TimeLine.MainSequence

        def direction(eff):
            try:
                return eff.EffectParameters.Direction
            except Exception:  # noqa: BLE001
                return None
        order = [(ms(i).Shape.Name, ms(i).EffectType, direction(ms(i))) for i in range(1, ms.Count + 1)]
        record("Split box grouped again: effects keep their order and options, lost trigger reported",
               len(groups) == 1 and sorted(r[2].TextFrame.TextRange.Text for r in rows) == texts_before
               and [o[:2] for o in order] == [("PL_NotesBox", 10), (shape_x.Name, 1), ("PL_NotesBox", 2), (shape_y.Name, 1)]
               and order[2][2] == fly_direction
               and "steps for the dialog" in groups[0].AlternativeText
               and "row four note" in groups[0].AlternativeText
               and any("grouped again" in t and "1 effect(s)" in t for t in said),
               (order, fly_direction, groups[0].AlternativeText, said))
        for extra in (trig, shape_x, shape_y):
            extra.Delete()

        # 4m. Row 3's badge copy now reads 8, and a badge with row id 3 that
        # reads 3 is pasted on top of the description: it stays with the badge
        # beside it (8), the pasted badge gets a row of its own.
        rows, frame = box_rows(sld)
        row3 = next(r for r in rows if r[2].TextFrame.TextRange.Text == "row three")
        row3[1].TextFrame.TextRange.Text = "8"
        # Pasted on top of the description, level with it: still not "beside" it.
        pasted = sld.Shapes.AddShape(9, row3[2].Left + 20, row3[2].Top, 14.4, 14.4)
        pasted.TextFrame.TextRange.Text = "3"
        pasted.Tags.Add("PL_NOTES", "badge")
        pasted.Tags.Add("PL_NOTES_ROW", "3")
        run("AddNotesBox")
        rows, frame = box_rows(sld)
        pairs = sorted((r[0], r[2].TextFrame.TextRange.Text) for r in rows)
        record("Description stays with the badge beside it, whatever its number reads; the group stays one group",
               ("8", "row three") in pairs and ("3", "copied in") in pairs and ("3", "") in pairs
               and len(notes_groups(sld)) == 1 and loose_parts(sld) == [], (pairs, len(notes_groups(sld))))

        # 4o. The frame deleted from a box that is a group: grouped again, the
        # frame where it was.
        group = notes_groups(sld)[0]
        gframe = next(group.GroupItems(i) for i in range(1, group.GroupItems.Count + 1)
                      if tag(group.GroupItems(i), "PL_NOTES") == "frame")
        gframe_at = (gframe.Left, gframe.Top, gframe.Width)
        gframe.Delete()
        run("AddNotesBox")
        rows, frame = box_rows(sld)
        record("Frame deleted from a box that is a group: grouped again, frame in place",
               len(notes_groups(sld)) == 1 and loose_parts(sld) == []
               and all(abs(a - b) < 1 for a, b in zip((frame.Left, frame.Top, frame.Width), gframe_at)),
               ((round(frame.Left, 1), round(frame.Top, 1), round(frame.Width, 1)), tuple(round(v, 1) for v in gframe_at)))

        # 4n. A badge copy stretched nearly as wide as the slide: no error, the
        # text keeps its minimum width; then the badge is put back.
        rows, frame = box_rows(sld)
        wide = rows[0][1]
        wide_w = wide.Width
        wide.Width = slide_w - 10
        mark = len(dialogs.seen)
        run("AddNotesBox")
        said = dialogs.texts_since(mark)
        rows, frame = box_rows(sld)
        record("Badge nearly as wide as the slide: no error, minimum text width, user told",
               not any("Error" in t for t in said) and min(r[2].Width for r in rows) >= 35.9
               and any("too wide" in t for t in said),
               (said, [round(r[2].Width, 1) for r in rows]))
        rows[0][1].Width = wide_w

        # 4h. Box narrowed and pushed past the right edge: it widens to fit the
        # text column and comes back onto the slide.
        group = notes_groups(sld)[0]
        frame_part = next(group.GroupItems(i) for i in range(1, group.GroupItems.Count + 1)
                          if tag(group.GroupItems(i), "PL_NOTES") == "frame")
        frame_part.Width = 30
        group.Left = slide_w - 20
        run("AddNotesBox")
        rows, frame = box_rows(sld)
        record("Narrow box at the right edge comes back onto the slide",
               frame.Left + frame.Width <= slide_w + 0.1 and frame.Left >= 0
               and all(r[2].Left + r[2].Width <= frame.Left + frame.Width + 0.1 and r[2].Width >= 35.9 for r in rows),
               (round(frame.Left, 1), round(frame.Width, 1), [round(r[2].Width, 1) for r in rows]))

        # 4i. A frame wider than the slide is cut to the slide width.
        group = notes_groups(sld)[0]
        frame_part = next(group.GroupItems(i) for i in range(1, group.GroupItems.Count + 1)
                          if tag(group.GroupItems(i), "PL_NOTES") == "frame")
        frame_part.Width = slide_w + 40
        run("AddNotesBox")
        rows, frame = box_rows(sld)
        record("Frame wider than the slide is cut to the slide",
               frame.Left >= 0 and frame.Left + frame.Width <= slide_w + 0.1,
               (round(frame.Left, 1), round(frame.Width, 1)))

        # 4e. Numbering with no remembered number: the presentation is saved
        # under a new name, so Add Badge counts the slides. Badge 5 grouped with
        # a rectangle counts; the box copy edited to 9 does not -> next is 6.
        pres.SaveAs(os.path.join(tmp, "numbering.pptx"))
        rows, frame = box_rows(sld)
        rows[0][1].TextFrame.TextRange.Text = "9"
        five = next(b for b in slide_badges(sld) if b.TextFrame.TextRange.Text == "5")
        mark_shape = sld.Shapes.AddShape(1, 20, 400, 40, 30)
        sld.Shapes.Range([five.Name, mark_shape.Name]).Group()
        win.Selection.Unselect()
        run("AddNumberBadge")
        labels = sorted(b.TextFrame.TextRange.Text for b in slide_badges(sld))
        record("Next badge counts grouped badges, not box copies (no remembered number)",
               labels == ["1", "3", "4", "6"], labels)
        six = next((b for b in slide_badges(sld) if b.TextFrame.TextRange.Text == "6"), None)
        record("Badge 6 is placed next to the grouped badge 5",
               six is not None and abs(six.Top - five.Top) < 1 and six.Left >= five.Left + five.Width,
               None if six is None else ((round(five.Left), round(five.Top)), (round(six.Left), round(six.Top))))

        # 5. Notes box grouped with another shape: slide skipped.
        win.View.GotoSlide(2)
        run("AddNumberBadge")
        run("AddNotesBox")
        other = sld2.Shapes.AddShape(1, 20, 300, 60, 40)
        sld2.Shapes.Range([p.ZOrderPosition for p in loose_parts(sld2)] + [other.ZOrderPosition]).Group()
        mark = len(dialogs.seen)
        run("AddNotesBox")
        said = dialogs.texts_since(mark)
        record("Box grouped with other shapes: skipped and reported", any("Skipped slide 2" in t for t in said), said)
        outer = next(sld2.Shapes(i) for i in range(1, sld2.Shapes.Count + 1) if sld2.Shapes(i).Type == 6)
        outer.Ungroup()
        group_by_hand(sld2)
        # By position, read now: references taken before a group or ungroup go stale.
        sld2.Shapes.Range([i for i in range(1, sld2.Shapes.Count + 1)
                           if not sld2.Shapes(i).Name.startswith("PL_Badge")]).Group()
        mark = len(dialogs.seen)
        run("AddNotesBox")
        said = dialogs.texts_since(mark)
        record("A box that is a group, grouped with another shape: skipped and reported",
               any("Skipped slide 2" in t for t in said), said)

        # 6. One undo removes a newly built box.
        win.View.GotoSlide(3)
        run("AddNumberBadge")
        win.Activate()
        run("AddNotesBox")
        built = len(loose_parts(sld3)) == 3
        ppt.CommandBars.ExecuteMso("Undo")
        time.sleep(1.0)
        left = [sld3.Shapes(i).Name for i in range(1, sld3.Shapes.Count + 1)]
        record("One undo removes the new notes box", built and not any(n.startswith("PL_Notes") for n in left)
               and any(n.startswith("PL_Badge") for n in left), left)

        # 7. Add Highlight Box through the ribbon.
        before = sld3.Shapes.Count
        press(hwnd, pid, menu_tip, highlight_downs)
        hl = [sld3.Shapes(i) for i in range(1, sld3.Shapes.Count + 1) if sld3.Shapes(i).Name == "PL_HighlightBox"]
        ok = len(hl) == 1 and sld3.Shapes.Count == before + 1
        if ok:
            h = hl[0]
            ok = (abs(h.Left + h.Width / 2 - slide_w / 2) < 0.6 and abs(h.Top + h.Height / 2 - slide_h / 2) < 0.6
                  and abs(h.Line.Weight - 1.5) < 0.01 and h.Line.ForeColor.RGB == 0x0000C0 and not h.Fill.Visible)
            sel = ppt.ActiveWindow.Selection
            ok = ok and sel.Type == 2 and sel.ShapeRange(1).Name == "PL_HighlightBox"
        record("Ribbon Add Highlight Box: centered, 1.5 pt badge color, no fill, selected", ok,
               [(round(x.Left), round(x.Top), x.Line.Weight, hex(x.Line.ForeColor.RGB), x.Fill.Visible) for x in hl])

        # 8. A light badge color gets a black number.
        run("Settings_SaveBadgeFillColor", "#FFFF00")
        run("AddNumberBadge")
        newest = max(slide_badges(sld3), key=lambda b: b.ZOrderPosition)
        record("Yellow badge has a black number", newest.TextFrame.TextRange.Font.Color.RGB == 0,
               hex(newest.TextFrame.TextRange.Font.Color.RGB))

        # 9. Every badge gone (on the slide and in the box): no copy can be made,
        # so the box is lined up in place and keeps its click trigger.
        sld4 = pres.Slides.Add(4, 12)
        win.View.GotoSlide(4)
        run("AddNumberBadge")
        run("AddNumberBadge")
        dialogs.answer = IDOK
        run("AddNotesBox")
        items = loose_parts(sld4)
        text_items = [p for p in items if tag(p, "PL_NOTES") == "text"]
        for k, part in enumerate(text_items):
            part.TextFrame.TextRange.Text = f"step {k + 1}"
        trig4 = sld4.Shapes.AddShape(1, 20, 20, 30, 30)
        sld4.TimeLine.InteractiveSequences.Add().AddTriggerEffect(text_items[0], 10, 4, trig4)
        for b in slide_badges(sld4):
            b.Delete()
        for part in [p for p in items if tag(p, "PL_NOTES") == "badge"]:
            part.Delete()
        kept_ids = sorted(p.Id for p in loose_parts(sld4))
        run("AddNotesBox")
        texts4 = sorted(p.TextFrame.TextRange.Text for p in loose_parts(sld4) if tag(p, "PL_NOTES") == "text")
        record("No badge left to copy: loose box lined up in place, its parts, click trigger and texts kept",
               notes_groups(sld4) == [] and sorted(p.Id for p in loose_parts(sld4)) == kept_ids
               and sld4.TimeLine.InteractiveSequences.Count == 1
               and sld4.TimeLine.InteractiveSequences(1).Count == 1 and texts4 == ["step 1", "step 2"],
               (len(notes_groups(sld4)), sld4.TimeLine.InteractiveSequences.Count, texts4))
        # Only descriptions left: the frame deleted too comes back where it was,
        # and the descriptions do not move.
        frame4 = next(p for p in loose_parts(sld4) if tag(p, "PL_NOTES") == "frame")
        frame4_at = (frame4.Left, frame4.Top, frame4.Width)
        text4_at = sorted((round(p.Left, 1), round(p.Top, 1)) for p in loose_parts(sld4) if tag(p, "PL_NOTES") == "text")
        frame4.Delete()
        run("AddNotesBox")
        frame4 = next((p for p in loose_parts(sld4) if tag(p, "PL_NOTES") == "frame"), None)
        text4_now = sorted((round(p.Left, 1), round(p.Top, 1)) for p in loose_parts(sld4) if tag(p, "PL_NOTES") == "text")
        record("Only descriptions left, frame deleted: it comes back in place, the descriptions stay",
               frame4 is not None and all(abs(a - b) < 1 for a, b in zip((frame4.Left, frame4.Top, frame4.Width), frame4_at))
               and text4_now == text4_at,
               (None if frame4 is None else (round(frame4.Left, 1), round(frame4.Top, 1), round(frame4.Width, 1)),
                tuple(round(v, 1) for v in frame4_at), text4_at, text4_now))

        # 9b. Every badge copy deleted and only badge 2 left on the slide: one
        # run gives every row its copy (row 2's from the slide first, then rows
        # 1 and 3 from that copy), so the next run has nothing to repair.
        sld5 = pres.Slides.Add(5, 12)
        win.View.GotoSlide(5)
        for _ in range(3):
            run("AddNumberBadge")
        dialogs.answer = IDOK
        run("AddNotesBox")
        rows, frame = box_rows(sld5)
        for label, _, text_part in rows:
            text_part.TextFrame.TextRange.Text = "note " + label
        labels5 = sorted((b.TextFrame.TextRange.Text for b in slide_badges(sld5)), key=int)
        for b in slide_badges(sld5):
            if b.TextFrame.TextRange.Text != labels5[1]:
                b.Delete()
        for _, badge_part, _ in rows:
            badge_part.Delete()
        run("AddNotesBox")
        rows, frame = box_rows(sld5)
        part_ids5 = sorted(p.Id for p in notes_parts(sld5))
        pairs5 = sorted(((r[0], r[2].TextFrame.TextRange.Text) for r in rows), key=lambda x: int(x[0]))
        mark = len(dialogs.seen)
        run("AddNotesBox")
        said = dialogs.texts_since(mark)
        record("Badge copies all come back in one run; the next run has nothing to repair",
               pairs5 == [(x, "note " + x) for x in labels5] and notes_groups(sld5) == []
               and sorted(p.Id for p in notes_parts(sld5)) == part_ids5
               and not any("missing a part" in t or "grouped again" in t for t in said),
               (pairs5, len(notes_groups(sld5)), said))

        # 9c. A narrow badge copy laid out beside its description (centred in a
        # column made wide by another row) keeps it against a badge with the
        # same row id pasted 5 pt into the description.
        sld6 = pres.Slides.Add(6, 12)
        win.View.GotoSlide(6)
        run("AddNumberBadge")
        run("AddNumberBadge")
        run("AddNotesBox")
        rows, frame = box_rows(sld6)
        rows[0][2].TextFrame.TextRange.Text = "first note"
        rows[1][1].Width = rows[1][1].Width + 40
        run("AddNotesBox")
        rows, frame = box_rows(sld6)
        narrow, first_text = rows[0][1], rows[0][2]
        gap_before = first_text.Left - (narrow.Left + narrow.Width)
        row_id = tag(narrow, "PL_NOTES_ROW")
        narrow.TextFrame.TextRange.Text = "77"
        pasted = sld6.Shapes.AddShape(9, first_text.Left + 5 - 14.4, first_text.Top, 14.4, 14.4)
        pasted.TextFrame.TextRange.Text = row_id
        pasted.Tags.Add("PL_NOTES", "badge")
        pasted.Tags.Add("PL_NOTES_ROW", row_id)
        run("AddNotesBox")
        rows, frame = box_rows(sld6)
        pairs6 = sorted((r[0], r[2].TextFrame.TextRange.Text) for r in rows)
        record("Narrow badge beside its description keeps it against a badge pasted into it",
               gap_before > 17 and ("77", "first note") in pairs6 and (row_id, "") in pairs6,
               (round(gap_before, 1), pairs6))

        # 10. Clear Content Below Divider: a loose box whose frame starts above
        # the divider and whose rows are below it stays whole, as a group would.
        sld7 = pres.Slides.Add(7, 12)
        win.View.GotoSlide(7)
        run("AddSlideTitleLine")
        line = next(sld7.Shapes(i) for i in range(1, sld7.Shapes.Count + 1)
                    if sld7.Shapes(i).Type == 9 and sld7.Shapes(i).Width >= slide_w * 0.95)  # msoLine
        cutoff = line.Top + line.Height
        run("AddNumberBadge")
        run("AddNumberBadge")
        dialogs.answer = IDOK
        run("AddNotesBox")
        frame7 = next(p for p in loose_parts(sld7) if tag(p, "PL_NOTES") == "frame")
        frame7.Top = cutoff - 20
        parts7 = sorted(p.Id for p in loose_parts(sld7))
        below7 = [p for p in loose_parts(sld7) if p.Top >= cutoff]
        filler = sld7.Shapes.AddShape(1, 20, cutoff + 200, 40, 30)  # plain content below: cleared
        filler_id = filler.Id
        mark = len(dialogs.seen)
        dialogs.answer = IDYES
        run("ClearBelowTitleLine")
        said = dialogs.texts_since(mark)
        dialogs.answer = IDOK
        left_ids = [sld7.Shapes(i).Id for i in range(1, sld7.Shapes.Count + 1)]
        record("Clear Content Below Divider keeps a loose box across the divider whole",
               len(below7) == 4 and sorted(p.Id for p in loose_parts(sld7)) == parts7
               and filler_id not in left_ids and any("removed" in t for t in said),
               (len(below7), len(parts7), len(loose_parts(sld7)), filler_id in left_ids, said))

        # 11. Frame and every badge copy deleted (badges still on the slide):
        # the copies come back and the descriptions do not move. Then a box
        # narrowed at the right with only its badge copies left: the frame
        # stays at the right, as narrow.
        sld8 = pres.Slides.Add(8, 12)
        win.View.GotoSlide(8)
        run("AddNumberBadge")
        run("AddNumberBadge")
        dialogs.answer = IDOK
        run("AddNotesBox")
        texts8 = lambda: sorted((round(p.Left, 1), round(p.Width, 1)) for p in loose_parts(sld8)  # noqa: E731
                                if tag(p, "PL_NOTES") == "text")
        frame8 = lambda: next((p for p in loose_parts(sld8) if tag(p, "PL_NOTES") == "frame"), None)  # noqa: E731
        texts8_at = texts8()
        frame8_at = (frame8().Left, frame8().Width)
        for p in [p for p in loose_parts(sld8) if tag(p, "PL_NOTES") in ("frame", "badge")]:
            p.Delete()
        run("AddNotesBox")
        f8 = frame8()
        record("Frame and badge copies deleted: copies back, descriptions and frame in place",
               f8 is not None and texts8() == texts8_at
               and len([p for p in loose_parts(sld8) if tag(p, "PL_NOTES") == "badge"]) == 2
               and abs(f8.Left - frame8_at[0]) < 1 and abs(f8.Width - frame8_at[1]) < 1,
               (texts8_at, texts8(), None if f8 is None else (round(f8.Left, 1), round(f8.Width, 1)), frame8_at))
        frame8().Width = 160
        run("AddNotesBox")
        shift = slide_w - 18 - (frame8().Left + frame8().Width)
        for p in loose_parts(sld8):
            p.Left = p.Left + shift
        narrow_at = (frame8().Left, frame8().Width)
        for p in [p for p in loose_parts(sld8) if tag(p, "PL_NOTES") in ("frame", "text")]:
            p.Delete()
        run("AddNotesBox")
        f8 = frame8()
        record("Only badge copies left in a narrow box at the right: it stays there, as narrow",
               f8 is not None and abs(f8.Left - narrow_at[0]) < 1 and abs(f8.Width - narrow_at[1]) < 1,
               (None if f8 is None else (round(f8.Left, 1), round(f8.Width, 1)), tuple(round(v, 1) for v in narrow_at)))

        pres.Saved = True
        pres.Close()
        pres = None
    finally:
        dialogs.answer = IDOK
        if style is not None:
            try:
                run("Settings_SaveBadgeStyle", style)
                run("Settings_SaveBadgeFillColor", fill)
                run("Settings_SaveBadgeSize", str(size))
                record("Badge style, color and size restored",
                       run("Settings_GetBadgeStyle") == style and run("Settings_GetBadgeFillColor") == fill
                       and abs(run("Settings_GetBadgeSize") - size) < 0.001, (style, fill, size))
            except Exception as e:  # noqa: BLE001
                record("Badge style, color and size restored", False, str(e))
        if font_helper is not None:
            try:
                ppt.Run(font_helper.Name + "!PLTestSetKoreanFont", saved_font)
            except Exception as e:  # noqa: BLE001
                print("[warn] Korean font restore inside PowerPoint failed:", e)
        # Close only the presentations this test made.
        for own in (pres, font_helper):
            if own is not None:
                try:
                    own.Saved = True
                    own.Close()
                except Exception as e:  # noqa: BLE001
                    print("[warn] closing a test presentation:", e)
        pres = font_helper = None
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
        dialogs.stop_event.set()
        # Someone may have opened a presentation in this session: then (or when
        # the count cannot be read) PowerPoint is left running with their work.
        SESSION["quit"] = live.quit_if_empty(ppt)
        ppt = None


def finish_session():
    """After run_test has returned: waits for PowerPoint to exit, then checks in
    a fresh session that the add-ins list is back to the start state."""
    if not SESSION.get("quit"):
        record("PowerPoint quits after the test", False, live.LEFT_RUNNING)
        return
    if not live.wait_for_exit():
        record("PowerPoint quits after the test", False, "still running after Quit")
        return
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
    installed = SESSION["installed"]
    record("Add-ins list back to the start state", installed is not None and after == installed, (installed, after))
    shutil.rmtree(SESSION["tmp"], ignore_errors=True)


if __name__ == "__main__":
    main()
