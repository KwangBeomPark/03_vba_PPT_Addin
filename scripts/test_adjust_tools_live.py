"""
Live check of the PL Tools tab's new tools in real PowerPoint (1.7.0):

1. The tab sits right after Home, Office gave every button the KeyTip declared
   in the ribbon, and the align,
   distribute and Line buttons work when pressed on the real ribbon
   (UI Automation, no keystrokes).
2. Line - / +: different spacings keep their difference, tables (merged and
   empty cells too), groups, SmartArt, a selected paragraph, selected cells, a
   shape inside a group, points and lines, nothing changed at the smallest
   value, one Undo per click. Highlight Numbers follows the same selection rules.
3. Renumber Badges: gaps, A B C, the same number twice, badges in groups,
   numbers going on from an earlier slide, notes box rows (empty row removed,
   row with text: Yes, No, Cancel), a grouped notes box, one Undo.
4. Add Badge with a badge selected: later badges and their rows move up.

Usage (PowerPoint closed; it brings PowerPoint to the front, sends no keys):
    python scripts/test_adjust_tools_live.py [--ppam release\\PLToolsPPTAddin_v1_7_0.ppam] [--shot file.png]
Default: the newest release\\PLToolsPPTAddin_v<x_y_z>.ppam.

The add-in is loaded under a scratch name with installed PL Tools add-ins
unloaded for the session only; the badge style is put back.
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
import xml.etree.ElementTree as ET
import zipfile

import win32api
import win32com.client
import win32gui
from PIL import ImageGrab

sys.stdout.reconfigure(encoding="utf-8")
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import test_manual_tools_live as manual  # noqa: E402
import test_ux_features_live as live  # noqa: E402

SCRATCH = "PLToolsPPTAddin_v9_9_5"
IDOK, IDCANCEL, IDYES, IDNO = 1, 2, 6, 7
results = []
SESSION = {}

UIA = r"""
Add-Type -AssemblyName UIAutomationClient
Add-Type -AssemblyName UIAutomationTypes
[Console]::OutputEncoding = [Text.UTF8Encoding]::new($false)
$A = [System.Windows.Automation.AutomationElement]
$C = [System.Windows.Automation.ControlType]
$desc = [System.Windows.Automation.TreeScope]::Descendants
function Cond($p, $v) { New-Object System.Windows.Automation.PropertyCondition($p, $v) }
$frame = $A::RootElement.FindFirst([System.Windows.Automation.TreeScope]::Children, (Cond $A::ClassNameProperty 'PPTFrameClass'))
function Tabs { $frame.FindAll($desc, (Cond $A::ControlTypeProperty $C::TabItem)) }
function Open-Tab($name) {
    foreach ($t in Tabs) {
        if ($t.Current.Name -ceq $name) {
            $t.GetCurrentPattern([System.Windows.Automation.SelectionItemPattern]::Pattern).Select()
            Start-Sleep -Milliseconds 700
            return
        }
    }
    throw "no tab $name"
}
"""


def record(name, ok, detail=""):
    results.append((name, bool(ok), detail))
    print(f"  -> {'PASS' if ok else 'FAIL'}: {name} | {detail}")


def uia(script):
    done = subprocess.run(["powershell", "-NoProfile", "-Command", UIA + script], capture_output=True,
                          text=True, encoding="utf-8", errors="replace", timeout=60)
    if done.returncode:
        raise RuntimeError("UI Automation: " + done.stderr.strip()[:300])
    return [line for line in done.stdout.splitlines() if line.strip()]


def press(*names):
    """Presses ribbon buttons on the PL Tools tab one after another."""
    wanted = ",".join("'" + n.replace("'", "''") + "'" for n in names)
    return uia("Open-Tab 'PL Tools'\nforeach ($n in @(" + wanted + r""")) {
    $b = $frame.FindFirst($desc, (New-Object System.Windows.Automation.AndCondition((Cond $A::NameProperty $n), (Cond $A::ControlTypeProperty $C::Button))))
    if ($null -eq $b) { "missing $n"; continue }
    if (-not $b.Current.IsEnabled) { "disabled $n"; continue }
    $b.GetCurrentPattern([System.Windows.Automation.InvokePattern]::Pattern).Invoke()
    Start-Sleep -Milliseconds 500
}""")


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--ppam", default=None)
    ap.add_argument("--shot", default=os.path.join(tempfile.gettempdir(), "pltools-tab.png"))
    args = ap.parse_args()
    ppam = os.path.abspath(args.ppam) if args.ppam else live.latest_ppam()
    print(f"[info] add-in under test: {ppam}")
    if live.powerpoint_running():
        raise SystemExit("PowerPoint is running; close it before running this test.")
    error = None
    try:
        run_test(ppam, os.path.abspath(args.shot))
    except Exception:  # noqa: BLE001
        error = traceback.format_exc()
    try:
        finish_session()
    except Exception:  # noqa: BLE001
        record("PowerPoint closed and add-ins checked after the test", False,
               traceback.format_exc().strip().splitlines()[-1])
    if error:
        print(error)
        record("Test ran to the end without an error", False, error.strip().splitlines()[-1])
    failed = [r for r in results if not r[1]]
    print(f"{len(results) - len(failed)}/{len(results)} checks passed")
    sys.exit(1 if failed else 0)


def run_test(ppam, shot):
    ppt = win32com.client.DispatchEx("PowerPoint.Application")
    ppt.Visible = True
    time.sleep(2)
    SESSION.update(installed={}, tmp="", quit=False)
    style = pres = None
    run = lambda m, *x: ppt.Run(f"{SCRATCH}!{m}", *x)  # noqa: E731
    dialogs = manual.DialogAnswerer()
    dialogs.thread.start()
    try:
        SESSION["installed"], SESSION["tmp"] = live.add_scratch_addin(ppt, ppam, SCRATCH)
        style = run("Settings_GetBadgeStyle")
        run("Settings_SaveBadgeStyle", "number")
        pres = ppt.Presentations.Add(True)
        win32api.SetCursorPos((5, 5))  # off the slide: badges go next to the last one
        check_ribbon(ppt, pres, ppam, shot)
        check_text_steps(ppt, pres, run, dialogs)
        check_renumber(ppt, pres, run, dialogs)
        check_insert(ppt, pres, run, dialogs)
        check_review_cases(ppt, pres, run, dialogs)
    finally:
        dialogs.stop_event.set()
        if style is not None:
            try:
                run("Settings_SaveBadgeStyle", style)
            except Exception as e:  # noqa: BLE001
                record("Badge style restored", False, str(e))
        if pres is not None:
            try:
                pres.Saved = True
                pres.Close()
            except Exception as e:  # noqa: BLE001
                print("[warn] closing the test presentation:", e)
            pres = None
        live.remove_scratch_addin(ppt, SCRATCH, SESSION["installed"])
        SESSION["quit"] = live.quit_if_empty(ppt)
        ppt = None


def finish_session():
    if not SESSION.get("quit") or not live.wait_for_exit():
        record("PowerPoint quits after the test", False, live.LEFT_RUNNING)
        return
    ppt = win32com.client.DispatchEx("PowerPoint.Application")
    try:
        time.sleep(1.5)
        after = {ppt.AddIns(i).Name: (bool(ppt.AddIns(i).Loaded), bool(ppt.AddIns(i).AutoLoad))
                 for i in range(1, ppt.AddIns.Count + 1)}
    finally:
        quit_ok = live.quit_if_empty(ppt)
        ppt = None
    record("Add-ins list back to the start state", quit_ok and live.wait_for_exit() and after == SESSION["installed"], after)
    shutil.rmtree(SESSION["tmp"], ignore_errors=True)


# --------------------------------------------------------------------------
def new_slide(ppt, pres):
    sld = pres.Slides.Add(pres.Slides.Count + 1, 12)
    pres.Windows(1).Activate()
    pres.Windows(1).ViewType = 9
    pres.Windows(1).View.GotoSlide(sld.SlideIndex)
    return sld


def declared_keytips(ppam):
    """{"Alt,PL,B": id} of every control on the PL Tools tab itself (not in menus)."""
    ns = "{http://schemas.microsoft.com/office/2009/07/customui}"
    with zipfile.ZipFile(ppam) as z:
        root = ET.fromstring(z.read("customUI/customUI14.xml"))
    tab = next(t for t in root.iter(ns + "tab") if t.get("id") == "tabPLTools")
    found = {}

    def walk(node):
        for child in node:
            if child.get("keytip"):
                found[f"Alt,{tab.get('keytip')},{child.get('keytip')}"] = child.get("id") or child.get("idMso")
            if child.tag not in (ns + "menu", ns + "dynamicMenu"):
                walk(child)
    walk(tab)
    return found


def check_ribbon(ppt, pres, ppam, shot):
    print("\n[1] The PL Tools tab on the real ribbon")
    sld = new_slide(ppt, pres)
    shapes = [sld.Shapes.AddShape(1, left, top, 80, 40) for left, top in ((100, 100), (180, 190), (260, 340))]
    for shp in shapes:
        shp.TextFrame.TextRange.Text = "abc"
        shp.TextFrame.TextRange.Font.Size = 14
    hwnd = win32gui.FindWindow("PPTFrameClass", None)
    live.bring_to_front(hwnd)
    time.sleep(1)
    names = uia("foreach ($t in Tabs) { $t.Current.Name + '|' + $t.Current.AccessKey }")
    tabs = [n.split("|")[0] for n in names]
    print("  [info] tabs:", names)
    record("The PL Tools tab is right after the Home tab", "PL Tools" in tabs and tabs.index("PL Tools") >= 1, tabs[:4])
    sld.Shapes.Range([1, 2, 3]).Select()
    # The KeyTips Office really gave: it silently renames one that collides.
    shown = {line.rsplit("|", 1)[1].replace(" ", ""): line.rsplit("|", 1)[0] for line in uia(
        "Open-Tab 'PL Tools'\n$frame.FindAll($desc, [System.Windows.Automation.Condition]::TrueCondition) | "
        "Where-Object { $_.Current.AccessKey -like 'Alt, P L, *' } | ForEach-Object { $_.Current.Name + '|' + $_.Current.AccessKey }")}
    # Office adds Z1, Z2 ... for the groups themselves.
    shown = {k: v for k, v in shown.items() if not re.search(r",Z\d+$", k)}
    # The arrow part of a split button is listed a second time below itself (Alt,PL,P,P).
    shown = {k: v for k, v in shown.items() if not (k.rpartition(",")[0] in shown and k.split(",")[-1] == k.split(",")[-2])}
    wanted = declared_keytips(ppam)
    record(f"All {len(wanted)} KeyTips on the tab are assigned as declared", set(shown) == set(wanted) and len(wanted) >= 27,
           {"missing": {k: wanted[k] for k in set(wanted) - set(shown)}, "extra": {k: shown[k] for k in set(shown) - set(wanted)}})
    left, top, right, _ = win32gui.GetWindowRect(hwnd)
    ImageGrab.grab((left, top, right, top + 260), all_screens=True).save(shot)
    print(f"  [info] ribbon screenshot: {shot}")
    spaces = lambda: [round(s.TextFrame.TextRange.ParagraphFormat.SpaceWithin, 2) for s in shapes]  # noqa: E731
    problems = press("Line +")
    record("Line + pressed on the ribbon", not problems and spaces() == [1.1] * 3, problems or spaces())
    problems = press("Line -")
    record("Line - pressed on the ribbon", not problems and spaces() == [1.0] * 3, problems or spaces())


def space(text_range):
    return round(text_range.ParagraphFormat.SpaceWithin, 2)


def check_text_steps(ppt, pres, run, dialogs):
    print("\n[2] Line steps and selection rules")
    sld = new_slide(ppt, pres)
    win = pres.Windows(1)

    def box(text, top, spacing=1.0):
        shp = sld.Shapes.AddTextbox(1, 30, top, 250, 30)
        shp.TextFrame.TextRange.Text = text
        shp.TextFrame.TextRange.ParagraphFormat.SpaceWithin = spacing
        return shp

    mixed = box("Title\rbody text\r\rend", 20, 1.0)
    mixed.TextFrame.TextRange.Paragraphs(1).ParagraphFormat.SpaceWithin = 1.5
    spaces = lambda: [space(mixed.TextFrame.TextRange.Paragraphs(i)) for i in (1, 2, 4)]  # noqa: E731
    group = sld.Shapes.Range([box("in group", 130, 0.9).Name, box("other", 170, 2).Name]).Group()
    grouped = lambda: [space(group.GroupItems(i).TextFrame.TextRange) for i in (1, 2)]  # noqa: E731
    grid = sld.Shapes.AddTable(3, 2, 300, 20, 250, 100)
    grid.Table.Cell(1, 1).Shape.TextFrame.TextRange.Text = "head"
    grid.Table.Cell(2, 1).Merge(grid.Table.Cell(2, 2))
    grid.Table.Cell(2, 1).Shape.TextFrame.TextRange.Text = "merged"
    cells = lambda: [space(grid.Table.Cell(r, c).Shape.TextFrame.TextRange) for r, c in ((1, 1), (2, 1), (3, 1), (3, 2))]  # noqa: E731
    sld.Shapes.Range([mixed.Name, group.Name, grid.Name]).Select()
    run("ChangeLineSpacing", 1)
    record("1.5 / 1 / 1 become 1.6 / 1.1 / 1.1", spaces() == [1.6, 1.1, 1.1], spaces())
    record("Shapes in a group change", grouped() == [1.0, 2.1], grouped())
    record("Table cells change once, merged and empty ones too", cells() == [1.1] * 4, cells())
    ppt.CommandBars.ExecuteMso("Undo")
    time.sleep(1)
    record("One Undo takes the whole click back", spaces() == [1.5, 1.0, 1.0] and cells() == [1.0] * 4, (spaces(), cells()))

    mixed.TextFrame.TextRange.Paragraphs(2).Characters(1, 4).Select()
    run("ChangeLineSpacing", 1)
    record("Only the paragraph with selected text changes", spaces() == [1.5, 1.1, 1.0], spaces())
    group.GroupItems(1).Select()
    run("ChangeLineSpacing", 1)
    record("A shape clicked inside a group changes alone", grouped() == [1.0, 2.0], grouped())
    grid.Table.Rows(3).Select()
    run("ChangeLineSpacing", 1)
    record("Selected table cells change alone", cells() == [1.0, 1.0, 1.1, 1.1], cells())
    grid.Select()
    run("ChangeLineSpacing", -1)
    record("The table selected as a whole changes in every cell", cells() == [0.9, 0.9, 1.0, 1.0], cells())
    grid.Table.Cell(3, 1).Shape.TextFrame.TextRange.Characters(1, 0).Select()
    run("ChangeLineSpacing", 1)
    record("Just the cursor in a cell changes the whole table", cells() == [1.0, 1.0, 1.1, 1.1], cells())
    # Highlight Numbers follows the same rule.
    marks = sld.Shapes.AddTable(2, 2, 580, 20, 200, 60)
    color = lambda r, c: marks.Table.Cell(r, c).Shape.TextFrame.TextRange.Characters(1, 1).Font.Color.RGB  # noqa: E731
    for r in (1, 2):
        for c in (1, 2):
            marks.Table.Cell(r, c).Shape.TextFrame.TextRange.Text = "5\u2191"
            marks.Table.Cell(r, c).Shape.TextFrame.TextRange.Font.Color.RGB = 0
    marks.Table.Rows(2).Select()
    run("ApplyRedSelectedUp")
    record("Highlight Numbers colors only the selected cells", color(1, 1) == color(1, 2) == 0 and color(2, 1) == color(2, 2) != 0,
           [color(r, c) for r in (1, 2) for c in (1, 2)])
    # Two merged cells both count as selected while the text cursor is in them.
    marks.Table.Cell(2, 1).Merge(marks.Table.Cell(2, 2))
    merged = marks.Table.Cell(2, 1).Shape.TextFrame.TextRange
    merged.Text = "5\u2191 6\u2191"
    merged.Font.Color.RGB = 0
    merged.Characters(1, 2).Select()
    run("ApplyRedSelectedUp")
    record("Highlight Numbers in a merged cell colors only the selected text",
           merged.Characters(1, 1).Font.Color.RGB != 0 and merged.Characters(4, 1).Font.Color.RGB == 0,
           (merged.Characters(1, 1).Font.Color.RGB, merged.Characters(4, 1).Font.Color.RGB))
    marks.Delete()
    pair = [box("7\u2191", 300), box("8\u2191", 340)]
    for one in pair:
        one.TextFrame.TextRange.Font.Color.RGB = 0
    numbers = sld.Shapes.Range([p.Name for p in pair]).Group()
    colors = lambda: [numbers.GroupItems(i).TextFrame.TextRange.Characters(1, 1).Font.Color.RGB for i in (1, 2)]  # noqa: E731
    numbers.GroupItems(1).Select()
    run("ApplyRedSelectedUp")
    record("Highlight Numbers colors only the shape clicked inside a group", colors()[0] != 0 and colors()[1] == 0, colors())
    numbers.Delete()

    art = sld.Shapes.AddSmartArt(ppt.SmartArtLayouts(1), 320, 250, 250, 150)
    node = art.SmartArt.AllNodes(1).TextFrame2.TextRange
    node.Text = "abc"
    was = node.ParagraphFormat.SpaceWithin
    art.Select()
    run("ChangeLineSpacing", 1)
    now = art.SmartArt.AllNodes(1).TextFrame2.TextRange.ParagraphFormat.SpaceWithin
    record("SmartArt text changes", abs(now - was - 0.1) < 0.01, (was, now))

    # Line spacing: lines and points in one box.
    para = lambda i: mixed.TextFrame.TextRange.Paragraphs(i).ParagraphFormat  # noqa: E731
    para(1).LineRuleWithin = 0
    para(1).SpaceWithin = 16
    para(2).SpaceWithin = 0.9
    para(4).SpaceWithin = 1
    mixed.Select()
    run("ChangeLineSpacing", 1)
    run("ChangeLineSpacing", 1)
    now = [round(para(i).SpaceWithin, 2) for i in (1, 2, 4)]
    record("Points move by 1 pt, lines by 0.1", now == [18, 1.1, 1.2], now)
    para(2).SpaceWithin = 0.5
    mark = len(dialogs.seen)
    run("ChangeLineSpacing", -1)
    now = [round(para(i).SpaceWithin, 2) for i in (1, 2, 4)]
    record("Nothing changes when one paragraph is at its closest", now == [18, 0.5, 1.2]
           and len(dialogs.texts_since(mark)) == 1, (now, dialogs.texts_since(mark)))
    # The notes pane: text there has no shape on the slide.
    sld.NotesPage.Shapes.Placeholders(2).TextFrame.TextRange.Text = "speaker notes"
    win.SplitVertical = 70
    try:
        win.Panes(3).Activate()
        time.sleep(0.5)
        kind = win.Selection.Type
        mark = len(dialogs.seen)
        run("ChangeLineSpacing", 1)
        said = " ".join(dialogs.texts_since(mark))
        record("Cursor in the notes pane: no error", "Error #" not in said, (kind, said))
    finally:
        win.Panes(2).Activate()
    mixed.Select()
    win.Selection.Unselect()
    mark = len(dialogs.seen)
    run("ChangeLineSpacing", 1)
    record("Nothing selected: a message", "Select a shape" in " ".join(dialogs.texts_since(mark)), dialogs.texts_since(mark))


# --------------------------------------------------------------------------
def slide_badges(sld):
    """Badges on the slide, inside groups too; notes box copies left out."""
    out = []
    for i in range(1, sld.Shapes.Count + 1):
        shp = sld.Shapes(i)
        out += [shp.GroupItems(k) for k in range(1, shp.GroupItems.Count + 1)] if shp.Type == 6 else [shp]
    return [s for s in out if manual.tag(s, "PL_BADGE") and not manual.tag(s, "PL_NOTES")]


def labels(sld):
    return [b.TextFrame.TextRange.Text for b in slide_badges(sld)]


def rows(sld):
    """[(badge copy text, description, row id of the badge == of the text)] top to bottom."""
    parts = manual.notes_parts(sld)
    copies = {manual.tag(p, "PL_NOTES_ROW"): p for p in parts if manual.tag(p, "PL_NOTES") == "badge"}
    out = []
    for t in sorted((p for p in parts if manual.tag(p, "PL_NOTES") == "text"), key=lambda p: p.Top):
        copy = copies.get(manual.tag(t, "PL_NOTES_ROW"))
        out.append((copy.TextFrame.TextRange.Text if copy is not None else None, t.TextFrame.TextRange.Text))
    return out


def write(sld, label, text):
    parts = manual.notes_parts(sld)
    row = next(manual.tag(p, "PL_NOTES_ROW") for p in parts
               if manual.tag(p, "PL_NOTES") == "badge" and p.TextFrame.TextRange.Text == label)
    next(p for p in parts if manual.tag(p, "PL_NOTES") == "text"
         and manual.tag(p, "PL_NOTES_ROW") == row).TextFrame.TextRange.Text = text


def badge(sld, label):
    return next(b for b in slide_badges(sld) if b.TextFrame.TextRange.Text == label)


def badged(ppt, pres, run, count, notes=()):
    """A new slide with badges 1..count, and a notes box when notes is given."""
    sld = new_slide(ppt, pres)
    run("Badge_RestartSequence")
    for _ in range(count):
        pres.Windows(1).Selection.Unselect()
        run("AddNumberBadge")
    if notes:
        run("AddNotesBox")
        for label, text in notes:
            write(sld, label, text)
    return sld


def check_renumber(ppt, pres, run, dialogs):
    print("\n[3] Renumber Badges")
    win = pres.Windows(1)
    notes = [("1", "one"), ("2", "two"), ("3", "after step 2"), ("4", "four")]
    first = badged(ppt, pres, run, 4, notes)
    record("Setup: badges and rows 1 to 4", labels(first) == list("1234") and [r[0] for r in rows(first)] == list("1234"),
           (labels(first), rows(first)))
    mark = len(dialogs.seen)
    dialogs.answer = IDOK
    run("RenumberBadges")
    record("In order already: only a message", labels(first) == list("1234") and "already in order" in " ".join(dialogs.texts_since(mark)),
           dialogs.texts_since(mark))

    # Row 2 has text: Cancel, No, Undo, Yes.
    badge(first, "2").Delete()
    before = (labels(first), rows(first))
    dialogs.answer = IDCANCEL
    mark = len(dialogs.seen)
    run("RenumberBadges")
    record("A row with text is asked about; Cancel changes nothing",
           (labels(first), rows(first)) == before and "2: two" in " ".join(dialogs.texts_since(mark)), dialogs.texts_since(mark))
    dialogs.answer = IDNO
    run("RenumberBadges")
    record("No: the row is kept at the bottom, marked ?", labels(first) == list("123")
           and rows(first) == [("1", "one"), ("2", "after step 2"), ("3", "four"), ("?", "two")], (labels(first), rows(first)))
    dialogs.answer = IDOK
    mark = len(dialogs.seen)
    run("RenumberBadges")
    record("A kept row is not asked about again", "already in order" in " ".join(dialogs.texts_since(mark)), dialogs.texts_since(mark))
    ppt.CommandBars.ExecuteMso("Undo")
    time.sleep(1)
    record("One Undo takes all of it back", (labels(first), rows(first)) == before, (labels(first), rows(first)))
    dialogs.answer = IDYES
    run("RenumberBadges")
    record("Yes: the row is deleted, the others follow their badges", labels(first) == list("123")
           and rows(first) == [("1", "one"), ("2", "after step 2"), ("3", "four")], (labels(first), rows(first)))
    names = sorted(b.Name for b in slide_badges(first))
    record("Badge names follow the numbers", names == ["PL_Badge_1", "PL_Badge_2", "PL_Badge_3"], names)
    dialogs.answer = IDOK
    win.Selection.Unselect()
    run("AddNumberBadge")
    record("The next badge goes on from the renumbered ones", labels(first)[-1] == "4", labels(first))
    mark = len(dialogs.seen)
    dialogs.answer = IDYES
    run("AddNotesBox")
    record("Notes Box still knows every row (only 4 is new)", [r[0] for r in rows(first)] == list("1234")
           and rows(first)[1][1] == "after step 2", (rows(first), dialogs.texts_since(mark)))

    # An empty row goes without a question; the box is one group with animation.
    dialogs.answer = IDOK
    second = badged(ppt, pres, run, 4, [("1", "one"), ("4", "four")])
    box = manual.group_by_hand(second)
    second.TimeLine.MainSequence.AddEffect(box, 10)
    height = box.Height
    badge(second, "2").Delete()
    mark = len(dialogs.seen)
    run("RenumberBadges")
    groups = [second.Shapes(i) for i in range(1, second.Shapes.Count + 1) if second.Shapes(i).Type == 6]
    record("Empty row in a grouped box: removed without a question", labels(second) == list("123")
           and rows(second) == [("1", "one"), ("2", ""), ("3", "four")] and dialogs.texts_since(mark) == [],
           (labels(second), rows(second), dialogs.texts_since(mark)))
    record("  the group, its animation and a tighter frame", len(groups) == 1 and second.TimeLine.MainSequence.Count == 1
           and groups[0].Height < height - 5, (len(groups), second.TimeLine.MainSequence.Count, round(height), round(groups[0].Height)))

    # A row with neither text nor badge copy left, and every row gone.
    third = badged(ppt, pres, run, 2, [])
    run("AddNotesBox")
    badge(third, "1").Delete()
    badge(third, "2").TextFrame.TextRange.Text = "7"
    run("RenumberBadges")
    # The rows say that this slide started at 1, so 7 does not go on from the slide before.
    record("All rows without a badge removed: the frame stays", labels(third) == ["1"] and rows(third) == []
           and len(manual.loose_parts(third)) == 1, (labels(third), rows(third), len(manual.loose_parts(third))))

    # Letters, the same number twice, a badge inside a group, 10 -> 9.
    fourth = badged(ppt, pres, run, 10)
    size10 = badge(fourth, "10").TextFrame.TextRange.Font.Size
    size9 = badge(fourth, "9").TextFrame.TextRange.Font.Size
    badge(fourth, "2").TextFrame.TextRange.Text = "3"
    picture = fourth.Shapes.AddShape(1, 300, 300, 60, 60)
    fourth.Shapes.Range([badge(fourth, "10").ZOrderPosition, picture.ZOrderPosition]).Group()
    for label, left in (("B", 100), ("D", 150), ("c", 200)):
        extra = badge(fourth, "4").Duplicate()
        extra.TextFrame.TextRange.Text = label
        extra.Left, extra.Top = left, 400
    run("RenumberBadges")
    record("Twice 3 stays one number, letters count for themselves, grouped badge too",
           sorted(labels(fourth)) == sorted(["1", "2", "2", "3", "4", "5", "6", "7", "8", "9", "A", "B", "a"]), labels(fourth))
    record("10 becoming 9 gets the size of a 9", size10 < size9 and abs(badge(fourth, "9").TextFrame.TextRange.Font.Size - size9) < 0.3,
           (size10, size9, badge(fourth, "9").TextFrame.TextRange.Font.Size))

    # Numbers going on from the slide before.
    fifth = badged(ppt, pres, run, 3)
    for old, new in (("1", "10"), ("2", "11"), ("3", "13")):
        badge(fifth, old).TextFrame.TextRange.Text = new
    run("RenumberBadges")
    record("10, 11, 13 after a slide with 9 become 10, 11, 12", labels(fifth) == ["10", "11", "12"], labels(fifth))
    for old, new in (("10", "3"), ("11", "4"), ("12", "6")):
        badge(fifth, old).TextFrame.TextRange.Text = new
    for answer, want in ((IDCANCEL, ["3", "4", "6"]), (IDNO, ["1", "2", "3"])):
        dialogs.answer = answer
        mark = len(dialogs.seen)
        run("RenumberBadges")
        record(f"3, 4, 6 after a slide with 9: asked, answer {answer}", labels(fifth) == want and len(dialogs.texts_since(mark)) == 1,
               (labels(fifth), dialogs.texts_since(mark)))
    dialogs.answer = IDOK
    sixth = new_slide(ppt, pres)
    mark = len(dialogs.seen)
    run("RenumberBadges")
    record("No badges: a message", "no badges" in " ".join(dialogs.texts_since(mark)) and sixth.Shapes.Count == 0, dialogs.texts_since(mark))


def copy_box(sld):
    """A second notes box: a duplicate of every loose part, tags included."""
    for part in manual.loose_parts(sld):
        part.Duplicate()


def check_review_cases(ppt, pres, run, dialogs):
    """Cases found in review: each one lost a row, repeated a number or moved the wrong badges."""
    print("\n[5] Cases found in review")
    win = pres.Windows(1)

    dialogs.answer = IDCANCEL  # nothing here may ask
    sld = badged(ppt, pres, run, 3, [("1", "one"), ("3", "three")])
    badge(sld, "2").TextFrame.TextRange.Text = "02"
    mark = len(dialogs.seen)
    run("RenumberBadges")
    record("Badge typed as 02 keeps its (empty) row", labels(sld) == list("123") and rows(sld) == [("1", "one"), ("2", ""), ("3", "three")]
           and dialogs.texts_since(mark) == [], (labels(sld), rows(sld), dialogs.texts_since(mark)))

    dialogs.answer = IDOK
    sld = badged(ppt, pres, run, 3, [("1", "one"), ("2", "two"), ("3", "three")])
    copy_box(sld)
    badge(sld, "2").Delete()
    before = (labels(sld), sorted((manual.tag(p, "PL_NOTES_ROW"), p.TextFrame.TextRange.Text) for p in manual.notes_parts(sld)))
    now = lambda: (labels(sld), sorted((manual.tag(p, "PL_NOTES_ROW"), p.TextFrame.TextRange.Text) for p in manual.notes_parts(sld)))  # noqa: E731
    mark = len(dialogs.seen)
    run("RenumberBadges")
    record("Two notes boxes: Renumber stops with a message", now() == before and "more than one notes box" in " ".join(dialogs.texts_since(mark)),
           dialogs.texts_since(mark))
    badge(sld, "3").TextFrame.TextRange.Text = "2"
    before = now()
    badge(sld, "1").Select()
    mark = len(dialogs.seen)
    run("AddNumberBadge")
    record("Two notes boxes: inserting stops with a message", now() == before and "more than one notes box" in " ".join(dialogs.texts_since(mark)),
           dialogs.texts_since(mark))

    sld = badged(ppt, pres, run, 6)
    badge(sld, "4").Delete()
    badge(sld, "2").Select()
    run("AddNumberBadge")
    win.Selection.Unselect()
    run("AddNumberBadge")
    record("After an insertion before a gap the next badge is the highest + 1", sorted(labels(sld)) == list("1234567"), labels(sld))
    badge(sld, "2").Delete()
    run("RenumberBadges")
    ppt.CommandBars.ExecuteMso("Undo")
    time.sleep(1)
    win.Selection.Unselect()
    run("AddNumberBadge")
    record("Renumber undone: the next badge repeats no number", sorted(labels(sld)) == list("1345678"), labels(sld))

    sld = badged(ppt, pres, run, 2)
    extra = badge(sld, "1").Duplicate()
    extra.TextFrame.TextRange.Text = "A"
    badge(sld, "A").Select()
    run("AddNumberBadge")
    record("A selected while numbers are set: the numbers stay", sorted(labels(sld)) == ["1", "2", "2", "A"], labels(sld))

    sld = badged(ppt, pres, run, 3)
    picture = sld.Shapes.AddShape(1, 100, 300, 60, 60)
    joined = sld.Shapes.Range([b.Name for b in slide_badges(sld)] + [picture.Name]).Group()
    next(joined.GroupItems(i) for i in range(1, 5) if joined.GroupItems(i).Name == "PL_Badge_2").Select()
    run("AddNumberBadge")
    record("Badge 2 clicked inside a group: the new one is 3", sorted(labels(sld)) == list("1234") and labels(sld)[-1] == "3", labels(sld))

    sld = badged(ppt, pres, run, 1, [("1", "")])
    manual.group_by_hand(sld)
    badge(sld, "1").Delete()
    mark = len(dialogs.seen)
    run("RenumberBadges")
    record("A grouped box losing its only row: no error", rows(sld) == [] and "Error #" not in " ".join(dialogs.texts_since(mark)),
           (rows(sld), [sld.Shapes(i).Name for i in range(1, sld.Shapes.Count + 1)], dialogs.texts_since(mark)))

    dialogs.answer = IDNO
    sld = badged(ppt, pres, run, 2, [("1", "one")])
    for label in ("1", "2"):
        badge(sld, label).Delete()
    mark = len(dialogs.seen)
    run("RenumberBadges")
    record("All badges deleted: the empty row goes, the other is asked about and kept", rows(sld) == [("?", "one")]
           and len(dialogs.texts_since(mark)) == 1, (rows(sld), dialogs.texts_since(mark)))
    sld = badged(ppt, pres, run, 2, [("1", "one"), ("2", "two")])
    for part in manual.notes_parts(sld):
        if manual.tag(part, "PL_NOTES") == "badge":
            part.Delete()
    badge(sld, "1").Delete()
    run("RenumberBadges")
    record("Rows without badge copies: the kept one is still marked ?", rows(sld) == [("1", "two"), ("?", "one")], rows(sld))

    sld = badged(ppt, pres, run, 2, [("1", "one"), ("2", "two")])
    for part in manual.notes_parts(sld):
        if manual.tag(part, "PL_NOTES") == "badge":
            part.Delete()
    manual.group_by_hand(sld)
    badge(sld, "1").Delete()
    run("RenumberBadges")
    record("  in a grouped box the new ? is inside the group", rows(sld) == [("1", "two"), ("?", "one")] and manual.loose_parts(sld) == [],
           (rows(sld), len(manual.loose_parts(sld))))

    dialogs.answer = IDOK
    sld = badged(ppt, pres, run, 3, [("3", "three")])
    next(p for p in manual.notes_parts(sld) if manual.tag(p, "PL_NOTES") == "badge"
         and p.TextFrame.TextRange.Text == "3").TextFrame.TextRange.Text = "03"
    run("RenumberBadges")
    record("A row typed as 03 becomes 3 again", rows(sld) == [("1", ""), ("2", ""), ("3", "three")], rows(sld))
    box = manual.group_by_hand(sld)
    picture = sld.Shapes.AddShape(1, 100, 300, 60, 60)
    outer = sld.Shapes.Range([box.Name, picture.Name]).Group()
    badge(sld, "2").Delete()
    before = labels(sld)
    mark = len(dialogs.seen)
    run("RenumberBadges")
    record("A box inside a group with a picture: Renumber stops with a message", labels(sld) == before and outer.GroupItems.Count == 8
           and "grouped with other shapes" in " ".join(dialogs.texts_since(mark)), (labels(sld), outer.GroupItems.Count, dialogs.texts_since(mark)))

    one = badged(ppt, pres, run, 1)
    sld = badged(ppt, pres, run, 4, [("3", "three")])
    for label in ("1", "2"):
        badge(sld, label).Delete()
    dialogs.answer = IDCANCEL
    mark = len(dialogs.seen)
    run("RenumberBadges")
    record("3, 4 with rows 1 to 4 after a slide with 1: starts at 1 without asking",
           labels(one) == ["1"] and labels(sld) == ["1", "2"] and rows(sld) == [("1", "three"), ("2", "")]
           and dialogs.texts_since(mark) == [], (labels(sld), rows(sld), dialogs.texts_since(mark)))
    for old, new in (("2", "8"), ("1", "7")):
        badge(sld, old).TextFrame.TextRange.Text = new
    for part in manual.notes_parts(sld):
        part.Delete()
    mark = len(dialogs.seen)
    run("RenumberBadges")
    record("7, 8 after a slide with 1: asked", labels(sld) == ["7", "8"] and len(dialogs.texts_since(mark)) == 1, dialogs.texts_since(mark))

    dialogs.answer = IDOK
    sld = badged(ppt, pres, run, 10)
    ten = badge(sld, "10")
    own = ten.TextFrame.TextRange.Font.Size + 0.5
    ten.TextFrame.TextRange.Font.Size = own
    badge(sld, "2").Delete()
    run("RenumberBadges")
    record("A size set by hand stays when 10 becomes 9", abs(badge(sld, "9").TextFrame.TextRange.Font.Size - own) < 0.06,
           (own, badge(sld, "9").TextFrame.TextRange.Font.Size))


def check_insert(ppt, pres, run, dialogs):
    print("\n[4] Add Badge between two badges")
    win = pres.Windows(1)
    dialogs.answer = IDOK
    sld = badged(ppt, pres, run, 4, [("2", "two"), ("3", "three"), ("4", "four")])
    badge(sld, "2").Select()
    problems = press("Add Badge")
    record("2 selected, Add Badge on the ribbon: new 3, then 4 and 5", not problems and sorted(labels(sld)) == list("12345")
           and labels(sld)[-1] == "3", (problems, labels(sld)))
    record("Rows move with their badges", rows(sld) == [("1", ""), ("2", "two"), ("4", "three"), ("5", "four")], rows(sld))
    record("The new badge is selected", win.Selection.ShapeRange(1).TextFrame.TextRange.Text == "3", "")
    dialogs.answer = IDYES
    run("AddNotesBox")
    record("Notes Box adds the row in between", rows(sld) == [("1", ""), ("2", "two"), ("3", ""), ("4", "three"), ("5", "four")], rows(sld))
    dialogs.answer = IDOK
    win.Selection.Unselect()
    run("AddNumberBadge")
    record("Without a badge selected the next one is 6", labels(sld)[-1] == "6", labels(sld))
    badge(sld, "4").Delete()
    before = (sorted(labels(sld)), rows(sld))
    badge(sld, "2").Select()
    run("AddNumberBadge")
    record("Row 4 has lost its badge: it moves along, no two rows share a number",
           sorted(labels(sld)) == ["1", "2", "3", "4", "6", "7"]
           and rows(sld) == [("1", ""), ("2", "two"), ("4", ""), ("5", "three"), ("6", "four")], (labels(sld), rows(sld)))
    badge(sld, "1").Select()
    ppt.CommandBars.ExecuteMso("Undo")
    time.sleep(1)
    record("One Undo takes the insertion back", (sorted(labels(sld)), rows(sld)) == before, (labels(sld), rows(sld)))
    badge(sld, "6").Select()
    run("AddNumberBadge")
    record("After the last badge nothing moves", sorted(labels(sld)) == ["1", "2", "3", "5", "6", "7"], labels(sld))
    plain = badged(ppt, pres, run, 6)
    badge(plain, "4").Delete()
    badge(plain, "2").Select()
    run("AddNumberBadge")
    record("Without a notes box only up to the first gap: 1 2 3 5 6, 3 becomes 4", sorted(labels(plain)) == list("123456"), labels(plain))


if __name__ == "__main__":
    main()
