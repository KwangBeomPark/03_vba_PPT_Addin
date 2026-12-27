"""
Live check of Table Lines, Merge Text and Split Text (1.7.0) in real PowerPoint:

1. Table Lines pressed on the real ribbon: a line above and below the header and
   one at the bottom, bold header, no other line and no fill; fonts, italics,
   text color, size and alignment, row heights and column widths stay.
2. Hand-made fills and lines, white header text on a dark fill, header rows
   (merged cells, selected cells), Table Settings, several tables, one Undo.
3. Merge Text pressed on the ribbon: order, formats, bullets, links, the format
   of the top box, animations, what is refused, one Undo.
4. Split Text pressed on the ribbon: parts by size or by paragraph, text that
   does not move, list numbers, stacking order, animations, what is refused.

Usage (PowerPoint closed; it brings PowerPoint to the front, sends no keys):
    python scripts/test_table_text_live.py [--ppam release\\PLToolsPPTAddin_v1_7_0.ppam] [--picture file.png]
Default: the newest release\\PLToolsPPTAddin_v<x_y_z>.ppam.

The add-in is loaded under a scratch name with installed PL Tools add-ins
unloaded for the session only; the table settings in the registry are put back.
"""
import argparse
import os
import sys
import time
import traceback

import pythoncom
import win32api
import win32com.client
import win32con
import win32gui

sys.stdout.reconfigure(encoding="utf-8")
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import test_adjust_tools_live as adjust  # noqa: E402
import test_manual_tools_live as manual  # noqa: E402
import test_ux_features_live as live  # noqa: E402

record, new_slide, press, results = adjust.record, adjust.new_slide, adjust.press, adjust.results
SCRATCH = adjust.SCRATCH
DEFAULTS = ("#808080", "1")
GRAY, NAVY, RED, WHITE = 0x808080, 0x602000, 0x3232DC, 0xFFFFFF
TOP, LEFT, BOTTOM, RIGHT = 1, 2, 3, 4


# Read and written by the add-in itself: run from a packaged app, Python sees a
# private copy of HKCU and not the values PowerPoint uses.
def read_settings(run):
    return run("Settings_GetTableLineColor"), str(run("Settings_GetTableLineWeight"))


def write_settings(run, values):
    run("Settings_SaveTableLineColor", values[0])
    run("Settings_SaveTableLineWeight", values[1])


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--ppam", default=None)
    ap.add_argument("--picture", default=None, help="saves the first test slide as a picture")
    args = ap.parse_args()
    ppam = os.path.abspath(args.ppam) if args.ppam else live.latest_ppam()
    print(f"[info] add-in under test: {ppam}")
    if live.powerpoint_running():
        raise SystemExit("PowerPoint is running; close it before running this test.")
    error = None
    try:
        run_test(ppam, args.picture)
    except Exception:  # noqa: BLE001
        error = traceback.format_exc()
    try:
        adjust.finish_session()
    except Exception:  # noqa: BLE001
        record("PowerPoint closed and add-ins checked after the test", False, traceback.format_exc().strip().splitlines()[-1])
    if error:
        print(error)
        record("Test ran to the end without an error", False, error.strip().splitlines()[-1])
    failed = [r for r in results if not r[1]]
    print(f"{len(results) - len(failed)}/{len(results)} checks passed")
    sys.exit(1 if failed else 0)


def run_test(ppam, picture):
    session = adjust.SESSION
    ppt = win32com.client.DispatchEx("PowerPoint.Application")
    ppt.Visible = True
    time.sleep(2)
    session.update(installed={}, tmp="", quit=False)
    pres = before = None
    run = lambda m, *x: ppt.Run(f"{SCRATCH}!{m}", *x)  # noqa: E731
    dialogs = manual.DialogAnswerer()
    dialogs.thread.start()
    try:
        session["installed"], session["tmp"] = live.add_scratch_addin(ppt, ppam, SCRATCH)
        before = read_settings(run)
        write_settings(run, DEFAULTS)
        pres = ppt.Presentations.Add(True)
        check_table_look(ppt, pres, run, picture)
        check_table_fonts(ppt, pres, run)
        check_table_cases(ppt, pres, run, dialogs)
        check_merge(ppt, pres, run, dialogs)
        check_split(ppt, pres, run, dialogs, picture)
    finally:
        dialogs.stop_event.set()
        if before is not None:
            write_settings(run, before)
            record("Table settings back to the start state", read_settings(run) == before, before)
        if pres is not None:
            try:
                pres.Saved = True
                pres.Close()
            except Exception as e:  # noqa: BLE001
                print("[warn] closing the test presentation:", e)
            pres = None
        live.remove_scratch_addin(ppt, SCRATCH, session["installed"])
        session["quit"] = live.quit_if_empty(ppt)
        ppt = None


# --------------------------------------------------------------------------
DATA = [["\uad6c\ubd84", "1\uc6d4", "2\uc6d4", "\uc99d\uac10"], ["\uc81c\ud488 A", "120", "132", "+10%"],
        ["\uc81c\ud488 B", "98", "93", "-5%"], ["\ud569\uacc4", "218", "225", "+3%"]]


def add_table(sld, left, top, data=DATA):
    shp = sld.Shapes.AddTable(len(data), len(data[0]), left, top, 380, 130)
    for r, row in enumerate(data, 1):
        for c, text in enumerate(row, 1):
            cell_text(shp, r, c).Text = text
            cell_text(shp, r, c).Font.Size = 13
    return shp


def cell_text(shp, r, c):
    return shp.Table.Cell(r, c).Shape.TextFrame.TextRange


def lines(shp):
    """(horizontal edges with a line in every column, 0 = top; edges with a line in some columns only; vertical lines)"""
    t = shp.Table
    rows, cols = t.Rows.Count, t.Columns.Count
    ends = [shp.Top + sum(t.Rows(i).Height for i in range(1, r + 1)) for r in range(rows + 1)]

    def on(r, c, side):
        """A merged cell reports the lines of the whole merged area at each of its places."""
        area = t.Cell(r, c).Shape
        if side == TOP and abs(area.Top - ends[r - 1]) > 1 or side == BOTTOM and abs(area.Top + area.Height - ends[r]) > 1:
            return False
        return bool(t.Cell(r, c).Borders(side).Visible)

    def inside(edge, c):
        """The edge runs through a merged cell, where no line can be."""
        return 0 < edge < rows and t.Cell(edge, c).Shape.Top + t.Cell(edge, c).Shape.Height > ends[edge] + 1

    full, part = [], []
    for edge in range(rows + 1):
        drawn = [(edge > 0 and on(edge, c, BOTTOM)) or (edge < rows and on(edge + 1, c, TOP)) for c in range(1, cols + 1)
                 if not inside(edge, c)]
        if drawn and all(drawn):
            full.append(edge)
        elif any(drawn):
            part.append(edge)
    vertical = [(r, c) for r in range(1, rows + 1) for c in range(1, cols + 1) if on(r, c, LEFT) or on(r, c, RIGHT)]
    return full, part, vertical


def filled(shp):
    t = shp.Table
    return [(r, c) for r in range(1, t.Rows.Count + 1) for c in range(1, t.Columns.Count + 1) if t.Cell(r, c).Shape.Fill.Visible]


def bold_rows(shp):
    t = shp.Table
    return [r for r in range(1, t.Rows.Count + 1) if all(cell_text(shp, r, c).Font.Bold for c in range(1, t.Columns.Count + 1))]


def report_look(shp, header=1):
    return lines(shp) == (sorted({0, header, shp.Table.Rows.Count}), [], []) and not filled(shp) and bold_rows(shp) == list(range(1, header + 1))


def look(shp):
    return {"lines": lines(shp), "filled": filled(shp)[:3], "bold": bold_rows(shp)}


def check_table_look(ppt, pres, run, picture):
    print("\n[1] Table Lines on the real ribbon")
    sld = new_slide(ppt, pres)
    plain, navy = add_table(sld, 20, 20), add_table(sld, 20, 200)
    cell_text(plain, 3, 4).Font.Color.RGB = RED
    cell_text(plain, 2, 2).ParagraphFormat.Alignment = 3
    plain.Table.Columns(1).Width = 130
    for c in range(1, 5):
        navy.Table.Cell(1, c).Shape.Fill.ForeColor.RGB = NAVY
        cell_text(navy, 1, c).Font.Color.RGB = WHITE
        for side in (TOP, LEFT, BOTTOM, RIGHT):
            navy.Table.Cell(3, c).Borders(side).ForeColor.RGB = 0
            navy.Table.Cell(3, c).Borders(side).Weight = 3
    navy.Table.Cell(2, 2).Borders(5).ForeColor.RGB = 0
    navy.Table.Cell(2, 2).Borders(5).Weight = 1
    hwnd = win32gui.FindWindow("PPTFrameClass", None)
    live.bring_to_front(hwnd)
    time.sleep(1)
    widths = lambda: [round(plain.Table.Columns(c).Width, 1) for c in range(1, 5)]  # noqa: E731
    before = (widths(), round(plain.Height, 1))
    plain.Select()
    problems = press("Table Lines")
    record("One click: header and bottom lines only, bold header, no fill", not problems and report_look(plain), problems or look(plain))
    kept = (cell_text(plain, 3, 4).Font.Color.RGB, cell_text(plain, 2, 2).ParagraphFormat.Alignment, cell_text(plain, 2, 2).Font.Size)
    record("Red text, right alignment, size and widths stay", kept == (RED, 3, 13) and (widths(), round(plain.Height, 1)) == before,
           (kept, before, widths()))
    border = plain.Table.Cell(1, 1).Borders(TOP)
    record("Lines are gray, 1 pt at first", (border.ForeColor.RGB, border.Weight) == (GRAY, 1), (hex(border.ForeColor.RGB), border.Weight))
    ppt.CommandBars.ExecuteMso("Undo")
    time.sleep(1)
    plain = sld.Shapes(1)
    record("One Undo brings the old table back", len(filled(plain)) == 16 and cell_text(plain, 1, 1).Font.Bold != 0, look(plain))
    plain.Select()
    run("FormatTableLines")
    run("FormatTableLines")
    record("Running it twice changes nothing more", report_look(plain), look(plain))
    navy.Select()
    run("FormatTableLines")
    record("Hand-made fills and black lines go too", report_look(navy) and not navy.Table.Cell(2, 2).Borders(5).Visible, look(navy))
    record("White header text on a dark fill becomes readable", cell_text(navy, 1, 1).Font.Color.RGB == 0, hex(cell_text(navy, 1, 1).Font.Color.RGB))
    if picture:
        sld.Export(os.path.abspath(picture), "PNG", 1600, 900)


def fonts(shp):
    """Every character's fonts and italics, cell by cell; an empty cell by its own font."""
    t, found = shp.Table, {}
    for r in range(1, t.Rows.Count + 1):
        for c in range(1, t.Columns.Count + 1):
            tr = cell_text(shp, r, c)
            parts = [tr.Characters(i, 1).Font for i in range(1, tr.Length + 1)] or [tr.Font]
            found[r, c] = [(f.Name, f.NameAscii, f.NameFarEast, f.NameComplexScript, bool(f.Italic)) for f in parts]
    return found


def check_table_fonts(ppt, pres, run):
    """ApplyStyle resets font names and italics (the defect of 1.7.0)."""
    print("\n[1b] Table Lines keeps the fonts")
    sld = new_slide(ppt, pres)
    shp = add_table(sld, 20, 20)
    for c in range(1, 5):
        cell_text(shp, 1, c).Font.Name = "Georgia"
        cell_text(shp, 1, c).Font.NameFarEast = "Batang"
    mixed = cell_text(shp, 2, 1)
    mixed.Text = "\uac00\ub098\ub2e4\ub77c ab cd"
    mixed.Characters(3, 2).Font.NameFarEast = "Batang"
    mixed.Characters(6, 2).Font.Name = "Courier New"
    mixed.Characters(6, 2).Font.Italic = -1
    mixed.Characters(9, 2).Font.NameComplexScript = "Tahoma"
    # As Apply Font writes them: one name for Korean, another for Latin letters.
    applied = cell_text(shp, 2, 3)
    applied.Text = "\uac00\ub098 ab 12"
    applied.Font.Name = applied.Font.NameFarEast = "Batang"
    applied.Font.NameAscii = applied.Font.NameOther = "Courier New"
    lines_text = cell_text(shp, 2, 2)
    lines_text.Text = "a\r\rb\x0bc"
    lines_text.Font.Name = "Times New Roman"
    lines_text.Font.Italic = -1
    cell_text(shp, 3, 1).Text = ""
    cell_text(shp, 3, 1).Font.Name = "Georgia"
    cell_text(shp, 3, 1).Font.Italic = -1
    # Fits its line in Arial Narrow, not in the wider theme font.
    narrow = cell_text(shp, 4, 2)
    narrow.Font.Name = "Arial Narrow"
    narrow.Text = "i"
    height = shp.Table.Rows(4).Height
    while shp.Table.Rows(4).Height == height and narrow.Length < 60:
        narrow.InsertAfter("m")
    narrow.Characters(narrow.Length, 1).Delete()
    shp.Table.Rows(4).Height = height
    one_line = (narrow.Lines().Count, shp.Table.Rows(4).Height == height)
    # Merged in another row: its two paragraphs make that row taller.
    shp.Table.Cell(3, 3).Merge(shp.Table.Cell(3, 4))
    cell_text(shp, 3, 3).Font.Name = "Verdana"
    # The sample is only good if the row really grows while the font is gone.
    bare = shp.Duplicate()(1)
    bare.Table.ApplyStyle("{2D5ABB26-0587-4C30-8999-92F81FD0307C}", False)
    grown = bare.Table.Rows(4).Height > height + 1
    bare.Delete()
    heights = lambda: [round(shp.Table.Rows(r).Height, 1) for r in range(1, 5)]  # noqa: E731
    before = (fonts(shp), heights())
    shp.Select()
    run("FormatTableLines")
    undo(ppt)
    shp = sld.Shapes(1)
    record("One Undo brings the fonts back as well", (fonts(shp), heights()) == before and len(filled(shp)) == 16, (heights(), len(filled(shp))))
    shp.Select()
    run("FormatTableLines")
    after = fonts(shp)
    record("Latin, East Asian and complex script fonts and italics stay, character by character", after == before[0],
           {k: (sorted(set(before[0][k])), sorted(set(after[k]))) for k in after if after[k] != before[0][k]} or "all the same")
    record("Rows stay as tall as they were", one_line == (1, True) and grown and heights() == before[1], (one_line, grown, before[1], heights()))
    record("  and the look is the same as ever", lines(shp)[0] == [0, 1, 4] and not filled(shp) and bold_rows(shp) == [1], look(shp))
    minor = pres.SlideMaster.Theme.ThemeFontScheme.MinorFont(1)
    theme_font = minor.Name
    minor.Name = other_font = "Tahoma" if theme_font == "Verdana" else "Verdana"
    linked = (cell_text(shp, 4, 3).Font.Name, cell_text(shp, 1, 1).Font.Name)
    minor.Name = theme_font
    record("Text in the theme's font still follows the theme", linked == (other_font, "Georgia"), linked)
    run("FormatTableLines")
    record("Pressing it again keeps them too", (fonts(shp), heights()) == before, heights())


def check_table_cases(ppt, pres, run, dialogs):
    print("\n[2] Header rows, settings, selections")
    sld = new_slide(ppt, pres)

    def formatted(shp, select):
        select(shp)
        run("FormatTableLines")
        return shp

    whole = lambda s: s.Select()  # noqa: E731
    two = add_table(sld, 20, 20)
    two.Table.Cell(1, 1).Merge(two.Table.Cell(2, 1))
    two.Table.Cell(1, 2).Merge(two.Table.Cell(1, 3))
    formatted(two, whole)
    record("A header cell merged over two rows: two header rows", report_look(two, 2), look(two))
    side = add_table(sld, 420, 20)
    side.Table.Cell(1, 1).Merge(side.Table.Cell(4, 1))
    formatted(side, whole)
    full, part, vertical = lines(side)
    record("A label merged along the whole table is not a header", full == [0, 1, 4] and not part and not vertical
           and not cell_text(side, 2, 2).Font.Bold, look(side))
    body = add_table(sld, 420, 180)
    body.Table.Cell(2, 1).Merge(body.Table.Cell(3, 1))
    formatted(body, whole)
    record("Merged cells below the header do not count", report_look(body), look(body))

    sld = new_slide(ppt, pres)
    picked = formatted(add_table(sld, 20, 20), lambda s: drag_over_rows(s, 2))
    record("The first two rows selected: two header rows", report_look(picked, 2), look(picked))
    column = formatted(add_table(sld, 420, 20), lambda s: s.Table.Columns(2).Select())
    record("A column selected: one header row", report_look(column), look(column))
    lower = formatted(add_table(sld, 20, 180), lambda s: s.Table.Rows(3).Select())
    record("A lower row selected: one header row", report_look(lower), look(lower))
    cursor = formatted(add_table(sld, 420, 180), lambda s: cell_text(s, 3, 2).Characters(1, 0).Select())
    record("Just the cursor in a cell: the whole table, one header row", report_look(cursor), look(cursor))

    run("Settings_SaveTableLineColor", "#002060")
    run("Settings_SaveTableLineWeight", "2.25")
    record("A weight outside 0.25 to 6 pt is refused", not run("Settings_SaveTableLineWeight", "0.1") and not run("Settings_SaveTableLineWeight", "x")
           and run("Settings_GetTableLineWeight") == 2.25, run("Settings_GetTableLineWeight"))
    sld.Shapes.Range([picked.Name, cursor.Name]).Select()
    run("FormatTableLines")
    drawn = [(s.Table.Cell(r, 1).Borders(side).ForeColor.RGB, s.Table.Cell(r, 1).Borders(side).Weight)
             for s in (picked, cursor) for r, side in ((1, TOP), (1, BOTTOM), (4, BOTTOM))]
    record("New color and weight on two tables at once, one header row again", set(drawn) == {(NAVY, 2.25)}
           and lines(picked) == ([0, 1, 4], [], []) and report_look(cursor), (drawn, look(picked)))
    write_settings(run, DEFAULTS)

    sld = new_slide(ppt, pres)
    single = formatted(add_table(sld, 20, 20, DATA[:1]), whole)
    record("A table of one row", report_look(single), look(single))
    dark = add_table(sld, 20, 180)
    sld.FollowMasterBackground = 0
    sld.Background.Fill.Solid()
    sld.Background.Fill.ForeColor.RGB = 0x201000
    dark.Table.Cell(2, 1).Shape.Fill.ForeColor.RGB = 0x00FFFF
    cell_text(dark, 2, 1).Font.Color.RGB = 0
    cell_text(dark, 1, 1).Font.Color.RGB = WHITE
    formatted(dark, whole)
    shades = [hex(cell_text(dark, r, 1).Font.Color.RGB) for r in (1, 2, 3)]
    record("On a dark slide all text of filled cells is readable without the fills", set(shades) == {hex(WHITE)}, shades)

    sld = new_slide(ppt, pres)
    master = pres.SlideMaster.Background.Fill
    master_color = master.ForeColor.RGB
    master.Solid()
    master.ForeColor.RGB = 0x201000
    themed = add_table(sld, 20, 20)
    themed.Table.Cell(1, 1).Shape.Fill.ForeColor.RGB = NAVY
    cell_text(themed, 1, 1).Font.Color.RGB = WHITE
    formatted(themed, whole)
    shade = hex(cell_text(themed, 1, 1).Font.Color.RGB)
    master.ForeColor.RGB = master_color
    record("A dark background that comes from the slide master counts too", shade == hex(WHITE), shade)

    sld = new_slide(ppt, pres)
    card = sld.Shapes.AddShape(1, 10, 10, 420, 200)
    card.Fill.ForeColor.RGB = 0x301800
    on_card = add_table(sld, 20, 20)
    for c in range(1, 5):
        on_card.Table.Cell(1, c).Shape.Fill.ForeColor.RGB = NAVY
        cell_text(on_card, 1, c).Font.Color.RGB = WHITE
    formatted(on_card, whole)
    shades = [hex(cell_text(on_card, r, 1).Font.Color.RGB) for r in (1, 2)]
    record("On a dark card on a white slide the text is readable", set(shades) == {hex(WHITE)}, shades)
    card.Fill.ForeColor.RGB = 0
    card.Fill.Transparency = 0.6
    cell_text(on_card, 2, 2).Font.Color.RGB = 0x999999
    on_card.Table.Cell(2, 2).Shape.Fill.ForeColor.RGB = 0
    formatted(on_card, whole)
    record("On a see-through card the shown color counts", cell_text(on_card, 2, 2).Font.Color.RGB != 0x999999,
           hex(cell_text(on_card, 2, 2).Font.Color.RGB))
    dark_part = sld.Shapes.AddShape(1, 450, 10, 420, 200)
    dark_part.Fill.ForeColor.RGB = 0x301800
    sld.Shapes.Range([dark_part.Name, sld.Shapes.AddShape(1, 450, 220, 20, 20).Name]).Group()
    on_group = add_table(sld, 460, 20)
    for c in range(1, 5):
        on_group.Table.Cell(1, c).Shape.Fill.ForeColor.RGB = NAVY
        cell_text(on_group, 1, c).Font.Color.RGB = WHITE
    formatted(on_group, whole)
    shades = [hex(cell_text(on_group, r, 4).Font.Color.RGB) for r in (1, 2)]
    record("  also when the card is part of a group", set(shades) == {hex(WHITE)}, shades)
    mixed = add_table(sld, 20, 260)
    for c in range(1, 5):
        mixed.Table.Cell(1, c).Shape.Fill.ForeColor.RGB = NAVY
        mixed.Table.Cell(2, c).Shape.Fill.ForeColor.RGB = WHITE
    cell_text(mixed, 1, 1).Text = "abcdefgh"
    cell_text(mixed, 1, 1).Font.Bold = 0
    cell_text(mixed, 1, 1).Font.Color.RGB = WHITE
    cell_text(mixed, 1, 1).Characters(1, 2).Font.Color.RGB = 0xFFFF
    cell_text(mixed, 1, 1).Characters(5, 2).Font.Italic = -1
    cell_text(mixed, 2, 2).Font.Color.RGB = WHITE
    mixed.Table.Cell(3, 2).Shape.Fill.ForeColor.RGB = 0
    mixed.Table.Cell(3, 2).Shape.Fill.Transparency = 0.9
    cell_text(mixed, 3, 2).Font.Color.RGB = WHITE
    formatted(mixed, whole)
    shades = [hex(cell_text(mixed, 1, 1).Characters(i, 1).Font.Color.RGB) for i in range(1, 9)]
    record("White header text in several formats: every part is readable", set(shades) == {"0x0"}, shades)
    shades = [hex(cell_text(mixed, r, 2).Font.Color.RGB) for r in (2, 3)]
    record("Text that was hidden before stays hidden (white fill, 90% transparent black)", set(shades) == {hex(WHITE)}, shades)

    note = sld.Shapes.AddTextbox(1, 500, 300, 100, 30)
    note.TextFrame.TextRange.Text = "text"
    for name, select in (("A text box selected", note.Select), ("Nothing selected", lambda: ppt.ActiveWindow.Selection.Unselect())):
        select()
        mark = len(dialogs.seen)
        run("FormatTableLines")
        record(name + ": a message", "Select a table" in " ".join(dialogs.texts_since(mark)), dialogs.texts_since(mark))


# --------------------------------------------------------------------------
def text_box(sld, text, left, top, width=220, size=14):
    shp = sld.Shapes.AddTextbox(1, left, top, width, 30)
    shp.TextFrame.TextRange.Text = text
    shp.TextFrame.TextRange.Font.Size = size
    return shp


def select(sld, *shapes):
    sld.Shapes.Range([s.Name for s in shapes]).Select()


def para(shp, i):
    return shp.TextFrame.TextRange.Paragraphs(i)


def runs2(shp, start, length=1):
    """TextFrame2 characters: dynamic dispatch reads the property without its arguments."""
    text = shp.TextFrame2.TextRange._oleobj_
    return win32com.client.Dispatch(text.Invoke(text.GetIDsOfNames("Characters"), 0, pythoncom.DISPATCH_PROPERTYGET, True, start, length))


def texts(sld):
    return [sld.Shapes(i).TextFrame.TextRange.Text for i in range(1, sld.Shapes.Count + 1)]


def undo(ppt):
    ppt.CommandBars.ExecuteMso("Undo")
    time.sleep(1)


def refused(sld, run, dialogs, macro, args, expected):
    """The command says why and leaves the slide as it is."""
    before, mark = texts(sld), len(dialogs.seen)
    run(macro, *args)
    said = " ".join(dialogs.texts_since(mark))
    return expected in said and texts(sld) == before, said or "no message"


def check_merge(ppt, pres, run, dialogs):
    print("\n[3] Merge Text")
    sld = new_slide(ppt, pres)
    low = text_box(sld, "last\rred end", 40, 200, 260, 11)
    para(low, 2).Font.Color.RGB = RED
    para(low, 2).ParagraphFormat.Alignment = 2
    right = text_box(sld, "second on the right", 320, 46, 150, 12)
    right.TextFrame.TextRange.Font.Color.ObjectThemeColor = 5
    right.TextFrame.TextRange.Font.Bold = -1
    top = text_box(sld, "Title", 40, 40, 200, 24)
    bullets = text_box(sld, "one\rtwo\x0btwo b", 40, 120, 220, 14)
    for i in (1, 2):
        para(bullets, i).ParagraphFormat.Bullet.Visible = -1
        para(bullets, i).ParagraphFormat.Bullet.Character = 0x2022
        para(bullets, i).ParagraphFormat.SpaceWithin = 1.3
    bullets.TextFrame2.TextRange.ParagraphFormat.LeftIndent = 18
    bullets.TextFrame2.TextRange.ParagraphFormat.FirstLineIndent = -18
    link = para(low, 1).Characters(1, 4)
    link.ActionSettings(1).Hyperlink.Address = "https://example.com/"
    names = [top.Name, right.Name, bullets.Name, low.Name]
    select(sld, low, right, bullets, top)
    problems = press("Merge Text")
    record("Four boxes become the top one, row by row, left to right", not problems and sld.Shapes.Count == 1 and sld.Shapes(1).Name == names[0]
           and texts(sld) == ["Title\rsecond on the right\rone\rtwo\x0btwo b\rlast\rred end"], problems or texts(sld))
    done = sld.Shapes(1)
    sizes = [round(para(done, i).Font.Size, 1) for i in range(1, 7)]
    record("Each text keeps its size", sizes == [24, 12, 14, 14, 11, 11], sizes)
    second = para(done, 2).Font
    record("Bold and theme color stay", (bool(second.Bold), second.Color.ObjectThemeColor, bool(para(done, 1).Font.Bold)) == (True, 5, False)
           and para(done, 6).Font.Color.RGB == RED, (second.Bold, second.Color.ObjectThemeColor, hex(para(done, 6).Font.Color.RGB)))
    form = [(bool(para(done, i).ParagraphFormat.Bullet.Visible), round(para(done, i).ParagraphFormat.SpaceWithin, 1),
             para(done, i).ParagraphFormat.Alignment) for i in range(1, 7)]
    record("Bullets, line spacing and alignment stay with their paragraph",
           form == [(False, 1.0, 1), (False, 1.0, 1), (True, 1.3, 1), (True, 1.3, 1), (False, 1.0, 1), (False, 1.0, 2)], form)
    linked = [(r.Text, r.ActionSettings(1).Hyperlink.Address) for r in (done.TextFrame.TextRange.Runs(i) for i in range(1, done.TextFrame.TextRange.Runs().Count + 1))
              if r.ActionSettings(1).Action == 7]
    record("A link stays on its words", linked == [("last", "https://example.com/")], linked)
    record("The box is as wide as the widest one", abs(done.Width - 260) < 0.5, done.Width)
    undo(ppt)
    record("One Undo brings all four back", sorted(sld.Shapes(i).Name for i in range(1, sld.Shapes.Count + 1)) == sorted(names), texts(sld))
    select(sld, *[sld.Shapes(n) for n in names])
    run("MergeTextBoxes", True)
    done = sld.Shapes(1)
    same = [(para(done, i).Font.Size, bool(para(done, i).Font.Bold), para(done, i).Font.Color.RGB, bool(para(done, i).ParagraphFormat.Bullet.Visible),
             para(done, i).ParagraphFormat.Alignment) for i in (1, 2, 3, 6)]
    record("Format of the top box: all text takes it", sld.Shapes.Count == 1 and len(set(same)) == 1 and same[0][0] == 24, same)

    sld = new_slide(ppt, pres)
    tall, left_low = text_box(sld, "right, tall", 300, 40, 150), text_box(sld, "left, lower", 40, 120, 150)
    tall.TextFrame2.AutoSize = 0
    tall.Height = 200
    select(sld, left_low, tall)
    run("MergeTextBoxes", False)
    record("A tall box whose text starts higher comes first", texts(sld) == ["right, tall\rleft, lower"], texts(sld))

    sld = new_slide(ppt, pres)
    marked, linked_box = text_box(sld, "yellow\rplain", 40, 40), text_box(sld, "see more", 40, 120)
    para(marked, 1).ParagraphFormat.Alignment = 2
    marked.TextFrame2.TextRange.Font.Highlight.RGB = 0x00FFFF
    linked_box.TextFrame.TextRange.ActionSettings(1).Hyperlink.Address = "https://example.com/"
    linked_box.TextFrame2.TextRange.Font.Line.Visible = -1
    linked_box.TextFrame2.TextRange.Font.Line.ForeColor.RGB = 0xFF0000
    two = [marked.Name, linked_box.Name]
    for one_format in (False, True):
        select(sld, *[sld.Shapes(n) for n in two])
        run("MergeTextBoxes", one_format)
        done = sld.Shapes(1)
        lit = [runs2(done, i).Font.Highlight.Type == 1 for i in (1, 8, 14)]
        outline = [bool(runs2(done, i).Font.Line.Visible) for i in (1, 14)]
        link = done.TextFrame.TextRange.Characters(15, 3).ActionSettings(1)
        kept = [texts(sld) == ["yellow\rplain\rsee more"], done.Name == two[0], para(done, 1).ParagraphFormat.Alignment == 2,
                link.Action == 7 and link.Hyperlink.Address == "https://example.com/",
                lit == ([True] * 3 if one_format else [True, True, False]), outline == [False, not one_format]]
        record("Highlight, outline and link, " + ("format of the top box" if one_format else "each its own"), sld.Shapes.Count == 1 and all(kept),
               (kept, lit, outline))
        undo(ppt)

    sld = new_slide(ppt, pres)
    whole_link, plain, shaded, hollow = (text_box(sld, t, 40, top) for t, top in (("link", 40), ("plain", 80), ("shaded", 120), ("hollow", 160)))
    whole_link.TextFrame.TextRange.ActionSettings(1).Hyperlink.Address = "https://example.com/"
    shaded.TextFrame2.TextRange.Font.Fill.ForeColor.ObjectThemeColor = 5
    shaded.TextFrame2.TextRange.Font.Fill.ForeColor.Brightness = 0.4
    hollow.TextFrame2.TextRange.Font.Line.Visible = -1
    hollow.TextFrame2.TextRange.Font.Fill.Visible = 0
    shaded.TextFrame.TextRange.Font.Shadow = -1
    shade = shaded.TextFrame.TextRange.Font.Color.RGB
    names = [b.Name for b in (whole_link, plain, shaded, hollow)]
    select(sld, whole_link, plain, shaded, hollow)
    run("MergeTextBoxes", False)
    done = sld.Shapes(1)
    actions = [para(done, i).Characters(1, 3).ActionSettings(1).Action for i in (1, 2, 3)]
    record("A link at the end of the top box does not spread", actions == [7, 0, 0], actions)
    record("A lighter theme color stays", para(done, 3).Font.Color.RGB == shade and round(runs2(done, 13).Font.Fill.ForeColor.Brightness, 1) == 0.4,
           (hex(shade), hex(para(done, 3).Font.Color.RGB)))
    shadows = [bool(runs2(done, i).Font.Shadow.Visible) for i in (7, 13, 20)]
    record("Text shadow stays with its text", shadows == [False, True, False], shadows)
    record("Outline-only text stays without fill", not runs2(done, 20).Font.Fill.Visible and bool(runs2(done, 8).Font.Fill.Visible),
           (runs2(done, 20).Font.Fill.Visible, runs2(done, 8).Font.Fill.Visible))
    undo(ppt)
    select(sld, *[sld.Shapes(n) for n in names[2:]])
    run("MergeTextBoxes", True)
    done = next(sld.Shapes(i) for i in range(1, sld.Shapes.Count + 1) if sld.Shapes(i).Name == names[2])
    record("  and is given to all text for one format", {para(done, i).Font.Color.RGB for i in (1, 2)} == {shade},
           [hex(para(done, i).Font.Color.RGB) for i in (1, 2)])

    sld = new_slide(ppt, pres)
    lists = [text_box(sld, "a\rb", 40, 40), text_box(sld, "c\rd", 40, 120)]
    for box, first in zip(lists, (1, 3)):
        for i in (1, 2):
            para(box, i).ParagraphFormat.Bullet.Type = 2
            para(box, i).ParagraphFormat.Bullet.Visible = -1
            para(box, i).ParagraphFormat.Bullet.StartValue = first
    select(sld, *lists)
    run("MergeTextBoxes", False)
    numbers = [para(sld.Shapes(1), i).ParagraphFormat.Bullet.Number for i in range(1, 5)]
    record("Lists 1, 2 and 3, 4 stay 1 to 4", numbers == [1, 2, 3, 4], numbers)

    sld = new_slide(ppt, pres)
    fixed, empty, small = text_box(sld, "first", 40, 40), text_box(sld, "", 40, 80), text_box(sld, "\r".join("abcdef"), 40, 110, 220, 20)
    fixed.TextFrame2.AutoSize = 0
    small.TextFrame2.AutoSize = 0
    small.Height = 70
    small.TextFrame2.AutoSize = 2
    time.sleep(1.5)
    shown = round(para(small, 1).Font.Size, 1)
    pitch = lambda s, i: round(para(s, i + 1).BoundTop - para(s, i).BoundTop, 1)  # noqa: E731
    shown_pitch = pitch(small, 2)
    small_name = small.Name
    effect = sld.TimeLine.MainSequence.AddEffect(small, 10)
    del effect
    select(sld, fixed, empty, small)
    mark = len(dialogs.seen)
    run("MergeTextBoxes", False)
    time.sleep(1)
    done = sld.Shapes(1)
    record("An empty box leaves no empty line; shrunk text keeps the size shown", texts(sld) == ["first\ra\rb\rc\rd\re\rf"] and shown < 20
           and round(para(done, 2).Font.Size, 1) == shown, (texts(sld), shown, para(done, 2).Font.Size))
    record("  and its lines stay as close as shown", abs(pitch(done, 3) - shown_pitch) < 0.3, (shown_pitch, pitch(done, 3)))
    record("A box of fixed height grows to its text", done.Height >= done.TextFrame.TextRange.BoundHeight, (done.Height, done.TextFrame.TextRange.BoundHeight))
    record("A lost animation is reported", "had an animation" in " ".join(dialogs.texts_since(mark)), (small_name, dialogs.texts_since(mark)))

    sld = new_slide(ppt, pres)
    head, body, tail = text_box(sld, "Head", 40, 40, 220, 28), text_box(sld, "body one\r", 40, 120, 220, 12), text_box(sld, "body two", 40, 200, 220, 12)
    head.TextFrame2.TextRange.Font.Fill.ForeColor.ObjectThemeColor = 13
    head.TextFrame2.TextRange.Font.Fill.ForeColor.Brightness = 0.5
    black = body.TextFrame.TextRange.Font.Color.RGB
    gray = head.TextFrame.TextRange.Font.Color.RGB
    select(sld, head, body, tail)
    run("MergeTextBoxes", False)
    done = sld.Shapes(1)
    gap = para(done, 4).BoundTop - para(done, 2).BoundTop
    record("An empty line keeps the size of its own box", gap < 32, gap)
    shades = [para(done, i).Font.Color.RGB for i in (1, 2, 4)]
    record("A lighter theme color at the top does not spread", gray != black and shades == [gray, black, black], [hex(c) for c in shades])

    sld = new_slide(ppt, pres)
    short, long = text_box(sld, "short", 40, 40), text_box(sld, "a long paragraph that wraps in its box " * 6, 40, 100, 260)
    short.TextFrame2.WordWrap = 0
    para(short, 1).ParagraphFormat.Bullet.Visible = -1
    middle, end = text_box(sld, "middle\r", 40, 300), text_box(sld, "end", 40, 360)
    select(sld, short, long, middle, end)
    run("MergeTextBoxes", False)
    done = sld.Shapes(1)
    record("A short box that does not wrap takes the width of the wrapping one", sld.Shapes.Count == 1 and abs(done.Width - 260) < 0.5, done.Width)
    marks = [bool(para(done, i).ParagraphFormat.Bullet.Visible) for i in range(1, 6)]
    record("An empty line gets no bullet from the top box", marks == [True, False, False, False, False], marks)

    sld = new_slide(ppt, pres)
    blank, only = text_box(sld, "", 40, 40), text_box(sld, "only", 40, 80)
    select(sld, blank, only)
    mark = len(dialogs.seen)
    run("MergeTextBoxes", False)
    record("An empty box and one with text: the empty one goes", texts(sld) == ["only"] and len(dialogs.seen) == mark, (texts(sld), dialogs.texts_since(mark)))

    sld = new_slide(ppt, pres)
    one, two, rect = text_box(sld, "one", 40, 40), text_box(sld, "two", 40, 80), sld.Shapes.AddShape(1, 300, 40, 100, 40)
    rect.TextFrame.TextRange.Text = "shape"
    one.Select()
    ok, said = refused(sld, run, dialogs, "MergeTextBoxes", (False,), "two or more")
    record("One box: a message, nothing changed", ok, said)
    select(sld, one, two, rect)
    ok, said = refused(sld, run, dialogs, "MergeTextBoxes", (False,), "Only plain text boxes")
    record("A shape among them: a message, nothing changed", ok, said)
    group = sld.Shapes.Range([one.Name, two.Name]).Group()
    group.Select()
    before, mark = group.GroupItems.Count, len(dialogs.seen)
    run("MergeTextBoxes", False)
    record("A group: a message, nothing changed", group.GroupItems.Count == before and len(dialogs.texts_since(mark)) == 1, dialogs.texts_since(mark))


def places(shp):
    """{text of a paragraph: (left, bottom of its first line)}"""
    out = {}
    for i in range(1, shp.TextFrame.TextRange.Paragraphs().Count + 1):
        one = para(shp, i)
        if one.Text.strip():
            line = one.Lines(1)
            out[one.Text.strip("\r")] = (round(line.BoundLeft, 1), round(line.BoundTop + line.BoundHeight, 1))
    return out


def moved(before, sld, names=None):
    now = {}
    for i in range(1, sld.Shapes.Count + 1):
        if names is None or sld.Shapes(i).Name in names:
            now.update(places(sld.Shapes(i)))
    if set(now) != set(before):
        return f"texts {sorted(now)}"
    return max(max(abs(now[k][0] - before[k][0]), abs(now[k][1] - before[k][1])) for k in before)


def check_split(ppt, pres, run, dialogs, picture):
    print("\n[4] Split Text")
    sld = new_slide(ppt, pres)
    back = sld.Shapes.AddShape(1, 20, 20, 60, 40)
    source = text_box(sld, "Big title\rsmall one\rsmall two\r\rnext head\rbody BIG text", 40, 40, 300, 12)
    front = sld.Shapes.AddShape(1, 500, 20, 60, 40)
    para(source, 1).Font.Size = 28
    para(source, 5).Font.Size = 20
    para(source, 6).Characters(6, 3).Font.Size = 16
    para(source, 2).Font.Color.RGB = RED
    para(source, 3).ParagraphFormat.Alignment = 3
    para(source, 3).ParagraphFormat.SpaceBefore = 0.5
    before, name = places(source), source.Name
    if picture:
        sld.Export(os.path.abspath(picture).replace(".png", "_before.png"), "PNG", 1200, 675)
    source.Select()
    problems = press("Split Text")
    if picture:
        sld.Export(os.path.abspath(picture).replace(".png", "_after.png"), "PNG", 1200, 675)
    parts = [t for t in texts(sld) if t]
    record("Cut where the size changes", not problems and parts == ["Big title", "small one\rsmall two", "next head", "body BIG text"], problems or parts)
    shift = moved(before, sld)
    record("The text stays where it was", isinstance(shift, float) and shift < 0.6, shift)
    order = [sld.Shapes(i).Name for i in range(1, sld.Shapes.Count + 1)]
    record("The first part keeps the box and its place in the stacking order", order[0] == back.Name and order[1] == name and order[-1] == front.Name, order)
    second, last = sld.Shapes(3), sld.Shapes(5)
    record("Formats stay", (para(second, 1).Font.Color.RGB, para(second, 2).ParagraphFormat.Alignment, last.TextFrame.TextRange.Characters(6, 1).Font.Size,
                            last.TextFrame.TextRange.Characters(1, 1).Font.Size) == (RED, 3, 16, 12), "red, right, 16 and 12 pt expected")
    picked = ppt.ActiveWindow.Selection.ShapeRange.Count
    record("All parts are selected afterwards", picked == 4, picked)
    undo(ppt)
    record("One Undo brings the box back", sld.Shapes.Count == 3 and places(sld.Shapes(2)) == before, texts(sld))

    sld = new_slide(ppt, pres)
    same = text_box(sld, "intro\rstep a\rstep b long enough to need a second line in this box\rstep c", 40, 40, 220, 14)
    for i in (2, 3, 4):
        para(same, i).ParagraphFormat.Bullet.Type = 2
        para(same, i).ParagraphFormat.Bullet.Visible = -1
    same.TextFrame2.TextRange.ParagraphFormat.LeftIndent = 20
    same.TextFrame2.TextRange.ParagraphFormat.FirstLineIndent = -20
    same.TextFrame2.VerticalAnchor = 3
    before = places(same)
    same.Select()
    run("SplitTextBoxes")
    numbers = [sld.Shapes(i).TextFrame.TextRange.ParagraphFormat.Bullet.Number for i in range(2, sld.Shapes.Count + 1)]
    record("One size: a box for each paragraph, list numbers go on", sld.Shapes.Count == 4 and numbers == [1, 2, 3], (texts(sld), numbers))
    shift = moved(before, sld)
    record("  the text stays where it was", isinstance(shift, float) and shift < 0.6, shift)
    select(sld, *[sld.Shapes(i) for i in range(1, 5)])
    run("MergeTextBoxes", False)
    numbers = [para(sld.Shapes(1), i).ParagraphFormat.Bullet.Number for i in range(2, 5)] if sld.Shapes.Count == 1 else None
    record("Merged again: one box with the list 1, 2, 3", texts(sld) == ["intro\rstep a\rstep b long enough to need a second line in this box\rstep c"]
           and numbers == [1, 2, 3], (texts(sld), numbers))

    sld = new_slide(ppt, pres)
    again = text_box(sld, "a\rb\rx\ry", 40, 40, 220, 14)
    for i, first in enumerate((1, 1, 10, 10), 1):
        para(again, i).ParagraphFormat.Bullet.Type = 2
        para(again, i).ParagraphFormat.Bullet.Visible = -1
        para(again, i).ParagraphFormat.Bullet.StartValue = first
    para(again, 1).Font.Size = 24
    was = [para(again, i).ParagraphFormat.Bullet.Number for i in range(1, 5)]
    again.Select()
    run("SplitTextBoxes")
    numbers = [para(sld.Shapes(1), 1).ParagraphFormat.Bullet.Number] + [para(sld.Shapes(2), i).ParagraphFormat.Bullet.Number for i in (1, 2, 3)]
    record("A list that starts anew at 10 stays so", numbers == was == [1, 2, 10, 11], (was, numbers))

    sld = new_slide(ppt, pres)
    late = text_box(sld, "zero\r\rone\rtwo", 40, 40, 220, 14)
    for i in range(1, 5):
        para(late, i).ParagraphFormat.Bullet.Type = 2
        para(late, i).ParagraphFormat.Bullet.Visible = -1
    para(late, 1).Characters(1, 4).Text = " "
    was = [para(late, i).ParagraphFormat.Bullet.Number for i in (3, 4)]
    late.Select()
    run("SplitTextBoxes")
    numbers = [para(sld.Shapes(i), 1).ParagraphFormat.Bullet.Number for i in range(1, sld.Shapes.Count + 1)]
    record("Blank lines at the start: the numbers stay", numbers == was, (was, numbers))

    sld = new_slide(ppt, pres)
    levels = text_box(sld, "one\rsub a\rsub b\rtwo\rthree", 40, 40, 220, 14)
    for i in range(1, 6):
        para(levels, i).ParagraphFormat.Bullet.Type = 2
        para(levels, i).ParagraphFormat.Bullet.Visible = -1
    for i in (2, 3):
        para(levels, i).IndentLevel = 2
    para(levels, 1).Font.Size = 24
    was = [para(levels, i).ParagraphFormat.Bullet.Number for i in range(1, 6)]
    levels.Select()
    run("SplitTextBoxes")
    numbers = [para(sld.Shapes(2), i).ParagraphFormat.Bullet.Number for i in range(1, 5)]
    record("A list of two levels goes on at both", was == [1, 1, 2, 2, 3] and numbers == was[1:], (was, numbers))

    sld = new_slide(ppt, pres)
    filled_box = text_box(sld, "Head\rbody one\rbody two", 40, 40, 220, 14)
    para(filled_box, 1).Font.Size = 24
    filled_box.Fill.ForeColor.RGB = 0xE0F0FF
    filled_box.TextFrame2.AutoSize = 0
    filled_box.Height = 200
    shrunk = text_box(sld, "\r".join(["Head"] + ["line %d" % i for i in range(6)]), 320, 40, 220, 20)
    para(shrunk, 1).Font.Size = 32
    shrunk.TextFrame2.AutoSize = 0
    shrunk.Height = 100
    shrunk.TextFrame2.AutoSize = 2
    time.sleep(1.5)
    shown = [round(para(shrunk, i).Font.Size, 1) for i in (1, 2)]
    before = {**{"L" + k: v for k, v in places(filled_box).items()}, **{"R" + k: v for k, v in places(shrunk).items()}}
    names = filled_box.Name, shrunk.Name
    select(sld, filled_box, shrunk)
    run("SplitTextBoxes")
    time.sleep(1)
    now, sizes_now = {}, []
    for i in range(1, sld.Shapes.Count + 1):
        side = "L" if sld.Shapes(i).Left < 300 else "R"
        now.update({side + k: v for k, v in places(sld.Shapes(i)).items()})
        if side == "R":
            sizes_now.append(round(para(sld.Shapes(i), 1).Font.Size, 1))
    gaps = [(k, before[k], now.get(k)) for k in before if k not in now or abs(before[k][1] - now[k][1]) > 0.6 or abs(before[k][0] - now[k][0]) > 0.6]
    record("Two boxes at once, a filled one of fixed height and a shrunk one: no text moves", sld.Shapes.Count == 4 and not gaps, gaps or names)
    record("Shrunk text keeps the sizes shown", shown[0] < 32 and sizes_now == shown, (shown, sizes_now))
    left = [sld.Shapes(i) for i in range(1, 5) if sld.Shapes(i).Left < 300]
    record("A filled part does not cover the line above it", left[1].Top >= left[0].TextFrame.TextRange.BoundTop + left[0].TextFrame.TextRange.BoundHeight - 1,
           [(s.Top, s.Height) for s in left])

    sld = new_slide(ppt, pres)
    moving = text_box(sld, "A\rb", 40, 40)
    para(moving, 1).Font.Size = 30
    sld.TimeLine.MainSequence.AddEffect(moving, 10)
    moving.Select()
    mark = len(dialogs.seen)
    run("SplitTextBoxes")
    record("An animated box: split, with a note to check the animation", sld.Shapes.Count == 2 and "animation" in " ".join(dialogs.texts_since(mark)),
           (sld.Shapes.Count, sld.TimeLine.MainSequence.Count, dialogs.texts_since(mark)))
    print("  [info] effects after the split:", sld.TimeLine.MainSequence.Count)

    sld = new_slide(ppt, pres)
    single, turned = text_box(sld, "a line\x0bafter Shift+Enter", 40, 40), text_box(sld, "x\ry", 40, 200)
    turned.Rotation = 30
    for shp, expected, name in ((single, "only one paragraph", "One paragraph"), (turned, "rotated", "A rotated box")):
        shp.Select()
        ok, said = refused(sld, run, dialogs, "SplitTextBoxes", (), expected)
        record(name + ": a message, nothing changed", ok, said)
    sld = pres.Slides.Add(pres.Slides.Count + 1, 2)
    ppt.ActiveWindow.View.GotoSlide(sld.SlideIndex)
    sld.Shapes(2).TextFrame.TextRange.Text = "x\ry"
    sld.Shapes(2).Select()
    ok, said = refused(sld, run, dialogs, "SplitTextBoxes", (), "Only plain text boxes")
    record("A placeholder: a message, nothing changed", ok, said)


def drag_over_rows(shp, count):
    """Selects the cells of the first rows by dragging the mouse over them."""
    window = shp.Application.ActiveWindow
    cell_text(shp, 1, 1).Characters(1, 0).Select()
    time.sleep(0.5)
    first, last = shp.Table.Cell(1, 1).Shape, shp.Table.Cell(count, shp.Table.Columns.Count).Shape
    start = (window.PointsToScreenPixelsX(first.Left + 20), window.PointsToScreenPixelsY(first.Top + first.Height / 2))
    end = (window.PointsToScreenPixelsX(last.Left + last.Width / 2), window.PointsToScreenPixelsY(last.Top + last.Height / 2))
    win32api.SetCursorPos(start)
    time.sleep(0.2)
    win32api.mouse_event(win32con.MOUSEEVENTF_LEFTDOWN, 0, 0)
    for step in range(1, 11):
        win32api.SetCursorPos(tuple(int(a + (b - a) * step / 10) for a, b in zip(start, end)))
        time.sleep(0.03)
    win32api.mouse_event(win32con.MOUSEEVENTF_LEFTUP, 0, 0)
    time.sleep(0.4)
    win32api.SetCursorPos((5, 5))
    print("  [info] cells selected:", [(r, c) for r in range(1, shp.Table.Rows.Count + 1) for c in range(1, shp.Table.Columns.Count + 1)
                                       if shp.Table.Cell(r, c).Selected], "type", window.Selection.Type)


if __name__ == "__main__":
    main()
