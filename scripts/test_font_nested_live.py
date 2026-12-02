"""
Live COM verification script for Mod02_Font nested group and shape traversal logic.
"""
import sys
import os
import win32com.client

sys.stdout.reconfigure(encoding='utf-8')

def test_font_traversal():
    ppt = win32com.client.Dispatch("PowerPoint.Application")
    ppt.Visible = True

    pres = ppt.Presentations.Add(WithWindow=True)
    try:
        sld = pres.Slides.Add(1, 12) # ppLayoutBlank = 12

        # 1. Standard text box
        tb = sld.Shapes.AddTextbox(1, 50, 50, 200, 50)
        tb.TextFrame.TextRange.Text = "Standard Text Box (한글 테스트)"

        # 2. Table
        tbl_shp = sld.Shapes.AddTable(2, 2, 50, 150, 200, 80)
        tbl_shp.Table.Cell(1, 1).Shape.TextFrame.TextRange.Text = "Cell 1,1 (표 내용)"
        tbl_shp.Table.Cell(1, 2).Shape.TextFrame.TextRange.Text = "Cell 1,2 English"

        # 3. Nested Group: Inner group + outer shape
        inner1 = sld.Shapes.AddTextbox(1, 300, 50, 150, 40)
        inner1.TextFrame.TextRange.Text = "Inner 1 (그룹 내부 1)"
        inner2 = sld.Shapes.AddTextbox(1, 300, 100, 150, 40)
        inner2.TextFrame.TextRange.Text = "Inner 2 (그룹 내부 2)"
        
        # Group inner1 and inner2
        inner_range = sld.Shapes.Range([inner1.Name, inner2.Name])
        inner_group = inner_range.Group()

        outer_box = sld.Shapes.AddTextbox(1, 300, 160, 150, 40)
        outer_box.TextFrame.TextRange.Text = "Outer Box (중첩 외부)"

        # Nested Group: group inner_group and outer_box
        outer_range = sld.Shapes.Range([inner_group.Name, outer_box.Name])
        outer_group = outer_range.Group()

        print(f"[PASS] Nested group created: {outer_group.Name}, Type: {outer_group.Type}")

        # Simulate VBA ApplyFontToShape logic recursively in Python to verify COM compatibility
        korean_font = "Malgun Gothic"
        english_font = "Arial"

        def apply_font_to_shape(shp, depth=0):
            if depth > 30:
                return
            # 1. HasTextFrame
            try:
                if shp.HasTextFrame:
                    if shp.TextFrame.HasText:
                        tr = shp.TextFrame.TextRange
                        tr.Font.Name = korean_font
                        tr.Font.NameFarEast = korean_font
                        tr.Font.NameAscii = english_font
                        tr.Font.NameOther = english_font
            except Exception as e:
                print(f"    TextFrame error: {e}")

            # 2. HasTable
            try:
                if shp.HasTable:
                    tbl = shp.Table
                    for r in range(1, tbl.Rows.Count + 1):
                        for c in range(1, tbl.Columns.Count + 1):
                            cell_shp = tbl.Cell(r, c).Shape
                            if cell_shp.HasTextFrame:
                                if cell_shp.TextFrame.HasText:
                                    tr = cell_shp.TextFrame.TextRange
                                    tr.Font.Name = korean_font
                                    tr.Font.NameFarEast = korean_font
                                    tr.Font.NameAscii = english_font
                                    tr.Font.NameOther = english_font
            except Exception as e:
                print(f"    Table error: {e}")

            # 3. HasSmartArt
            try:
                if shp.HasSmartArt:
                    for node in shp.SmartArt.AllNodes:
                        if node.TextFrame2 and node.TextFrame2.HasText:
                            tr2 = node.TextFrame2.TextRange
                            tr2.Font.Name = korean_font
                            tr2.Font.NameFarEast = korean_font
                            tr2.Font.NameAscii = english_font
                            tr2.Font.NameOther = english_font
            except Exception as e:
                print(f"    SmartArt error: {e}")

            # 4. Group
            try:
                # msoGroup = 6
                if shp.Type == 6:
                    for sub_shp in shp.GroupItems:
                        apply_font_to_shape(sub_shp, depth + 1)
            except Exception as e:
                print(f"    Group error: {e}")

        # Apply to all shapes on slide
        for s in sld.Shapes:
            apply_font_to_shape(s)

        # Verification
        # Check standard textbox
        assert tb.TextFrame.TextRange.Font.NameFarEast == korean_font, f"Expected FarEast {korean_font}, got {tb.TextFrame.TextRange.Font.NameFarEast}"
        assert tb.TextFrame.TextRange.Font.NameAscii == english_font, f"Expected Ascii {english_font}, got {tb.TextFrame.TextRange.Font.NameAscii}"
        print(f"[PASS] Standard textbox font verified: FarEast={tb.TextFrame.TextRange.Font.NameFarEast}, Ascii={tb.TextFrame.TextRange.Font.NameAscii}")

        # Check table
        assert tbl_shp.Table.Cell(1, 1).Shape.TextFrame.TextRange.Font.NameFarEast == korean_font
        assert tbl_shp.Table.Cell(1, 1).Shape.TextFrame.TextRange.Font.NameAscii == english_font
        print(f"[PASS] Table cell font verified: FarEast={korean_font}, Ascii={english_font}")

        # Check group textboxes
        g1 = sld.Shapes(outer_group.Name)
        assert g1.GroupItems.Count >= 2, "Group should have at least 2 items"
        for idx in range(1, g1.GroupItems.Count + 1):
            sub = g1.GroupItems(idx)
            if sub.HasTextFrame and sub.TextFrame.HasText:
                assert sub.TextFrame.TextRange.Font.NameFarEast == korean_font
                assert sub.TextFrame.TextRange.Font.NameAscii == english_font
                print(f"[PASS] Group item '{sub.Name}' font verified: FarEast={korean_font}, Ascii={english_font}")

        print("\n=== LIVE FONT TRAVERSAL TEST PASSED SUCCESSFULLY ===")

    finally:
        pres.Close()

if __name__ == "__main__":
    test_font_traversal()
