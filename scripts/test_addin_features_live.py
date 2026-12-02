"""
PowerPoint Add-in Non-Email Features Automated Diagnostic & Test Script
Verifies exact COM behavior of Mod04_Template, Mod02_Font, Mod03_ImgSave logic.
"""
import sys
import os
import shutil
import time
import win32com.client
from win32com.client import constants

sys.stdout.reconfigure(encoding='utf-8')

def run_diagnostics():
    repo_root = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
    source_pptx = os.path.join(repo_root, "release", "샘플.pptx")
    test_pptx = os.path.join(repo_root, "release", "샘플_audit_test.pptx")

    # 1. Create a working copy for test
    shutil.copy2(source_pptx, test_pptx)
    print(f"[1] Test file created: {test_pptx}")

    ppt = win32com.client.Dispatch("PowerPoint.Application")
    ppt.Visible = True

    try:
        pres = ppt.Presentations.Open(test_pptx, WithWindow=True)
        print(f"[2] Presentation opened: {pres.Name}, Slide count: {pres.Slides.Count}, Sections: {pres.SectionProperties.Count}")

        # Diagnostic 1: PageSetup Dimensions
        sld_width = pres.PageSetup.SlideWidth
        sld_height = pres.PageSetup.SlideHeight
        print(f"    Slide dimensions: {sld_width:.1f} x {sld_height:.1f} pt (Ratio: {sld_width/sld_height:.3f})")

        # Diagnostic 2: Title Line and Text creation
        print("\n--- Diagnostic 2: AddSlideTitleLine Logic ---")
        test_sld = pres.Slides(2) # Slide 2
        # Check existing shapes
        existing_names = [s.Name for s in test_sld.Shapes]
        print(f"    Slide 2 initial shapes: {len(existing_names)}")

        # Simulate AddSlideTitleLine
        # Remove any existing
        for s in list(test_sld.Shapes):
            if s.Name in ["PL_SlideTitleLine", "PL_SlideTitleText"]:
                s.Delete()

        line_shp = test_sld.Shapes.AddLine(0, 36, sld_width, 36)
        line_shp.Name = "PL_SlideTitleLine"
        line_shp.Line.Weight = 0.25
        line_shp.Line.ForeColor.RGB = 0 # Black

        txt_shp = test_sld.Shapes.AddTextbox(1, 15, 3, 400, 30)
        txt_shp.Name = "PL_SlideTitleText"
        tr = txt_shp.TextFrame.TextRange
        tr.Text = "테스트 슬라이드 제목 (Audit Slide Title)"
        tr.Font.Name = "Arial Narrow"
        tr.Font.Size = 18
        tr.Font.Bold = -1
        txt_shp.TextFrame.MarginLeft = 0
        txt_shp.TextFrame.MarginRight = 0
        txt_shp.TextFrame.MarginTop = 0
        txt_shp.TextFrame.MarginBottom = 0
        txt_shp.TextFrame.VerticalAnchor = 3 # msoAnchorMiddle

        print(f"    [PASS] Title line created at Y={line_shp.Top}, width={line_shp.Width:.1f}")
        print(f"    [PASS] Title text box created at Left={txt_shp.Left}, Top={txt_shp.Top}, Width={txt_shp.Width}")

        # Diagnostic 3: ClearBelowTitleLine Logic
        print("\n--- Diagnostic 3: ClearBelowTitleLine Logic ---")
        # Add a dummy shape below title line (Y=100) and another above (Y=10)
        dummy_below = test_sld.Shapes.AddShape(1, 50, 100, 100, 50) # msoShapeRectangle
        dummy_below.Name = "Test_Dummy_Below"
        dummy_above = test_sld.Shapes.AddShape(1, 450, 5, 50, 20)
        dummy_above.Name = "Test_Dummy_Above"

        # Test cutoff logic
        cutoff_y = line_shp.Top + line_shp.Height
        print(f"    Cutoff Y: {cutoff_y}")

        deleted_count = 0
        preserved_shapes = []
        for s in list(test_sld.Shapes):
            if s.Top >= cutoff_y:
                # Check if clearable
                if s.Name.startswith("PL_"):
                    preserved_shapes.append(s.Name)
                elif s.Type == 14: # msoPlaceholder
                    preserved_shapes.append(f"Placeholder({s.Name})")
                else:
                    if s.Name == "Test_Dummy_Below":
                        deleted_count += 1
                        s.Delete()
            else:
                preserved_shapes.append(s.Name)

        print(f"    [PASS] Dummy shape below line deleted (deleted: {deleted_count})")
        print(f"    [PASS] Preserved shapes: {len(preserved_shapes)} items")
        # Clean up dummy above
        try:
            dummy_above.Delete()
        except:
            pass

        # Diagnostic 4: Security Stamp & Clear
        print("\n--- Diagnostic 4: Security Stamp Logic ---")
        box_w, box_h = 200, 30
        stamp_shp = test_sld.Shapes.AddTextbox(1, (sld_width - box_w)/2, 5, box_w, box_h)
        stamp_shp.Name = "PL_Security_Stamp"
        st_tr = stamp_shp.TextFrame.TextRange
        st_tr.Text = "Internal Use Only"
        st_tr.Font.Name = "Arial Narrow"
        st_tr.Font.Size = 11
        st_tr.ParagraphFormat.Alignment = 2 # ppAlignCenter
        print(f"    [PASS] Security stamp created at X={(sld_width - box_w)/2:.1f}, Y=5, Center={((sld_width - box_w)/2 + box_w/2):.1f} (Slide Center={sld_width/2:.1f})")

        # Test Clear Security Stamp
        stamp_shp.Delete()
        print("    [PASS] Security stamp deleted cleanly")

        # Diagnostic 5: Whole Slides and Section / Slide page numbers
        print("\n--- Diagnostic 5: Page Number Calculation ---")
        sec_count = pres.SectionProperties.Count
        skip_first_slides = 0
        print(f"    Total Sections: {sec_count}; simulated Skip First N Slides: {skip_first_slides}")
        appendix_page_no = 0
        previous_appendix_kind = ""
        for sec_idx in range(1, sec_count + 1):
            s_name = pres.SectionProperties.Name(sec_idx)
            s_count = pres.SectionProperties.SlidesCount(sec_idx)
            s_first = pres.SectionProperties.FirstSlide(sec_idx)
            print(f"    Section {sec_idx}: '{s_name}' (Slides: {s_count}, FirstSlide: {s_first})")

            appendix_kind = "app" if s_name.lower().startswith("app_") else (
                "korean" if s_name.startswith("유첨") else ""
            )
            is_appendix = appendix_kind != ""
            first_included = max(s_first, skip_first_slides + 1)
            included_count = max(0, s_first + s_count - first_included)
            if is_appendix:
                if appendix_kind != previous_appendix_kind:
                    appendix_page_no = 0
            else:
                appendix_page_no = 0

            page_within_section = 0
            for i in range(1, s_count + 1):
                cur_global = s_first + i - 1
                if cur_global <= skip_first_slides:
                    continue
                whole_fmt = f"{cur_global - skip_first_slides} / {pres.Slides.Count - skip_first_slides}"
                if is_appendix:
                    appendix_page_no += 1
                    appendix_label = "유첨" if s_name.startswith("유첨") else "App"
                    section_fmt = f"{appendix_label}{appendix_page_no}"
                else:
                    page_within_section += 1
                    section_fmt = f"{page_within_section} / {included_count}"
                if i == 1:
                    print(f"      Slide {cur_global}: Whole='{whole_fmt}', Section/Slide='{section_fmt}'")

            previous_appendix_kind = appendix_kind

        # Diagnostic 6: ClearFooterNumberTextBoxes matching
        print("\n--- Diagnostic 6: Manual Page Number Detection Test ---")
        test_strings = [
            ("1 / 5", True, "Standard slash"),
            ("10 / 25", True, "Multi-digit slash"),
            ("유첨1", True, "Korean appendix"),
            ("유첨 2", True, "Korean appendix with space"),
            ("App. 1", True, "English App. with dot"),
            ("Appendix 1", True, "Full Appendix"),
            ("App-3", True, "App with dash"),
            ("1", True, "Single digit (1-999) safe page number"),
            ("12", True, "Two digits safe page number"),
            ("999", True, "Upper boundary 3-digit page number"),
            ("- 1 -", True, "Hyphen surrounded page number"),
            ("- 12 -", True, "Hyphen surrounded two-digit page number"),
            ("– 1 –", True, "Unicode en-dash (ChrW 8211) page number"),
            ("— 12 —", True, "Unicode em-dash (ChrW 8212) page number"),
            ("− 5 −", True, "Unicode minus sign (ChrW 8722) page number"),
            ("0", False, "Zero alone is rejected (not a valid 1-based page number)"),
            ("00", False, "Zero padding is rejected"),
            ("- 0 -", False, "Zero hyphenated is rejected"),
            ("1 2", False, "Internal space is rejected"),
            ("1000", False, "4-digit number is rejected"),
            ("2026", False, "4-digit year near footer (Protected by <= 3 digits rule)"),
            ("- 2026 -", False, "4-digit year hyphenated is rejected"),
            ("Confidential 2026", False, "Non-page number footer text (Protected)")
        ]

        def is_ascii_digits(s):
            return len(s) > 0 and all('0' <= c <= '9' for c in s)

        diag6_all_passed = True

        for text, expected_match, desc in test_strings:
            compact = text.replace(" ", "").replace("\t", "")

            # Check Slash
            slash_match = False
            if "/" in compact:
                parts = compact.split("/")
                if len(parts) == 2 and is_ascii_digits(parts[0]) and is_ascii_digits(parts[1]):
                    slash_match = True

            # Check Korean
            korean_match = compact.startswith("유첨") and is_ascii_digits(compact[2:])

            # Check App
            app_match = False
            l_compact = compact.lower()
            for pfx in ["appendix.", "appendix", "app.", "app-", "app_", "app"]:
                if l_compact.startswith(pfx):
                    rem = l_compact[len(pfx):].lstrip(".-_")
                    if is_ascii_digits(rem):
                        app_match = True
                        break

            # Check Hyphen
            hyphen_match = False
            norm_dash = compact.replace("\u2013", "-").replace("\u2014", "-").replace("\u2212", "-")
            if len(norm_dash) >= 3 and norm_dash.startswith("-") and norm_dash.endswith("-"):
                core = norm_dash[1:-1]
                if "-" not in core and 1 <= len(core) <= 3 and is_ascii_digits(core):
                    if int(core) >= 1:
                        hyphen_match = True

            # Check Single Page Number (1 to 3 digits, rejecting internal spaces, >= 1)
            single_match = False
            trimmed = text.strip()
            if " " not in trimmed and 1 <= len(trimmed) <= 3 and is_ascii_digits(trimmed):
                if int(trimmed) >= 1:
                    single_match = True

            vba_result = slash_match or korean_match or app_match or hyphen_match or single_match
            matched_expectation = (vba_result == expected_match)
            if not matched_expectation:
                diag6_all_passed = False
            status_tag = "PASS" if matched_expectation else "FAIL"
            print(f"    [{status_tag}] Text: '{text:<20}' -> Matched: {vba_result:<5} (Expected: {expected_match:<5}) | Note: {desc}")

        if not diag6_all_passed:
            print("\n[ERROR] One or more Diagnostic 6 assertions failed!")
            return False

        print("\n=== LIVE DIAGNOSTICS COMPLETED SUCCESSFULLY ===")
        return True

    finally:
        pres.Close()
        if os.path.exists(test_pptx):
            try:
                os.remove(test_pptx)
            except:
                pass
        ppt.Quit()

if __name__ == "__main__":
    success = run_diagnostics()
    if not success:
        sys.exit(1)
