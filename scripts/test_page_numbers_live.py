"""Live PowerPoint integration test for installed or signing-source PL Tools page-number modes."""

import argparse
import re
import sys
from pathlib import Path

import win32com.client


sys.stdout.reconfigure(encoding="utf-8")
sys.stderr.reconfigure(encoding="utf-8")


PAGE_SHAPE_PREFIX = "PL_Section_PageNum"


def _addin_version_key(name):
    match = re.search(r"v(\d+)_(\d+)_(\d+)", name)
    if match:
        return tuple(map(int, match.groups()))
    return (0, 0, 0)


def page_values(presentation):
    values = {}
    counts = {}
    for slide_index in range(1, presentation.Slides.Count + 1):
        slide = presentation.Slides(slide_index)
        matches = []
        for shape_index in range(1, slide.Shapes.Count + 1):
            shape = slide.Shapes(shape_index)
            if shape.Name.lower().startswith(PAGE_SHAPE_PREFIX.lower()):
                matches.append(shape.TextFrame.TextRange.Text.strip())
        counts[slide_index] = len(matches)
        if matches:
            values[slide_index] = matches[0]
    return values, counts


def assert_page_values(presentation, expected):
    actual, counts = page_values(presentation)
    if actual != expected:
        raise AssertionError(f"Page text mismatch. Expected {expected}, actual {actual}")
    expected_counts = {
        slide_index: 1 if slide_index in expected else 0
        for slide_index in range(1, presentation.Slides.Count + 1)
    }
    if counts != expected_counts:
        raise AssertionError(f"Page shape count mismatch. Expected {expected_counts}, actual {counts}")


def main(source_pptm=None):
    powerpoint = win32com.client.DispatchEx("PowerPoint.Application")
    powerpoint.Visible = True
    presentation = None
    macro_source = None
    original_skip = 0

    try:
        if source_pptm:
            source_path = Path(source_pptm).resolve()
            macro_source = powerpoint.Presentations.Open(
                str(source_path), ReadOnly=True, Untitled=False, WithWindow=False
            )
            macro_prefix = f"{source_path.name}!"
        else:
            matching_addins = [
                addin for addin in powerpoint.AddIns
                if "PLToolsPPTAddin" in addin.Name and addin.Loaded  # installed as App03_PLToolsPPTAddin_v...
            ]
            if not matching_addins:
                raise AssertionError("No loaded PLToolsPPTAddin was found in PowerPoint.AddIns.")
            best_addin = max(matching_addins, key=lambda a: _addin_version_key(a.Name))
            macro_prefix = f"{best_addin.Name}.ppam!"

        original_skip = powerpoint.Run(
            macro_prefix + "Settings_GetSkipFirstSlides"
        )

        presentation = powerpoint.Presentations.Add()
        for slide_index in range(1, 18):
            presentation.Slides.Add(slide_index, 12)  # ppLayoutBlank

        sections = [
            (1, "Front Matter"),
            (2, "01_Basic"),
            (6, "01_FormatAndSecurity"),
            (10, "App_CreditC"),
            (12, "02_Accounting"),
            (14, "App_Accounting"),
            (16, "App_SA"),
            (17, "유첨_Extra"),
        ]
        for slide_index, section_name in sections:
            presentation.SectionProperties.AddBeforeSlide(slide_index, section_name)

        powerpoint.Run(
            macro_prefix + "Settings_SaveSkipFirstSlides", 1
        )
        powerpoint.Run(
            macro_prefix + "ApplySectionPageNumbers", 1, False
        )
        expected_section = {
            2: "1 / 8",
            3: "2 / 8",
            4: "3 / 8",
            5: "4 / 8",
            6: "5 / 8",
            7: "6 / 8",
            8: "7 / 8",
            9: "8 / 8",
            10: "App1",
            11: "App2",
            12: "1 / 2",
            13: "2 / 2",
            14: "App1",
            15: "App2",
            16: "App3",
            17: "유첨1",
        }
        assert_page_values(presentation, expected_section)

        powerpoint.Run(
            macro_prefix + "Settings_SaveSkipFirstSlides", 2
        )
        powerpoint.Run(
            macro_prefix + "ApplySectionPageNumbers", 0, False
        )
        expected_whole = {
            slide_index: f"{slide_index - 2} / 15"
            for slide_index in range(3, 18)
        }
        assert_page_values(presentation, expected_whole)

        print("PASS: signing source loaded" if source_pptm else "PASS: installed add-in is loaded")
        print("PASS: consecutive normal sections with the same 01_ key use 1 / 8 through 8 / 8")
        print("PASS: adjacent App_ sections continue; adjacent 유첨 sections use a separate counter")
        print("PASS: Whole Slides replaces old numbers and creates 1 / 15 through 15 / 15")
    finally:
        try:
            powerpoint.Run(
                macro_prefix + "Settings_SaveSkipFirstSlides", original_skip
            )
        except Exception:
            pass
        if presentation is not None:
            presentation.Saved = True
            presentation.Close()
        if macro_source is not None:
            macro_source.Close()
        powerpoint.Quit()


if __name__ == "__main__":
    parser = argparse.ArgumentParser()
    parser.add_argument(
        "--source-pptm",
        help="Run macros directly from a signing-source PPTM instead of an installed PPAM.",
    )
    args = parser.parse_args()
    try:
        main(args.source_pptm)
    except Exception as exc:
        print(f"FAIL: {exc}", file=sys.stderr)
        raise
