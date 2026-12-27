# 📊 PPT Reporting Workflow Add-in: Standardized Slide Formatting & Fast Review Sharing

*Read this in other languages: [English](README.md), [한국어](README.ko.md), [Polski](README.pl.md)*

**[📘 One-page guide](#one-page-guide)** · **[🎬 62-second demo](#see-it-in-action)** · **[⬇️ Download the manual (PPT)](https://raw.githubusercontent.com/KwangBeomPark/03_vba_PPT_Addin/main/docs/manual/PLTools_Manual.en.pptx)**

> **Reduce Slide Cleanup Effort · One-Click Font & Layout Normalization · One-Click Slide Email Sharing**

**PPT Reporting Workflow Add-in** is a practical PowerPoint VBA/RibbonX tool developed to reduce repetitive formatting effort when preparing and consolidating management reports.

Consolidating slides from multiple team members often requires tedious manual adjustments—fixing mismatched fonts, standardizing margins, applying security labels, and renumbering pages. This add-in provides one-click ribbon actions to normalize presentation styling quickly and allows authors to email selected slides or decks directly to reviewers without leaving PowerPoint.

<p align="center">
  <img src="assets/ppt_addin_infographic.svg" width="950" alt="PPT Reporting Workflow Add-in Technical Architecture">
</p>

## One-Page Guide

<p align="center">
  <a href="https://raw.githubusercontent.com/KwangBeomPark/03_vba_PPT_Addin/main/docs/manual/PLTools_Manual.en.pptx"><img src="docs/manual/PLTools_Manual.en.png" width="926" alt="PL Tools one-page guide: Adjust to align boxes, Table Lines for tables, Apply Font for fonts, Alt P L B for numbered badges, three first-time steps, and what to do when you are stuck"></a>
</p>

*Click the picture to download the two-slide PowerPoint manual with the demo (about 3.7 MB). The recording plays in the slide show (F5). Other languages:* [한국어](https://raw.githubusercontent.com/KwangBeomPark/03_vba_PPT_Addin/main/docs/manual/PLTools_Manual.ko.pptx) · [Polski](https://raw.githubusercontent.com/KwangBeomPark/03_vba_PPT_Addin/main/docs/manual/PLTools_Manual.pl.pptx)

## See It in Action

<p align="center">
  <img src="assets/pltools-demo.en.gif" width="926" alt="PL Tools demo with subtitles: aligning boxes, cleaning up a table, using the same fonts, and numbering the steps of a manual">
</p>

*62 seconds, recorded in PowerPoint with sample data. The fonts are the ones set in `Apply Font`; the demo uses the defaults.*

## Workflow by Use Case

| Use case | PL Tools tab feature | Result |
| --- | --- | --- |
| Quick working-team review | `Send to me` | Send the selected slides to yourself; only the slide range is needed |
| Distribute the same deck for different purposes | `Send via Notes` | Reuse recipients, subject, body, attachment, and image settings stored in slide notes |
| Finish a management report | `Apply Font` + `Add Title` | Apply report fonts, title lines, slide stamps, and section-based page numbers |
| Instant slide share in chat/email | `Copy Slide` | Copy the current slide to the clipboard as a picture at the Slide Width in `Settings` (default 1000 px) |
| Write a step-by-step manual | `Add Badge` + `Notes Box` + `Renumber Badges` | Number the steps on a screenshot, describe them beside it, and close gaps after deleting one |
| Tidy a report table | `Table Lines` | One click leaves lines only above and below the header and at the bottom |
| Rearrange text boxes | `Merge Text` / `Split Text` | Join several text boxes into one, or cut one where the text size changes |
| Reuse slides as images | `Export Images` | Save visible slides as PNG files |

The meaning of `Slide 1 Notes`, `Slide 2 Notes`, and `Slide 3 Notes` is user-defined. For example, Slide 1 can be the working-team review preset, Slide 2 the final full-distribution preset, and Slide 3 an executive-reporting preset. The slide numbers are not hard-coded to those meanings.

## Feature Guide

All buttons of the PL Tools tab at a glance:

![All buttons of the PL Tools tab, group by group](assets/manual.en.png)

### 1. Email Sharing

- **`Send to me`**: Enter `All`, `1-5`, `1~5`, or `1,3,5` in `Slides` and click. The message goes to your own email address with the subject `[PL Tools] <presentation title>`; nothing else is asked.
- **`Settings`**: Keep the ribbon compact by grouping image outline, original PPT attachment, PNG/JPG quality, and slide width in one menu.
- **Size limit**: The add-in adds up the slide images and the attachment before sending, asks first above 10 MB, and does not send at 20 MB or more.
- **`Attach PPT file`** (in `Settings`): Checks that the original PowerPoint file is saved before attaching it.

### 2. Slide Notes as Email Presets

`Send via Notes` reads a `[PL_TOOLS_EMAIL]` block from the notes of Slide 1, 2, or 3. The ribbon button labels dynamically update based on whether notes configuration is set and the `[Mail]` tag profile name (e.g., `1. SetUpNote` when unconfigured, `1. [To Manager]` when configured, `1. Send` when configured without a mail name).

The configuration uses robust tags (`[MAIL]`, `[TO]`, `[CC]`, `[SUBJECT]`, `[SLIDES]`, `[OUTLINE]`, `[ATTACH_PPT]`, `[WIDTH]`, `[BODY]`) to prevent line-break errors when pasting multiple recipient emails, while preserving backward compatibility with legacy `Key = Value` lines.

On the first run, a default tag block is added when none exists and the ribbon button label is immediately updated. After the user reviews or edits it, the next run shows the parsed settings for confirmation.

Every setting may appear only once. Unknown tags, malformed values, and a missing `[SLIDES]` block stop the send with an actionable message; this prevents a typo from silently falling back to all slides. `[WIDTH]` must be a whole number from 320 to 4096.

The menu is rebuilt every time it is opened, so the three labels always describe the presentation currently in front of you, even after editing the notes by hand or switching decks.

Image quality is deliberately **not** part of the notes block: `Send via Notes` always exports high-quality PNG. The ribbon's `High quality (PNG)` toggle applies to `Send to me` and `Copy Slide` only.

```text
[PL_TOOLS_EMAIL]
[Mail]To Manager[/Mail]
[TO]
user1@company.com
user2@company.com
[/TO]
[CC]
manager@company.com
[/CC]
[SUBJECT]
Weekly Status Report
[/SUBJECT]
[SLIDES] 1-5 [/SLIDES]
[OUTLINE] False [/OUTLINE]
[ATTACH_PPT] False [/ATTACH_PPT]
[WIDTH] 1000 [/WIDTH]
[BODY]
Hello,
Please find the attached slides.
Thanks.
[/BODY]
[/PL_TOOLS_EMAIL]
```

SMTP server, SMTP port, and sender domain remain environment settings in the PowerPoint Developer tab rather than part of the notes block.

### 3. Report Authoring Helpers

- **`Adjust` (Group)**: Small steps for lining things up.
  - Align left, center, right, top, middle, bottom, and distribute horizontally or vertically: PowerPoint's own commands, so they follow its `Align to Slide` / `Align Selected Objects` setting.
  - **`Line -` / `Line +`**: Moves the lines inside the selection 0.1 line closer together or further apart per click (1 pt where the spacing is set in points).
  - **`Merge Text`**: With two or more text boxes selected, joins them into the top one, from top to bottom and, side by side, from left to right. Every text keeps its own font, size, color, and bullets. `Use Format of Top Box` under the `⌄` arrow gives all the text the format of the top box instead. A message says when a box that goes away had an animation or a click action.
  - **`Split Text`**: Cuts a text box where the text size changes: a 24 pt heading above three 12 pt lines becomes two boxes, the heading and the lines. When all text has one size, every paragraph gets its own box. A line with mixed sizes counts by its largest character. The text stays where it was, and automatic numbers go on. Lines made with `Shift+Enter` belong to one paragraph and stay together.
  - `Merge Text` and `Split Text` work on plain text boxes only. With a table, a placeholder such as the slide title, another shape, a box inside a group, or a PL Tools box (badge, notes box, title, ...) in the selection, a message says so and nothing changes. A text box that is rotated, has vertical text, or has columns is not split.
- **`Table` (Group)**: Report tables in one click.
  - **`Table Lines`**: Gives the selected table a line above and below its header and one at the bottom, and makes the header bold. All other lines and cell fills are removed; fonts, italics, text colors (a red `-5%`), sizes, alignment, and column widths stay. White header text that would vanish with its fill gets a readable color. The header is the first row; for a header of two rows, select the cells of both rows first (a header cell merged downward is noticed by itself). Just the cursor in the table is enough, and several tables can be selected.
  - **`Table Settings`**: Line color (Gray `#808080` by default, Dark Gray, Black, Navy, `More Colors...`), line weight (0.5/0.75/1/1.5/2.25 pt or custom from 0.25 to 6 pt, default 1 pt), and the `Highlight` color below. The choices are remembered; press `Table Lines` again to give them to a table that already has lines.
  - **`Highlight Minus`**: Finds minus (`-1.1%p`), delta/triangle (`Δ`, `△`, `▲`, `▼`), and downward arrow (`↓`) number words inside selected text boxes, shapes, and tables, and changes their font color to the `Highlight Color` chosen in `Table Settings` (default Red `#DC3232`). When the word glued to the hyphen starts with a digit (`2024-05-01`, `010-1234-5678`, `1-5`, `3%-5%`, or spaced `3% - 5%`), the hyphen is a separator and is left unchanged. When it starts with a letter, only a value with a unit or arrow counts as negative (`YoY-5%` and `FY24-5%` change, `A-1` stays). After a space, bracket, Korean letter, or at the start of the text (`Sales -5%`, `(-3.2%p)`) it is a negative number. The Unicode minus sign `−` is always negative. A blinking cursor inside a table cell applies it to the whole table; with several cells selected, only those change.
  - **`Highlight Up`**: Finds upward arrow (`↑`) number words inside selected text boxes, shapes, and tables, and changes their font color to the `Highlight Color`. (Excludes standard `+` plus)
  - **`Highlight Color`**: Submenu with Red `#DC3232`, Dark Red `#C00000`, Bright Red `#FF0000`, and `More Colors...` (Windows color dialog). The menu label shows the current color. Numbers colored earlier keep their color.
- **Results and cancellation**: The ribbon shows no result text, so it does not grow wider. A successful command finishes quietly; cancellation, failures, and a `Highlight` run with no matching numbers show a message box. Pressing `ESC` safely cancels long-running batch operations.
- **One undo per command**: Font, number-color, and template commands are each recorded as a single undo step, so one `Ctrl+Z` reverts the whole command while keeping the edit made just before it.
- **`Apply Font`**: One click applies the configured fonts to the slide you are viewing. The `⌄` arrow has the rest. (Supports ESC cancellation defense for batch runs)
  - **`Current Slide Only`** (the button itself): Applies font settings only to the slide currently being viewed or selected in Slide Sorter view.
  - **`All Slides`**: Applies configured Korean and English fonts to text, tables, multi-level nested groups, and SmartArt diagram nodes across all slides.
  - **`Font Settings`**: `Asian Font` (Korean, Chinese, Japanese characters) and `English Font` (Latin letters including accented ones such as Polish, and numbers) submenus list the current font, the fonts used in the open presentation, and a few common ones, plus `Other Font...`. `Use Fonts of Selected Text` takes both fonts from text you formatted with PowerPoint's own Font box, so no font name is typed. Defaults: `Malgun Gothic` / `Arial Narrow`.
  - **`Slide Masters & Layouts`**: Applies configured fonts to all slide masters and custom layouts so newly added slides automatically preserve formatting standards.
- **`Add Title`**: One click adds the title and divider; the `⌄` arrow has clearing, stamps, and settings.
  - **`Add Title`** (the button itself): Adds or refreshes the title area and divider on the selected slide(s) using the `Divider Position` (36/45/54/72 pt or custom, default 36 pt) and `Divider Weight` (0.25/0.5/0.75/1/1.5 pt or custom, default 0.25 pt) menus below it, the title size from the `Title Size` menu right below it (14/16/18/20/24 pt or custom, default 18 pt), and the `Title Color` menu (Black, Dark Gray, Navy, Blue, or `More Colors...`; one color for the title text and the divider). Running it again on a slide that already has a title keeps the title text and updates its size, color, and position. (Supports ESC cancellation defense)
  - **`Clear Content Below Divider`**: Features smart scoping (targets selected slides if any, otherwise all slides). Works only on slides with a PL Tools divider (`PL_SlideTitleLine`) and backs up the presentation before clearing the content below it, including layout text boxes left there (title and subtitle placeholders, such as on a cover slide). The PL Tools title and divider, slide stamps, page numbers, and date/footer placeholders are kept. (Supports ESC cancellation defense)
  - *(Separator)*
  - **`Add Stamp`**: Adds the stamp text (`Stamp Settings`, default `Internal Use Only`) at the top center of all slides using `Arial Narrow`, in the stamp color (default gray `#808080`). Cleans up any existing stamps on slides as well as inside slide masters and layouts before recreating. (Supports ESC cancellation defense)
  - **`Clear Stamp`**: Removes all slide stamps from all slides, slide masters, and custom layouts.
  - **`Title Settings`**: `Title Size`, `Title Color`, `Divider Position`, and `Divider Weight` submenus for `Add Title`.
  - **`Stamp Settings`**: `Stamp Text` (opens a box to edit it; empty goes back to the default) and `Stamp Color` (Gray, Black, Red, Navy, or `More Colors...`).
  - Order in the menu: `Add Title`, `Clear Content Below Divider`, `Title Settings`, then `Add Stamp`, `Clear Stamp`, `Stamp Settings`.
- **`Page Numbers`**: One click numbers all slides (`Page No. : Whole Slides`); the `⌄` arrow has the rest.
  - **`Page No. : Whole Slides`** (the button itself): Ignores sections and numbers all included slides continuously using the `Format` chosen in this menu (`3 / 12`, `- 3 -`, `Page 3 of 12`, or `3`). (Supports ESC cancellation defense)
  - **`Page No. : Section / Slide`**: Displays normal slides using the same `Format` (e.g. `current page / logical section total`). Consecutive normal sections beginning with the same numeric key, such as `01_Basic` and `01_Format`, share one count. Consecutive `App_` sections share an appendix counter, as do consecutive `유첨` sections. The two prefixes use separate counters even when adjacent. (Supports ESC cancellation defense)
  - **`Page No. : Clear`**: Reviews and removes PL Tools page numbers and recognizable bottom-center manual page numbers (single numbers 1–999 and hyphenated patterns like `- 1 -` within the bottom 10% bounding zone). (Supports ESC cancellation defense)
  - *(Separator)*
  - **`Skip First N Slides: N` (Menu)**: Omits page numbers only from the first N slides. Choose 0–5 directly or enter another value through `Custom...`.
- **`Manual` (Group)**: Tools for step-by-step manuals (system how-tos and work procedures). The result stays an ordinary PowerPoint slide that the team can edit.
  - **`Add Badge`**: Adds the next badge (1, 2, 3, ... by default) and selects it: with a badge selected it uses that badge + 1 (edit a badge to 10 and the next is 11), otherwise the last badge made + 1, continuing across slides. Put `Add Badge` on the Quick Access Toolbar (right-click > Add to Quick Access Toolbar), hover the mouse where the badge belongs and press `Alt` + its number: the badge appears at the mouse pointer. PowerPoint remembers such a button by the add-in's file name, which holds the version, so add it again after each update. From the ribbon it appears next to the previous badge, ready to drag.
  - **`Add Badge` between two badges**: With badge 2 selected and a 3 already on the slide, the new badge is 3 and the old 3, 4, ... become 4, 5, ... up to the first gap, with their notes box rows. Later slides are not changed; use `Renumber Badges` there.
  - **`Renumber Badges`**: Closes the gaps on the slide you are viewing: 1, 3, 4 become 1, 2, 3. The order is that of the current numbers, not of the places on the slide. Badges with the same number keep sharing one; numbers, A B C, and a b c are counted separately. Notes box rows follow their badges. The row of a deleted badge is removed when it is empty; when it has text you are asked once: `Yes` deletes it, `No` keeps it at the bottom marked `?`, `Cancel` changes nothing. When the numbers go on from an earlier slide (9 there, 10 here), they keep going on; when that is not clear, you are asked. Numbers inside descriptions ("after step 2") are not changed.
  - **`Notes Box`**: On the slide you are viewing (or each selected slide in the thumbnail pane), draws a box in the right 30% of the slide, under the PL Tools divider when there is one: 0.5 pt black outline, no fill. Inside it goes one row per badge number on the slide (a number used twice gets one row), in badge order: a copy of the badge and a text box for its description (11 pt, the `Apply Font` fonts, every text box the same width). The parts are not grouped, so each description can be clicked and typed into directly; when it is run on one slide, all the box's parts are selected right after, so one drag moves the whole box, and running `Notes Box` again brings the rows back to the frame (a frame deleted from a moved box is drawn again where the box is). `Clear Content Below Divider` keeps or deletes an ungrouped box as one, by its top, as it does a grouped one. Type each description in its text box; a long one wraps, and running `Notes Box` again lines the rows up so they do not overlap. With new badges on the slide it lists them and asks before adding rows (`No` only lines the rows up again). It never deletes a row (`Renumber Badges` does): a row whose badge is gone from the slide is kept and reported, and a row whose text box or badge copy was deleted gets that part back. With new badges on one slide and no notes box yet on another, the new box is made either way; `Cancel` changes nothing. Badge copies inside the box do not count when numbering the next badge; badges grouped with other shapes do. An ungrouped box is never grouped: rows are added and repaired in place, and animation on its parts is left as it is. A box that is already a group (made by version 1.6.0, or grouped by hand) stays a group: lining the rows up again leaves the group as it is, with its animation, click triggers and alt text, and when rows have to be added or repaired it is ungrouped and grouped again: its animation is set again with the basic settings (effect, start, duration, delay, direction) in its place in the sequence, the alt text is kept, and a message says so, including any click-trigger effect that could not be kept. If a part copied in from another box shares a row with one already there, a description stays with the badge beside it. If a badge copy is so wide that the descriptions have no room on the slide, the descriptions are kept and a message asks you to make that badge copy smaller. A slide whose notes box is grouped with other shapes, or that has two notes boxes, is skipped and reported.
  - **`Highlight Box`**: Adds a rectangle at the center of the slide with no fill and a 1.5 pt outline in the badge color, selected so it can be dragged over the part of the screen to point at.
  - **`Badge Settings`**: Color (Dark Red, Dark Gray, Black, More Colors), Size (0.2/0.25/0.3 in), Style (1, 2, 3 / A, B, C / a, b, c; after Z comes AA). Badges are always circles, and the number is white on a dark color and black on a light one. Changing the style starts again at 1, A or a; with a badge selected the next badge follows it in the new style (C selected, style 1, 2, 3 -> 4). Defaults: dark red, 0.2 in, 1, 2, 3. (1.6.0 removed the Shape, Font Color, and typed-size choices.)

### 4. Image Export and Settings

- **`Export Images`**: Saves visible slides as PNG files in a new timestamped subfolder for every run under `Documents\PPT_ImageExport`, then opens that folder. Unicode and Korean presentation titles are preserved safely, and the ribbon `Slides` range (`g_sSlideNumbers`) and slide width settings are honored. ESC key safely cancels long exports.
- **`Copy Slide`**: Copies the slide you are viewing to the clipboard as a PNG or JPG image. Width (Slide Width, default 1000 px), outline, and PNG/JPG format all follow `Settings`, the same width `Send to me` and `Export Images` use. Ready to paste into Teams, email, or documents.
- **Developer tab settings (`PL Tools Settings`)**: Stores the email domain, SMTP server, and SMTP port per Windows user (fonts and the stamp text are set in the PL Tools tab menus). `Send to me` mails the sender only. The group header dynamically displays the installed version (e.g. `Current Version 1.7.1`).
- **Multi-language Unicode Support (`PL_MsgBox`)**: Employs an underlying Win32 `MessageBoxW` engine so Korean/special characters render clearly without mojibake on English, Polish, and non-Korean Windows and Office editions. Safely handles line breaks and long text in the pre-send confirmation dialog (`Confirm Send via Notes`).
- **Unicode attachment names**: `Send to me` and `Send via Notes` write UTF-8 MIME parameters for attached PowerPoint files, preserving Korean file names in compatible mail clients while retaining a legacy-client compatibility value.
- **`Check for Updates`** (Developer tab; also `Check Updates` at the end of the PL Tools tab): Compares the installed version with the [public PL Tools production release](https://github.com/KwangBeomPark/03_vba_PPT_Addin/releases). With user confirmation, it downloads the `.ppam` to `%LOCALAPPDATA%\PLToolsPPTAddin\Updates\vVERSION` and verifies both the release asset size and SHA-256 digest. It never replaces or executes the loaded add-in automatically.
- **New-version notice (`Daily Update Check`)**: When on (the default), PL Tools checks the latest release in the background at most once per calendar day when PowerPoint starts. The request is asynchronous, so start-up is not delayed. If a newer version exists, the `Check Updates` button on the PL Tools tab reads `New vX.Y.Z` with a red exclamation mark instead of the blue information icon, the same button appears at the end of the Home tab until you have updated, and the Developer tab button reads `Update Available (vX.Y.Z)`. The button changes as soon as the answer has arrived and you click a slide or shape, switch windows, open a presentation or use PL Tools. Nothing is downloaded or installed automatically, and `Daily Update Check` on the Developer tab turns it off. The check state is stored in `%LOCALAPPDATA%\PLToolsPPTAddin\update-check.ini`, not in the registry.

## Ribbon Placement

- **PL Tools tab** (right after Home), six groups:
  - **`Adjust`**: align, distribute, `Line -` / `Line +`, `Merge Text` `⌄`, `Split Text`
  - **`Table`**: `Table Lines`, `Highlight Minus`, `Highlight Up`, `Table Settings`
  - **`Manual`**: `Add Badge`, `Renumber Badges`, `Notes Box`, `Highlight Box`, `Badge Settings`
  - **`Format`**: `Apply Font` `⌄`, `Add Title` `⌄`, `Page Numbers` `⌄` (the button does the usual thing at once, the arrow has the rest and the settings)
  - **`Send`**: `Send to me`, `Settings`, `Slides`, `Copy Slide`, `Export Images`, `Send via Notes`
  - **`Update (v1.7.1)`**: `Check Updates`; the group name shows the installed version
- **Home tab**: only the red `New vX.Y.Z` button at the far right, and only while a newer version is available. (Up to 1.6.1 all tools were on the Home tab.)
- **Developer tab**:
  - **`PL Tools Settings (Current Version 1.7.1)`**: Shows the installed version in the group header while managing the email connection settings.
  - **`PL Tools Update`**: Houses `Check for Updates` and the `Daily Update Check` toggle.

### Keyboard Access (KeyTips)

Press `Alt` to show KeyTips. The PL Tools tab is `Alt, P L`. (Up to 1.6.1 the tools were on the Home tab, `Alt, H, Y ...`.)

| Control | KeyTip | Items inside the menu |
| --- | --- | --- |
| Align left / center / right | `Alt, P L, A L` / `A C` / `A R` | |
| Align top / middle / bottom | `Alt, P L, A T` / `A M` / `A B` | |
| Distribute horizontally / vertically | `Alt, P L, D H` / `D V` | |
| `Line -` / `Line +` | `Alt, P L, L D` / `L U` | |
| `Merge Text` `⌄` | `Alt, P L, X M` | Keep Each Format `K`, Use Format of Top Box `T` |
| `Split Text` | `Alt, P L, X S` | |
| `Table Lines` | `Alt, P L, T L` | |
| `Highlight Minus` / `Highlight Up` | `Alt, P L, T M` / `T U` | |
| `Table Settings` | `Alt, P L, T S` | Line Color `C`, Line Weight `W`, Highlight Color `H` |
| `Add Badge` | `Alt, P L, B` | |
| `Renumber Badges` | `Alt, P L, R` | |
| `Notes Box` | `Alt, P L, N` | |
| `Highlight Box` | `Alt, P L, H` | |
| `Badge Settings` | `Alt, P L, G` | Color `C`, Size `Z`, Style `Y` |
| `Send to me` | `Alt, P L, M` | |
| `Settings` | `Alt, P L, O` | Outline `O`, Attach PPT `A`, Quality `Q`, Slide Width `W` |
| `Slides` | `Alt, P L, S` | |
| `Copy Slide` | `Alt, P L, C` | |
| `Export Images` | `Alt, P L, E` | |
| `Send via Notes` | `Alt, P L, V` | Slide 1–3 notes `1`–`3` |
| `Apply Font` `⌄` | `Alt, P L, A F` | Current `C`, All `A`, Masters `M`, Font Settings `S` (Asian `A`, English `E`, From Selection `U`) |
| `Add Title` `⌄` | `Alt, P L, I` | Title `T`, Clear Below `B`, Title Settings `E` (Size `Z`, Color `C`, Divider Position `P`, Divider Weight `W`), Add Stamp `S`, Clear Stamp `R`, Stamp Settings `M` (Text `T`, Color `C`) |
| `Page Numbers` `⌄` | `Alt, P L, P` | Whole `W`, Section `E`, Clear No. `C`, Skip First `K`, Format `F` |
| `Check Updates` / `New vX.Y.Z` | `Alt, P L, U` (Home tab: `Alt, H, Y U`) | |
| Developer Tab Basic Settings | `Alt, L, Y D/S/P` | Email Domain `YD`, SMTP Server `YS`, SMTP Port `YP` |
| Developer Tab Update | `Alt, L, Y U/L` | Check Updates `YU`, Daily Check `YL` |

For a button with a `⌄` arrow the KeyTip opens the menu, whose first item does the same as the button: `Alt, P L, A F`, Enter is one click on `Apply Font`. The letters in the last column may not work inside an open menu; the arrow keys and Enter do.

## Installation

### Install the released version

1. Download `App03_PLToolsPPTAddin_Setup_v<version>.exe` from [Releases](https://github.com/KwangBeomPark/03_vba_PPT_Addin/releases).
2. Close PowerPoint and run it. No administrator rights are needed, and older PL Tools versions are cleaned up.
3. Open PowerPoint: the **PL Tools** tab is right after Home. To send email, set the email domain and SMTP server on the Developer tab first.

Later versions show up as a red `New vX.Y.Z` button (see `Check for Updates` above). The sections below are for building the add-in yourself.

### Prerequisites

- Microsoft PowerPoint for Windows with VBA support
- A policy that allows VBA macros to run
- Custom UI Editor or another Office RibbonX-compatible tool (only for installing from source by hand; `Build-Addin.ps1` does not need it)
- An organization-approved SMTP environment if email sending is enabled

This repository holds the full VBA source and RibbonX XML. Signed add-ins and installers are on GitHub Releases, not in the source tree.

### One-Click Automated Build & Installation

After cloning this repository, run the following PowerShell command to automatically compile all VBA modules, inject RibbonX, and register the add-in in PowerPoint:

```powershell
powershell -ExecutionPolicy Bypass -File scripts\Build-Addin.ps1
```

### Install from Source

1. Open PowerPoint.
2. Press `Alt + F11` to open the VBA editor.
3. Import these modules into the VBA project:
   - `src/vba/Mod00_Common.bas`
   - `src/vba/Mod01_sendingEmail.bas`
   - `src/vba/Mod02_Font.bas`
   - `src/vba/Mod03_ImgSave.bas`
   - `src/vba/Mod04_Template.bas`
   - `src/vba/Mod05_Settings.bas`
   - `src/vba/Mod06_AutoConfig.bas`
   - `src/vba/Mod07_NotesEmail.bas`
   - `src/vba/Mod08_Update.bas`
   - `src/vba/Mod09_Adjust.bas`
   - `src/vba/Mod10_Table.bas`
   - `src/vba/Mod11_TextBoxes.bas`
   - `src/vba/Mod_RibbonState.bas`
   - `src/vba/Cls_AppEvents.cls`
4. Apply `src/ribbon/ribbonManu.xml` using Custom UI Editor or another Office RibbonX-compatible tool.
5. Enable macros in PowerPoint.
6. Run `Debug > Compile VBAProject` in the VBA editor.
7. Run `powershell -ExecutionPolicy Bypass -File scripts\Test-StaticChecks.ps1` from the repository root for static source checks.
8. Before signing, run `python scripts\test_unicode_attachment_live.py --source-pptm release\PLToolsPPTAddin_v1_7_1.pptm` to verify Korean attachment-name MIME headers, and `python scripts\test_update_button_live.py` to verify the update button (`New vX.Y.Z` with the red icon on the PL Tools and Home tabs, gone from Home when up to date, picked up by a click on the slide; needs the network). After manually signing and installing version 1.7.1, run `python scripts\test_page_numbers_live.py`. `python scripts\run_full_addin_live_test.py` runs the non-email features over a sample deck; it needs your own `release\샘플.pptx`, which is not in the repository.

### Internal Deployment with Excel VBA

First-time setup for company users is done by a separate Excel add-in installer, which registers the `.ppam` and writes the SMTP, domain, and font values to the `PL_Suite` registry keys listed in the [Excel VBA deployment guide](docs/excel-vba-installer.md). Keep real company server and domain values out of this public repository.

When publishing a signed production build to the update channel, follow the version, asset-name, and verification rules in the [release process](docs/release-process.md).

## Configuration and Security

Settings are stored per Windows user through VBA `SaveSetting` / `GetSetting`, only under `HKCU\Software\VB and VBA Program Settings\PL_Suite\App_PPT`, PowerPoint's own section: the Excel add-in and other PL Suite apps keep their own values, even for the same font or SMTP server. Values are set in the PL Tools tab menus and the Developer tab, or written by the Excel installer. On the first start of 1.5.3, values this PC had in the shared `PL_Suite\Common` section are copied once into `App_PPT` (existing `App_PPT` values win; `Common` is left as it is), and `PLToolsPPTAddin\Settings` values from older versions are moved to `App_PPT` and that old key is deleted. First-load defaults are Korean `Malgun Gothic`, English `Arial Narrow`, and SMTP port `25`; the email domain and SMTP server are blank until configured.

> **Sender address convention**: The sender email address is not typed directly. The current Windows username is converted to lowercase and combined with the configured email domain, producing addresses such as `honggildong@company.com`. If either the domain or the SMTP server is blank, the add-in refuses to send.

Email sending uses an unauthenticated, non-SSL SMTP server by design. Verify organizational IT and security policies before deploying to production. This repository contains no internal SMTP addresses, corporate domains, credentials, tokens, API keys, personal paths, customer names, or real presentations.

## Project Structure

- `src/ribbon/ribbonManu.xml`: RibbonX UI definitions for the PL Tools, Home and Developer tabs
- `src/vba/Mod00_Common.bas`: Default titles/bodies, HTML encoding, input parsing, Win32 Unicode `PL_MsgBox`
- `src/vba/Mod01_sendingEmail.bas`: Slide image conversion, payload size check, CID inline mail sending
- `src/vba/Mod02_Font.bas`: Batch font application across text, tables, multi-level nested groups, and SmartArt
- `src/vba/Mod03_ImgSave.bas`: Visible slide export to PNG and current-slide PNG copy to the clipboard
- `src/vba/Mod04_Template.bas`: Title line, security label, page-number, and footer cleanup tools
- `src/vba/Mod05_Settings.bas`: User setting storage and validation (`PL_Suite` registry) and the one-time move of old `PLToolsPPTAddin\Settings` values
- `src/vba/Mod06_AutoConfig.bas`: Non-sensitive first-load defaults
- `src/vba/Mod07_NotesEmail.bas`: Slide-note `[PL_TOOLS_EMAIL]` parsing and sending
- `src/vba/Mod08_Update.bas`: Public release check, semantic-version comparison, verified update download, and the daily background check behind the `New vX.Y.Z` button
- `src/vba/Mod_RibbonState.bas`: RibbonX callbacks and feature routing
- `src/vba/Mod09_Adjust.bas`: `Line -` / `Line +`
- `src/vba/Mod10_Table.bas`: `Table Lines`
- `src/vba/Mod11_TextBoxes.bas`: `Merge Text`, `Split Text`
- `src/vba/Cls_AppEvents.cls`: PowerPoint events that put the background update check's answer on the update button without a PL Tools click
- `assets/manual.ko/en/pl.png`: README picture of all buttons
- `assets/pltools-demo.ko/en/pl.gif`: Subtitled demos
- `docs/manual/`: Two-slide PowerPoint manual in three languages, with a picture of its first page for the READMEs
- `release/`: Local build, signing and packaging output (not tracked; signed installers are published on GitHub Releases)
- `docs/excel-vba-installer.md`: The `PL_Suite` registry keys an Excel installer must write
- `docs/release-process.md`: Version, signing, asset-name, and verification rules for the public update channel

## Before Publishing

- Review the repository and any release files for real presentations, hidden slides, notes, document properties, and embedded objects.
- In PowerPoint, verify RibbonX insertion, `Debug > Compile VBAProject`, and each button workflow.
- Confirm sending is blocked when the email domain or SMTP server is blank.
- Confirm invalid SMTP ports, email addresses, and slide ranges are rejected before saving or sending.
- Confirm hidden-slide exclusion, saved-file checks for attachments, the 10 MB warning, and the 20 MB limit.
- Confirm `Export Images` does not save the active deck, retains prior export folders, and reports a new run folder.
- Confirm `Clear Content Below Divider` skips slides without a PL Tools divider, creates a backup copy, and removes only the confirmed direct slide shapes.
- Run `scripts\Test-StaticChecks.ps1`, `scripts\test_unicode_attachment_live.py`, and `scripts\test_page_numbers_live.py`; then run the PowerPoint-only compile and button checks above.
- Run `python scripts\test_badge_ribbon_live.py` (optionally `--ppam <signed ppam>`): it presses `Add Badge` through the real ribbon (Alt, P, L, B) with the mouse over the slide and checks badges 1 and 2 appear at the pointer. Tests that run a macro directly skip the ribbon callback; 1.5.4 passed them while the button did nothing. Run it again with `--mixed-scale`: it briefly changes the Windows display scale to reproduce two monitors with different scales (100% and 150%), then puts it back. It sends keystrokes, so run it only while nobody else uses the PC.
- Run `python scripts\test_adjust_tools_live.py` (optionally `--ppam <signed ppam>`): it reads the KeyTips Office assigned on the PL Tools tab, presses the new buttons on the real ribbon, and checks the line steps, `Renumber Badges`, and inserting a badge between two others. It brings PowerPoint to the front but sends no keystrokes.
- Run `python scripts\test_table_text_live.py` (optionally `--ppam <signed ppam>`): it presses `Table Lines`, `Merge Text` and `Split Text` on the real ribbon and checks lines, fills and header, the order and formats after joining, text positions after splitting, one undo, and the refusals. It sends no keystrokes.
- Run `python scripts\test_manual_tools_live.py` (optionally `--ppam <signed ppam>`): it presses `Notes Box` and `Highlight Box` through the real ribbon and checks the notes box (position, outline, rows in badge order, 11 pt text in the `Apply Font` fonts, the question before adding rows, kept rows, one undo) and the highlight box. For the run it sets the Korean font to Malgun Gothic and restores it, because PowerPoint drops an Asian font name that is not installed. It sends keystrokes, so run it only while nobody else uses the PC.
- Verify ribbon icons and KeyTips with `scripts\Test-Icons.ps1` (every `imageMso` names a real Office icon) and the KeyTips Office actually assigned with `python scripts\test_adjust_tools_live.py`. Verify result feedback, undo, slide copy, and the update button label with `python scripts\test_ux_features_live.py`. Its `--keys` option brings PowerPoint to the front and sends keystrokes, so use it only on a PC nobody else is using.

## Known Limitations

- Hidden slides are excluded from email sending and image export.
- SMTP sending assumes a server that does not require authentication or SSL.
- The add-in must be compiled and button-tested inside PowerPoint before production use.
- RibbonX XML must be embedded separately through an Office RibbonX-compatible workflow.
