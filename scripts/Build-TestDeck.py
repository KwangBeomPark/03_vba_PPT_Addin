import os
import sys
import shutil
import win32com.client

sys.stdout.reconfigure(encoding='utf-8')

# COM Constants
msoTrue = -1
msoFalse = 0
ppLayoutBlank = 12
msoShapeRectangle = 1
msoShapeRoundedRectangle = 5
msoShapeOval = 9
msoLineSolid = 1
msoTextOrientationHorizontal = 1
ppAlignLeft = 1
ppAlignCenter = 2
ppAlignRight = 3
msoAnchorTop = 1
msoAnchorMiddle = 3
msoAnchorBottom = 4

def rgb(r, g, b):
    return r + (g * 256) + (b * 65536)

# Palette
C_NAVY_DARK    = rgb(15, 23, 42)    # #0F172A
C_NAVY         = rgb(30, 41, 59)    # #1E293B
C_BLUE         = rgb(37, 99, 235)   # #2563EB
C_BLUE_LIGHT   = rgb(239, 246, 255)# #EFF6FF
C_BLUE_BORDER  = rgb(191, 219, 254)# #BFDBFE

C_SLATE_BG     = rgb(248, 250, 252)# #F8FAFC
C_BORDER       = rgb(226, 232, 240)# #E2E8F0
C_TEXT_DARK    = rgb(30, 41, 59)    # #1E293B
C_TEXT_MUTED   = rgb(100, 116, 139) # #64748B
C_WHITE        = rgb(255, 255, 255)

C_GREEN        = rgb(22, 163, 74)   # #16A34A
C_GREEN_LIGHT  = rgb(240, 253, 244)# #F0FDF4
C_GREEN_BORDER = rgb(187, 247, 208)# #BBF7D0

C_AMBER        = rgb(217, 119, 6)   # #D97706
C_AMBER_LIGHT  = rgb(254, 252, 232)# #FEFCE8
C_AMBER_BORDER = rgb(254, 240, 138)# #FEF08A

C_PURPLE       = rgb(124, 58, 237)  # #7C3AED
C_PURPLE_LIGHT = rgb(245, 243, 255)# #F5F3FF
C_PURPLE_BORDER= rgb(221, 214, 254)# #DDD6FE

C_RED          = rgb(220, 50, 50)   # #DC2626
C_RED_LIGHT    = rgb(254, 242, 242) # #FEF2F2
C_RED_BORDER   = rgb(254, 202, 202) # #FECACA

def add_header(slide, title_text, category_tag, step_hint=""):
    header_box = slide.Shapes.AddShape(msoShapeRectangle, 20, 10, 920, 42)
    header_box.Fill.Solid()
    header_box.Fill.ForeColor.RGB = C_SLATE_BG
    header_box.Line.ForeColor.RGB = C_BORDER
    header_box.Line.Weight = 1

    badge = slide.Shapes.AddShape(msoShapeRoundedRectangle, 26, 15, 125, 32)
    try:
        badge.Adjustments.SetItem(1, 0.25)
    except:
        pass
    badge.Fill.Solid()
    badge.Fill.ForeColor.RGB = C_BLUE
    badge.Line.Visible = msoFalse
    badge.TextFrame.TextRange.Text = category_tag
    badge.TextFrame.TextRange.Font.Name = "Malgun Gothic"
    badge.TextFrame.TextRange.Font.Size = 10
    badge.TextFrame.TextRange.Font.Bold = msoTrue
    badge.TextFrame.TextRange.Font.Color.RGB = C_WHITE
    badge.TextFrame.TextRange.ParagraphFormat.Alignment = ppAlignCenter
    badge.TextFrame.VerticalAnchor = msoAnchorMiddle
    badge.TextFrame.MarginLeft = badge.TextFrame.MarginRight = badge.TextFrame.MarginTop = badge.TextFrame.MarginBottom = 0

    tb = slide.Shapes.AddTextbox(msoTextOrientationHorizontal, 158, 14, 550, 34)
    tb.TextFrame.TextRange.Text = title_text
    tb.TextFrame.TextRange.Font.Name = "Malgun Gothic"
    tb.TextFrame.TextRange.Font.Size = 15
    tb.TextFrame.TextRange.Font.Bold = msoTrue
    tb.TextFrame.TextRange.Font.Color.RGB = C_NAVY_DARK
    tb.TextFrame.VerticalAnchor = msoAnchorMiddle
    tb.TextFrame.MarginLeft = tb.TextFrame.MarginRight = tb.TextFrame.MarginTop = tb.TextFrame.MarginBottom = 0

    if step_hint:
        tb_hint = slide.Shapes.AddTextbox(msoTextOrientationHorizontal, 710, 14, 220, 34)
        tb_hint.TextFrame.TextRange.Text = step_hint
        tb_hint.TextFrame.TextRange.Font.Name = "Malgun Gothic"
        tb_hint.TextFrame.TextRange.Font.Size = 10
        tb_hint.TextFrame.TextRange.Font.Color.RGB = C_TEXT_MUTED
        tb_hint.TextFrame.TextRange.ParagraphFormat.Alignment = ppAlignRight
        tb_hint.TextFrame.VerticalAnchor = msoAnchorMiddle
        tb_hint.TextFrame.MarginLeft = tb_hint.TextFrame.MarginRight = tb_hint.TextFrame.MarginTop = tb_hint.TextFrame.MarginBottom = 0

def add_card(slide, left, top, width, height, title, body_lines, bg_color=C_WHITE, border_color=C_BORDER, title_color=C_NAVY_DARK, font_size=9.2, radius=0.03):
    box = slide.Shapes.AddShape(msoShapeRoundedRectangle, left, top, width, height)
    try:
        box.Adjustments.SetItem(1, radius)
    except:
        try:
            box.Adjustments.__setitem__(1, radius)
        except:
            pass
    box.Fill.Solid()
    box.Fill.ForeColor.RGB = bg_color
    box.Line.ForeColor.RGB = border_color
    box.Line.Weight = 1

    content_top = top + 8
    if title:
        tb_title = slide.Shapes.AddTextbox(msoTextOrientationHorizontal, left + 14, content_top, width - 28, 22)
        tb_title.TextFrame.WordWrap = msoTrue
        tb_title.TextFrame.MarginLeft = tb_title.TextFrame.MarginRight = tb_title.TextFrame.MarginTop = tb_title.TextFrame.MarginBottom = 0
        tb_title.TextFrame.TextRange.Text = title
        tb_title.TextFrame.TextRange.Font.Name = "Malgun Gothic"
        tb_title.TextFrame.TextRange.Font.Size = 11
        tb_title.TextFrame.TextRange.Font.Bold = msoTrue
        tb_title.TextFrame.TextRange.Font.Color.RGB = title_color
        content_top += 23

    if body_lines:
        avail_h = height - (content_top - top) - 6
        tb_body = slide.Shapes.AddTextbox(msoTextOrientationHorizontal, left + 14, content_top, width - 28, avail_h)
        tb_body.TextFrame.WordWrap = msoTrue
        tb_body.TextFrame.MarginLeft = tb_body.TextFrame.MarginRight = tb_body.TextFrame.MarginTop = tb_body.TextFrame.MarginBottom = 0
        tr = tb_body.TextFrame.TextRange
        tr.Text = "\n".join(body_lines)
        tr.Font.Name = "Malgun Gothic"
        tr.Font.Size = font_size
        tr.Font.Color.RGB = C_TEXT_DARK
    return box

def set_notes(slide, notes_text):
    try:
        note_ph = slide.NotesPage.Shapes.Placeholders(2)
        note_ph.TextFrame.TextRange.Text = notes_text
    except Exception as e:
        print(f"Error setting notes: {e}")

def main():
    target_path = os.path.abspath("release/샘플.pptx")
    backup_path = os.path.abspath("release/샘플_backup_original.pptx")
    if os.path.exists(target_path) and not os.path.exists(backup_path):
        shutil.copy2(target_path, backup_path)
        print(f"Backup created at: {backup_path}")

    ppt = win32com.client.Dispatch("PowerPoint.Application")

    pres = ppt.Presentations.Add(WithWindow=False)
    pres.PageSetup.SlideWidth = 960
    pres.PageSetup.SlideHeight = 540

    # -------------------------------------------------------------
    # SLIDE 1: Cover Slide
    # -------------------------------------------------------------
    print("Building Slide 1: Cover...")
    s1 = pres.Slides.Add(1, ppLayoutBlank)
    
    # Large Header Card
    box1 = s1.Shapes.AddShape(msoShapeRoundedRectangle, 20, 15, 920, 148)
    try:
        box1.Adjustments.SetItem(1, 0.03)
    except:
        pass
    box1.Fill.Solid()
    box1.Fill.ForeColor.RGB = C_BLUE_LIGHT
    box1.Line.ForeColor.RGB = C_BLUE_BORDER
    box1.Line.Weight = 1.5

    t1_badge = s1.Shapes.AddShape(msoShapeRoundedRectangle, 38, 26, 130, 26)
    try:
        t1_badge.Adjustments.SetItem(1, 0.25)
    except:
        pass
    t1_badge.Fill.Solid()
    t1_badge.Fill.ForeColor.RGB = C_BLUE
    t1_badge.Line.Visible = msoFalse
    t1_badge.TextFrame.TextRange.Text = "PL Tools v1.2.4"
    t1_badge.TextFrame.TextRange.Font.Name = "Arial"
    t1_badge.TextFrame.TextRange.Font.Size = 10.5
    t1_badge.TextFrame.TextRange.Font.Bold = msoTrue
    t1_badge.TextFrame.TextRange.Font.Color.RGB = C_WHITE
    t1_badge.TextFrame.TextRange.ParagraphFormat.Alignment = ppAlignCenter
    t1_badge.TextFrame.VerticalAnchor = msoAnchorMiddle

    t1_title = s1.Shapes.AddTextbox(msoTextOrientationHorizontal, 38, 56, 880, 42)
    t1_title.TextFrame.MarginLeft = t1_title.TextFrame.MarginRight = t1_title.TextFrame.MarginTop = t1_title.TextFrame.MarginBottom = 0
    t1_title.TextFrame.TextRange.Text = "PL Tools PPT Add-in 종합 기능 검증 덱"
    t1_title.TextFrame.TextRange.Font.Name = "Malgun Gothic"
    t1_title.TextFrame.TextRange.Font.Size = 23
    t1_title.TextFrame.TextRange.Font.Bold = msoTrue
    t1_title.TextFrame.TextRange.Font.Color.RGB = C_NAVY_DARK

    t1_desc = s1.Shapes.AddTextbox(msoTextOrientationHorizontal, 38, 102, 880, 48)
    t1_desc.TextFrame.MarginLeft = t1_desc.TextFrame.MarginRight = t1_desc.TextFrame.MarginTop = t1_desc.TextFrame.MarginBottom = 0
    t1_desc.TextFrame.WordWrap = msoTrue
    t1_desc.TextFrame.TextRange.Text = "PowerPoint 리본 메뉴 및 핵심 VBA 기능(이메일 발송, Send via Notes, 폰트 일괄 적용, 수치 서식, 이미지 내보내기, 템플릿 도구, 섹션 쪽번호 등)을 한 번에 검증할 수 있는 공식 테스트 프레젠테이션입니다."
    t1_desc.TextFrame.TextRange.Font.Name = "Malgun Gothic"
    t1_desc.TextFrame.TextRange.Font.Size = 10.5
    t1_desc.TextFrame.TextRange.Font.Color.RGB = C_TEXT_MUTED

    # 6 Feature Badges
    features = [
        ("✉️ 메일 & Notes 발송", ["• 슬라이드 이미지 인라인 전송", "• Slide 1/2/3 노트 연동 발송", "• dynamicMenu 실시간 라벨"], C_WHITE, C_BORDER),
        ("🔤 폰트 일괄 적용", ["• 국문 / 영문 폰트 분리 적용", "• 현재/전체/마스터 슬라이드", "• 글상자·도형·표·그룹 지원"], C_WHITE, C_BORDER),
        ("🔴 수치 조건부 서식", ["• Minus: 음수(-), 델타(Δ), 하향(↓)", "• Up: 상향 화살표(↑) 색상 변환", "• 표 & 글상자 정규식 처리"], C_WHITE, C_BORDER),
        ("🖼️ 이미지 내보내기", ["• 보이는 슬라이드 PNG 저장", "• 번호 범위(1-3, All) 필터", "• 가로 800~1400px 해상도"], C_WHITE, C_BORDER),
        ("📐 템플릿 도구", ["• 표준 슬라이드 제목선 생성", "• 제목선 아래 콘텐츠 안전 정리", "• 자동 백업 파일 생성 지원"], C_WHITE, C_BORDER),
        ("🔢 전체/섹션 쪽번호", ["• Whole Slides: 현재/전체", "• Section/Slide 및 연속 부록 번호", "• 처음 N장 제외·기존 번호 정리"], C_WHITE, C_BORDER)
    ]

    card_w = 296
    card_h = 96
    start_x = 20
    start_y = 175
    gap_x = 16
    gap_y = 12

    for idx, (f_title, f_lines, bg, bd) in enumerate(features):
        r = idx // 3
        c = idx % 3
        cx = start_x + c * (card_w + gap_x)
        cy = start_y + r * (card_h + gap_y)
        add_card(s1, cx, cy, card_w, card_h, f_title, f_lines, bg, bd, C_NAVY_DARK, font_size=9.2, radius=0.04)

    # Bottom Notice Box
    add_card(s1, 20, 396, 920, 120, "💡 표지 슬라이드 테스트 포인트 (Cover Page Test Points)", [
        "1. [Send via Notes]: 이 슬라이드 노트에 [Mail]주간보고[/Mail] 설정이 있습니다. Home > 'Send via Notes' 드롭다운을 여세요.",
        "   ✅ Expected: 첫 번째 버튼 레이블이 'Slide 1: SendEmail[주간보고]'로 표시됨  ☐ Pass 기준: 대괄호 안 태그명 '주간보고' 정확히 일치",
        "2. [Skip First N Slides]: Page Numbers에서 1 Slide를 선택한 후 'Page No. : Whole Slides'를 실행하세요.",
        "   ✅ Expected: 1번 표지엔 쪽번호 없음, 2번 슬라이드부터 1 / 10으로 시작  ☐ Pass 기준: 1번 슬라이드 하단에 텍스트박스가 생기지 않아야 함"
    ], bg_color=C_AMBER_LIGHT, border_color=C_AMBER_BORDER, title_color=C_AMBER, font_size=9.5, radius=0.03)

    note_s1 = """[PL_TOOLS_EMAIL]
[Mail]주간보고[/Mail]
[TO]
test-to@company.com
[/TO]
[CC]
test-cc@company.com
[/CC]
[SUBJECT]
[PL Tool] 주간 업무 보고 슬라이드 공유
[/SUBJECT]
[SLIDES] 1-4 [/SLIDES]
[OUTLINE] True [/OUTLINE]
[ATTACH_PPT] False [/ATTACH_PPT]
[WIDTH] 1200 [/WIDTH]
[BODY]
안녕하세요,

이번 주 주요 업무 보고 슬라이드를 송부드립니다.
검토 부탁드립니다.

감사합니다.
[/BODY]
[/PL_TOOLS_EMAIL]"""
    set_notes(s1, note_s1)

    # -------------------------------------------------------------
    # SLIDE 2: 폰트 일괄 적용 테스트
    # -------------------------------------------------------------
    print("Building Slide 2: Font Replacement...")
    s2 = pres.Slides.Add(2, ppLayoutBlank)
    add_header(s2, "폰트 일괄 적용 테스트 (Apply Font: Current / All / Masters)", "01_기본기능", "Home > Apply Font")

    add_card(s2, 20, 58, 920, 82, "테스트 가이드 (Font Replacement Guide)", [
        "• Developer 탭에서 Asian Font·English Font 설정을 먼저 확인하세요 (둘 다 비어 있으면 경고 팝업 후 중단됩니다).",
        "• Home > Apply Font > [Current Slide Only] 클릭 → 아래 글상자·도형·표·그룹(바탕체/궁서체/Times New Roman)이 즉시 일괄 변환됩니다.",
        "• [Slide Masters & Layouts] 클릭 후에는 반드시 View > Slide Master로 진입해 마스터 제목/본문 텍스트 폰트도 바뀌었는지 확인하세요.",
        "✅ Expected: 국문은 Asian Font, 영문/숫자는 English Font로 전환  ☐ Pass 기준: 4개 객체 전부 반영 + 완료 팝업 없이 조용히(silent) 적용"
    ], bg_color=C_BLUE_LIGHT, border_color=C_BLUE_BORDER, title_color=C_BLUE, font_size=9.0, radius=0.03)

    # Box 1: Text Box (Batang / Times New Roman) inside a card
    card_tb1 = add_card(s2, 20, 148, 445, 110, "1. 일반 글상자 (Text Box - 바탕체)", [
        "국문 바탕체 및 영문 Times New Roman 적용 상태",
        "Korean: 안녕하십니까, PL Tools 폰트 일괄 변환 테스트 문장입니다.",
        "English: Fast, lightweight PowerPoint automation add-in (2026).",
        "수치: 2026년 목표 매출 1,234.56억원"
    ], bg_color=C_WHITE, border_color=C_BORDER, title_color=C_NAVY_DARK, font_size=9.2, radius=0.04)
    # Set the body text font to Batang explicitly
    for shp in s2.Shapes:
        if shp.HasTextFrame and "바탕체" in shp.TextFrame.TextRange.Text:
            shp.TextFrame.TextRange.Font.Name = "Batang"

    # Box 2: Shape Text (Gungsuh)
    sh2 = s2.Shapes.AddShape(msoShapeRoundedRectangle, 480, 148, 460, 110)
    try:
        sh2.Adjustments.SetItem(1, 0.04)
    except:
        pass
    sh2.Fill.Solid()
    sh2.Fill.ForeColor.RGB = C_WHITE
    sh2.Line.ForeColor.RGB = C_BORDER
    sh2.TextFrame.WordWrap = msoTrue
    sh2.TextFrame.MarginLeft = sh2.TextFrame.MarginRight = sh2.TextFrame.MarginTop = sh2.TextFrame.MarginBottom = 12
    tr2 = sh2.TextFrame.TextRange
    tr2.Text = "2. 도형 내 텍스트 (Shape Text Frame - 궁서체)\n\n궁서체 및 Courier New 적용 상태\n도형 내부에 직접 작성된 한글과 영문 텍스트도 Apply Font 실행 시 정상적으로 일괄 변환되는지 확인하세요."
    tr2.Font.Name = "Gungsuh"
    tr2.Font.Size = 9.2
    tr2.Font.Color.RGB = C_TEXT_DARK

    # Box 3: Table 3x3 (Batang)
    table_shape = s2.Shapes.AddTable(4, 3, 20, 266, 445, 136)
    tbl = table_shape.Table
    tbl.Columns(1).Width = 90
    tbl.Columns(2).Width = 180
    tbl.Columns(3).Width = 175
    headers = ["구분", "추진 과제 (Korean Batang)", "Status (English)"]
    rows_data = [
        ("과제 1", "UI 리본 메뉴 최적화", "Completed (In Production)"),
        ("과제 2", "VBA 정규식 수치 서식화", "Testing & Verification"),
        ("과제 3", "자동 배포 스크립트 고도화", "Planned for Next Sprint")
    ]
    for c_idx, h in enumerate(headers, 1):
        cell = tbl.Cell(1, c_idx)
        cell.Shape.Fill.Solid()
        cell.Shape.Fill.ForeColor.RGB = C_NAVY
        tr = cell.Shape.TextFrame.TextRange
        tr.Text = h
        tr.Font.Name = "Batang"
        tr.Font.Size = 9
        tr.Font.Bold = msoTrue
        tr.Font.Color.RGB = C_WHITE
        tr.ParagraphFormat.Alignment = ppAlignCenter

    for r_idx, r_data in enumerate(rows_data, 2):
        for c_idx, val in enumerate(r_data, 1):
            cell = tbl.Cell(r_idx, c_idx)
            cell.Shape.Fill.Solid()
            cell.Shape.Fill.ForeColor.RGB = C_WHITE if r_idx % 2 == 0 else C_SLATE_BG
            tr = cell.Shape.TextFrame.TextRange
            tr.Text = val
            tr.Font.Name = "Batang"
            tr.Font.Size = 9
            tr.Font.Color.RGB = C_TEXT_DARK
            if c_idx == 1:
                tr.ParagraphFormat.Alignment = ppAlignCenter

    # Box 4: Grouped Shapes (Batang)
    g1 = s2.Shapes.AddShape(msoShapeRoundedRectangle, 480, 266, 220, 136)
    try:
        g1.Adjustments.SetItem(1, 0.05)
    except:
        pass
    g1.Fill.Solid()
    g1.Fill.ForeColor.RGB = C_PURPLE_LIGHT
    g1.Line.ForeColor.RGB = C_PURPLE_BORDER
    g1.TextFrame.WordWrap = msoTrue
    tr_g1 = g1.TextFrame.TextRange
    tr_g1.Text = "4. 그룹 도형 A\n(Group Item 1)\n\n바탕체 텍스트\nGroup item font change test."
    tr_g1.Font.Name = "Batang"
    tr_g1.Font.Size = 9
    tr_g1.Font.Color.RGB = C_PURPLE
    tr_g1.ParagraphFormat.Alignment = ppAlignCenter

    g2 = s2.Shapes.AddShape(msoShapeRoundedRectangle, 720, 266, 220, 136)
    try:
        g2.Adjustments.SetItem(1, 0.05)
    except:
        pass
    g2.Fill.Solid()
    g2.Fill.ForeColor.RGB = C_GREEN_LIGHT
    g2.Line.ForeColor.RGB = C_GREEN_BORDER
    g2.TextFrame.WordWrap = msoTrue
    tr_g2 = g2.TextFrame.TextRange
    tr_g2.Text = "4. 그룹 도형 B\n(Group Item 2)\n\n돋움체 텍스트\nRecursive sub-shape traversal."
    tr_g2.Font.Name = "Dotum"
    tr_g2.Font.Size = 9
    tr_g2.Font.Color.RGB = C_GREEN
    tr_g2.ParagraphFormat.Alignment = ppAlignCenter

    slide_shapes = s2.Shapes
    shape_range = slide_shapes.Range([g1.Name, g2.Name])
    grp = shape_range.Group()
    grp.Name = "TestGroupShape_Font"

    # Bottom Notice Box
    add_card(s2, 20, 410, 920, 115, "💡 슬라이드 2 노트 연동 (Send via Notes [Slide 2: 경영진보고])", [
        "• 이 슬라이드 2의 노트에는 [Mail]경영진보고[/Mail] 태그가 포함된 [PL_TOOLS_EMAIL] 블록이 설정되어 있습니다.",
        "• 리본 Home > 'Send via Notes' 메뉴를 열면 두 번째 항목이 'Slide 2: SendEmail[경영진보고]'로 표시됩니다.",
        "• 해당 버튼 클릭 시 확인창에 수신자(director@company.com), 슬라이드 범위(2,5,7), PPT 첨부(True)가 그대로 표시되는지 확인 후 '아니오'로 취소하세요.",
        "✅ Expected: 확인창의 모든 값이 노트 블록 내용과 정확히 일치  ☐ Pass 기준: Cc 없음, Outline=False, Width=1000 값까지 빠짐없이 반영"
    ], bg_color=C_SLATE_BG, border_color=C_BORDER, title_color=C_NAVY, font_size=9.2, radius=0.03)

    note_s2 = """[PL_TOOLS_EMAIL]
[Mail]경영진보고[/Mail]
[TO]
director@company.com
[/TO]
[SUBJECT]
[경영진보고] 2026 핵심 추진 전략 공유
[/SUBJECT]
[SLIDES] 2,5,7 [/SLIDES]
[OUTLINE] False [/OUTLINE]
[ATTACH_PPT] True [/ATTACH_PPT]
[WIDTH] 1000 [/WIDTH]
[BODY]
경영진 보고용 핵심 슬라이드 요약본입니다.
첨부된 PPT 원본을 함께 확인 바랍니다.
[/BODY]
[/PL_TOOLS_EMAIL]"""
    set_notes(s2, note_s2)

    # -------------------------------------------------------------
    # SLIDE 3: Send via Notes 미설정 (SetUpNote) 테스트
    # -------------------------------------------------------------
    print("Building Slide 3: SetUpNote Test...")
    s3 = pres.Slides.Add(3, ppLayoutBlank)
    add_header(s3, "Send via Notes 슬라이드 노트 자동 생성(SetUpNote) 테스트", "01_기본기능", "Home > Send via Notes")

    card3_w = 296
    card3_h = 325
    add_card(s3, 20, 68, card3_w, card3_h, "1. 현재 슬라이드 3의 상태 (Empty Note)", [
        "• 현재 이 슬라이드(Slide 3)의 노트는 완전히 비어 있습니다(Empty).",
        "",
        "• 리본 메뉴 Home > [Send via Notes] 드롭다운을 클릭해 보세요.",
        "",
        "• 1번, 2번 버튼과 달리 3번째 버튼은:",
        "  👉 'Slide 3: SetUpNote'",
        "  로 표시되는 것을 확인할 수 있습니다.",
        "",
        "• [PL_TOOLS_EMAIL] 설정이 없는 슬라이드는 자동으로 SetUpNote 라벨이 부여됩니다.",
        "",
        "✅ Expected: 'Slide 3: SetUpNote' 정확히 표시",
        "☐ Pass 기준: 'SendEmail'이 아닌 'SetUpNote' 문구 노출"
    ], bg_color=C_AMBER_LIGHT, border_color=C_AMBER_BORDER, title_color=C_AMBER, font_size=9.5, radius=0.04)

    add_card(s3, 332, 68, card3_w, card3_h, "2. 원클릭 템플릿 생성 테스트", [
        "• 리본에서 [Slide 3: SetUpNote] 버튼을 직접 클릭합니다.",
        "",
        "• 클릭 즉시 안내 팝업과 함께 이 슬라이드의 노트에 [PL_TOOLS_EMAIL] 표준 템플릿 구조가 자동으로 주입됩니다.",
        "",
        "• 파워포인트 화면 하단의 슬라이드 노트 창을 열어:",
        "  [PL_TOOLS_EMAIL]",
        "  [Mail]Default Title[/Mail]",
        "  [TO] ... [/TO]",
        "  블록이 올바르게 생성되었는지 확인하세요.",
        "",
        "✅ Expected: [Mail]Default Title[/Mail] 등 표준 태그 블록 자동 삽입",
        "☐ Pass 기준: [SUBJECT]/[SLIDES] 등 필수 태그 누락 없이 생성됨"
    ], bg_color=C_BLUE_LIGHT, border_color=C_BLUE_BORDER, title_color=C_BLUE, font_size=9.5, radius=0.04)

    add_card(s3, 644, 68, card3_w, card3_h, "3. 동적 메뉴 실시간 갱신 확인", [
        "• 템플릿 생성 후 다시 Home > [Send via Notes] 드롭다운을 클릭합니다.",
        "",
        "• 버튼 레이블이 즉시 다음과 같이 실시간 변경되었는지 확인합니다:",
        "  👉 'Slide 3: SendEmail'",
        "",
        "• 슬라이드 노트의 [Mail] 태그 내용을 '마케팅보고'로 수정 후 다시 메뉴를 열면:",
        "  👉 'Slide 3: SendEmail[마케팅보고]'",
        "  로 즉시 라벨이 반영됩니다.",
        "",
        "✅ Expected: 노트 수정 직후(재저장 없이도) 메뉴 라벨이 실시간 갱신",
        "☐ Pass 기준: 30자 초과 태그명은 27자+'...'로 안전하게 잘림"
    ], bg_color=C_GREEN_LIGHT, border_color=C_GREEN_BORDER, title_color=C_GREEN, font_size=9.5, radius=0.04)

    add_card(s3, 20, 408, 920, 108, "💡 안내: Send via Notes dynamicMenu 동작 원리", [
        "• 리본 XML의 mnuSendViaNotes는 'invalidateContentOnDrop=\"true\"' 속성을 사용하여 메뉴가 펼쳐질 때마다 동적으로 빌드됩니다.",
        "• 슬라이드 1, 2, 3의 노트를 실시간 파싱하여 설정 여부 및 [Mail] 태그명을 안전하게 읽어와 30자 이내의 한글/영문 라벨로 표시합니다."
    ], bg_color=C_WHITE, border_color=C_BORDER, title_color=C_NAVY_DARK, font_size=9.5, radius=0.03)

    set_notes(s3, "")

    # -------------------------------------------------------------
    # SLIDE 4: 템플릿 도구: 제목선 및 제목선 아래 정리 테스트
    # -------------------------------------------------------------
    print("Building Slide 4: Title & Clear Below...")
    s4 = pres.Slides.Add(4, ppLayoutBlank)

    # Title Line & Title Text
    sld_width = 960
    line_shape = s4.Shapes.AddLine(0, 36, sld_width, 36)
    line_shape.Name = "PL_SlideTitleLine"
    line_shape.Line.Weight = 0.25
    line_shape.Line.ForeColor.RGB = rgb(0, 0, 0)

    txt_shape = s4.Shapes.AddTextbox(msoTextOrientationHorizontal, 15, 3, 600, 30)
    txt_shape.Name = "PL_SlideTitleText"
    txt_shape.TextFrame.TextRange.Text = "템플릿 도구: 제목선 및 콘텐츠 정리 (Add Title & Clear Below)"
    txt_shape.TextFrame.TextRange.Font.Name = "Arial Narrow"
    txt_shape.TextFrame.TextRange.Font.Size = 16
    txt_shape.TextFrame.TextRange.Font.Bold = msoTrue
    txt_shape.TextFrame.TextRange.Font.Color.RGB = rgb(0, 0, 0)
    txt_shape.TextFrame.MarginLeft = txt_shape.TextFrame.MarginRight = txt_shape.TextFrame.MarginTop = txt_shape.TextFrame.MarginBottom = 0
    txt_shape.TextFrame.VerticalAnchor = msoAnchorMiddle

    add_card(s4, 20, 48, 920, 88, "테스트 시나리오: Add Title & Divider / Clear Content Below Divider", [
        "1. [Add Title & Divider]: 클릭 시 상단 가로선(PL_SlideTitleLine, 36pt)과 제목 글상자가 재생성됩니다 (이미 있으면 삭제 후 재생성 → 제목 텍스트가 'Slide Title'로 초기화됨).",
        "2. [Clear Content Below Divider]: 클릭 시 현재 파일을 자동 저장 후 동일 폴더에 '*_BeforeClearBelowTitleLine_yyyymmdd_hhnnss.pptx' 백업이 생성되고,",
        "   제목선(36pt) 아래 임시 도형만 삭제되며 제목선·제목·플레이스홀더는 유지됩니다.",
        "✅ Expected: 확인 팝업에 삭제 대상 개수(4개)와 백업 경로가 표시됨  ☐ Pass 기준: 실행 후 백업 파일 존재 + 아래 4개 붉은 상자만 삭제됨"
    ], bg_color=C_BLUE_LIGHT, border_color=C_BLUE_BORDER, title_color=C_BLUE, font_size=9.0, radius=0.03)

    del_w = 445
    del_h = 165
    del_cards = [
        (20, 146, "[삭제 대상 1] 임시 데이터 차트 박스", [
            "• 이 도형은 Clear Content Below Divider 실행 시 삭제 대상입니다.",
            "• 상단 제목선(Y=36pt)보다 아래에 위치하므로 안전하게 감지됩니다.",
            "• 삭제 전 자동 백업 복사본이 생성되므로 언제든 복구할 수 있습니다."
        ]),
        (480, 146, "[삭제 대상 2] 임시 분석 텍스트 블록", [
            "• 이 텍스트 박스 역시 제목선 하단 콘텐츠 정리 시 삭제됩니다.",
            "• 업무 중 이전 슬라이드의 불필요한 잔여 객체를 원클릭으로 초기화할 때 유용합니다."
        ]),
        (20, 324, "[삭제 대상 3] 임시 다이어그램 도형", [
            "• 도형 내부 텍스트 및 서식 일체 삭제 테스트",
            "• PL_SlideTitleLine, PL_Security_Stamp, 쪽번호(PL_Section_PageNum)는 보존 대상입니다."
        ]),
        (480, 324, "[삭제 대상 4] 임시 회의 메모 박스", [
            "• Clear Content Below Divider 실행 후 이 슬라이드 상단의 제목선과 제목 상자만 남고 이 영역이 깨끗하게 비워지는지 확인하세요."
        ])
    ]

    for dx, dy, d_title, d_lines in del_cards:
        add_card(s4, dx, dy, del_w, del_h, d_title, d_lines, bg_color=C_RED_LIGHT, border_color=C_RED_BORDER, title_color=C_RED, font_size=9.2, radius=0.04)

    add_card(s4, 20, 504, 920, 34, "", [
        "⚠️ 위 4개 붉은 상자는 삭제 대상, PL_SlideTitleLine/PL_SlideTitleText는 보존 대상입니다. ☐ Pass 기준: 실행 후 붉은 상자 0개 + 제목선·제목 텍스트 그대로 유지"
    ], bg_color=C_SLATE_BG, border_color=C_BORDER, title_color=C_TEXT_MUTED, font_size=8.8, radius=0.02)

    note_s4 = """[템플릿 도구 테스트]
1. Add Title & Divider: 상단 제목선과 텍스트박스를 자동 추가합니다.
2. Clear Content Below Divider: 제목선 아래의 모든 일반 도형을 안전하게 정리하며, 실행 전 백업본을 자동 생성합니다."""
    set_notes(s4, note_s4)

    # -------------------------------------------------------------
    # SLIDE 5: 수치 색상 서식 테스트: Highlight
    # -------------------------------------------------------------
    print("Building Slide 5: Highlight Numbers...")
    s5 = pres.Slides.Add(5, ppLayoutBlank)
    add_header(s5, "수치 색상 서식 테스트: Highlight (Minus, Delta, Down, Up)", "02_서식및보안", "Home > Apply Font")

    add_card(s5, 20, 56, 920, 48, "테스트 방법 (Number Color Formatting Guide)", [
        "• 표 셀/글상자를 선택 후 Home > Apply Font > [Highlight: Minus] 또는 [Highlight: Up] 클릭 (숫자·%·%p·p·전각％ｐＰ·유니코드 마이너스− 인식).",
        "⚠️ 핵심 규칙: Δ·△·▲·▼(삼각형)는 방향과 무관하게 전부 'Minus' 대상! 오직 ↑ 화살표만 'Up' 대상입니다.  ✅ Expected: RGB(220,50,50)로 변경  ☐ Pass 기준: 대조군 셀은 무변화"
    ], bg_color=C_RED_LIGHT, border_color=C_RED_BORDER, title_color=C_RED, font_size=8.6, radius=0.03)

    # 14 data rows + header
    tbl_s5_shape = s5.Shapes.AddTable(15, 4, 20, 112, 520, 412)
    tbl5 = tbl_s5_shape.Table
    tbl5.Columns(1).Width = 90
    tbl5.Columns(2).Width = 90
    tbl5.Columns(3).Width = 170
    tbl5.Columns(4).Width = 170

    tbl5_headers = ["항목명", "당기 실적", "Minus 대상 (-,Δ,△,▲,▼,↓)", "Up 전용 대상 (↑ 만 인정)"]
    for c_idx, h in enumerate(tbl5_headers, 1):
        cell = tbl5.Cell(1, c_idx)
        cell.Shape.Fill.Solid()
        cell.Shape.Fill.ForeColor.RGB = C_NAVY
        tr = cell.Shape.TextFrame.TextRange
        tr.Text = h
        tr.Font.Name = "Malgun Gothic"
        tr.Font.Size = 8.5
        tr.Font.Bold = msoTrue
        tr.Font.Color.RGB = C_WHITE
        tr.ParagraphFormat.Alignment = ppAlignCenter

    # Rows 1-11: baseline coverage of every symbol combo (Minus family vs the ↑-only Up family).
    # Rows 12-14: explicit edge cases requested for QA hardening -
    #   12) full-width percent/p (％,ｐ) + true Unicode minus sign (U+2212, not the ASCII hyphen)
    #   13) side-by-side proof that ▲ (although it points "up") is a Minus-only symbol - only the
    #       ↑ arrow itself routes to the Up button
    #   14) control row: a hyphen glued to a digit or % before it (phone number, date, range)
    #       is a separator and must NOT be colored by Minus
    tbl5_rows = [
        ("매출액", "5,430억원", "-15.3%", "4.8%↑"),
        ("영업이익", "1,250억원", "▼5.8%", "8.2%p↑"),
        ("순이익률", "5.2%", "12.0%↓", "15.0%↑"),
        ("감가상각비", "420억원", "Δ3.2%p", "6p↑"),
        ("판매관리비", "380억원", "△1.5%", "8.5％ｐ↑(전각)"),
        ("연구개발비", "890억원", "-7", "+10%(대조군)"),
        ("설비가동률", "92.4%", "-1.2%p", "45.2%(대조군)"),
        ("제품결품률", "1.8%", "-2.4p", "1,250(대조군)"),
        ("고객이탈률", "3.4%", "▼320억", "정상 달성(대조군)"),
        ("시장점유율", "28.5%", "3.2p↓", "8.5％(대조군, 화살표 없음)"),
        ("종합평가", "A등급", "-8.5%", "12.5%↑"),
        ("전각·유니코드", "204억원", "−12.3%(유니코드 −)", "9.4％ｐ↑(전각)"),
        ("방향 무관 확인", "-", "▲7.2%(Minus 대상)", "7.2%↑(Up 전용)"),
        ("하이픈 대조군", "내선 02-1234", "2024-05-01, 1-5(대조군)", "PL-Tools(대조군)")
    ]

    for r_idx, r_data in enumerate(tbl5_rows, 2):
        for c_idx, val in enumerate(r_data, 1):
            cell = tbl5.Cell(r_idx, c_idx)
            cell.Shape.Fill.Solid()
            cell.Shape.Fill.ForeColor.RGB = C_WHITE if r_idx % 2 == 0 else C_SLATE_BG
            tr = cell.Shape.TextFrame.TextRange
            tr.Text = val
            tr.Font.Name = "Malgun Gothic"
            tr.Font.Size = 8.2
            tr.Font.Color.RGB = C_TEXT_DARK
            if c_idx in [1, 2]:
                tr.ParagraphFormat.Alignment = ppAlignCenter
            else:
                tr.ParagraphFormat.Alignment = ppAlignLeft

    # Right Test Cards
    add_card(s5, 555, 112, 385, 180, "문장형 글상자 내 수치 서식화 테스트", [
        "아래 텍스트 상자를 선택하고 버튼을 클릭해 보세요:",
        "",
        "• 영업이익: 1,250억원 (전년 동기 대비 ▼14.2%, 12.0%↓ 감소)",
        "• 순이익률: 5.2% (전분기 대비 -1.4%p, -2.1%p↓ 하락)",
        "• 연구개발비: 890억원 (Δ-3.5%p 감소) — 고급: Δ 뒤에 '-'가 오면 Δ는 그대로, '-3.5%p'만 착색(정상 동작)",
        "• 글로벌 매출: 3,200억원 (▲8.5%→Minus 대상, 8.5％ｐ↑→Up 대상·전각)",
        "• 사내 연락처: 02-1234, 기간: 2024-05-01 (숫자에 붙은 하이픈은 구분자라 착색 안 됨, 대조군)",
        "",
        "✅ Expected: 문장 속 숫자 토큰만 정확히 착색  ☐ Pass 기준: 무관한 한글/기호는 색상 변화 없음"
    ], bg_color=C_WHITE, border_color=C_BORDER, title_color=C_NAVY_DARK, font_size=8.6, radius=0.03)

    add_card(s5, 555, 300, 385, 115, "도형 내 개별 수치 서식화 테스트", [
        "개별 도형을 선택하고 각각의 버튼을 적용해 보세요:"
    ], bg_color=C_WHITE, border_color=C_BORDER, title_color=C_NAVY_DARK, font_size=9, radius=0.03)

    b_sh1 = s5.Shapes.AddShape(msoShapeRoundedRectangle, 570, 338, 110, 62)
    try:
        b_sh1.Adjustments.SetItem(1, 0.08)
    except:
        pass
    b_sh1.Fill.Solid()
    b_sh1.Fill.ForeColor.RGB = C_SLATE_BG
    b_sh1.Line.ForeColor.RGB = C_BORDER
    tr_b1 = b_sh1.TextFrame.TextRange
    tr_b1.Text = "Minus 대상\n▼18.5%"
    tr_b1.Font.Name = "Malgun Gothic"
    tr_b1.Font.Size = 10
    tr_b1.Font.Bold = msoTrue
    tr_b1.Font.Color.RGB = C_NAVY_DARK
    tr_b1.ParagraphFormat.Alignment = ppAlignCenter

    b_sh2 = s5.Shapes.AddShape(msoShapeRoundedRectangle, 692, 338, 110, 62)
    try:
        b_sh2.Adjustments.SetItem(1, 0.08)
    except:
        pass
    b_sh2.Fill.Solid()
    b_sh2.Fill.ForeColor.RGB = C_SLATE_BG
    b_sh2.Line.ForeColor.RGB = C_BORDER
    tr_b2 = b_sh2.TextFrame.TextRange
    tr_b2.Text = "Up 대상\n4.8%↑"
    tr_b2.Font.Name = "Malgun Gothic"
    tr_b2.Font.Size = 10
    tr_b2.Font.Bold = msoTrue
    tr_b2.Font.Color.RGB = C_NAVY_DARK
    tr_b2.ParagraphFormat.Alignment = ppAlignCenter

    b_sh3 = s5.Shapes.AddShape(msoShapeRoundedRectangle, 814, 338, 110, 62)
    try:
        b_sh3.Adjustments.SetItem(1, 0.08)
    except:
        pass
    b_sh3.Fill.Solid()
    b_sh3.Fill.ForeColor.RGB = C_SLATE_BG
    b_sh3.Line.ForeColor.RGB = C_BORDER
    tr_b3 = b_sh3.TextFrame.TextRange
    tr_b3.Text = "대조군 (무변경)\n+15.2%"
    tr_b3.Font.Name = "Malgun Gothic"
    tr_b3.Font.Size = 9.5
    tr_b3.Font.Color.RGB = C_TEXT_MUTED
    tr_b3.ParagraphFormat.Alignment = ppAlignCenter

    add_card(s5, 555, 424, 385, 100, "💡 동작 원리", [
        "• Minus 대상: -, −(유니코드), Δ, △, ▲, ▼, 숫자+↓ (△▲ vs ▽▼ 방향 무관, 전부 Minus).",
        "• Up 전용 대상: 숫자+↑ 조합만 인정 ('+' 기호는 무시).",
        "• %, %p, p, 전각(％,ｐ,Ｐ)까지 인식하며 FreezeRedraw로 대형 표도 빠르게 처리됩니다.",
        "☐ Pass 기준: '대조군' 표기 셀 무반응 + 13행 ▲는 Minus만, ↑는 Up만 반응"
    ], bg_color=C_SLATE_BG, border_color=C_BORDER, title_color=C_NAVY_DARK, font_size=8.3, radius=0.03)

    note_s5 = """[Highlight 수치 서식화 테스트]
1. Minus 버튼: -, U+2212(유니코드 마이너스), Δ, △, ▲, ▼, 숫자+↓ 결합 수치를 빨간색 RGB(220, 50, 50)으로 변경합니다. 삼각형(Δ△▲▼)은 방향과 무관하게 전부 Minus 대상입니다.
2. Up 버튼: 숫자+↑ 결합 수치만 빨간색으로 변경합니다 ('+' 기호는 무시).
3. %, %p, p 및 전각(％,ｐ,Ｐ) 단위까지 인식하며, 일반 양수나 부호 없는 숫자는 안전하게 보존됩니다.
4. 하이픈 앞에 붙은 덩어리가 숫자로 시작하면(예: 02-1234, 2024-05-01, 1-5, 3%-5%) 구분자로 보고 착색하지 않습니다. 영문으로 시작하면 단위·화살표가 붙은 값만 착색합니다(YoY-5%·FY24-5% 착색, A-1 유지). 앞이 공백·괄호·한글·문장 시작이면 음수로 착색합니다(예: 매출 -5%, (-3.2%p))."""
    set_notes(s5, note_s5)

    # -------------------------------------------------------------
    # SLIDE 6: 보안 라벨 스탬프 (Security Stamp) 테스트
    # -------------------------------------------------------------
    print("Building Slide 6: Security Stamp...")
    s6 = pres.Slides.Add(6, ppLayoutBlank)
    add_header(s6, "보안 라벨 스탬프 (Slide Stamp) 적용 및 제거 테스트", "02_서식및보안", "Template Tools > Security Stamp")

    add_card(s6, 20, 58, 920, 116, "보안 스탬프 테스트 가이드 (Security Watermark Stamp)", [
        "1. [스탬프 생성]: Home > Template Tools > [Slide Stamp] 클릭 → 모든 슬라이드+마스터 상단 중앙(36pt 이내)에 'Internal Use Only' 스탬프 일괄 생성.",
        "   ✅ Expected: View > Slide Master 진입 시 마스터 상단에도 동일 스탬프 확인  ☐ Pass 기준: 슬라이드·마스터 전체 중복 없이 1개씩만 존재",
        "2. [문구 커스텀]: Developer 탭 > [Slide Stamp:]에서 '대외비'로 수정 후 재실행 → 기존 스탬프 자동 정리 후 새 문구로 교체.",
        "3. [스탬프 일괄 삭제]: Template Tools > [Clear Slide Stamp] 클릭 → 확인창 Yes 시 모든 슬라이드+마스터에서 스탬프 완전 삭제.",
        "   ✅ Expected: Normal/Slide Master 양쪽 뷰에서 스탬프 0개  ☐ Pass 기준: 재실행해도 중복 생성되지 않음(멱등성)"
    ], bg_color=C_PURPLE_LIGHT, border_color=C_PURPLE_BORDER, title_color=C_PURPLE, font_size=8.8, radius=0.025)

    add_card(s6, 20, 182, 445, 331, "2026 차세대 비즈니스 혁신 로드맵 (보안 등급: 1급)", [
        "■ 프로젝트 개요",
        "• 과제명: Enterprise Automation & AI Integration Platform",
        "• 기간: 2026.01 ~ 2026.12 (총 12개월)",
        "• 주관부서: 디지털혁신추진본부 / 전략기획팀",
        "",
        "■ 주요 마일스톤",
        "• Phase 1 (Q1): 현행 프로세스 분석 및 애드인 프로토타입 개발",
        "• Phase 2 (Q2): 사내 보안 규정 검증 및 파일럿 배포 (100명)",
        "• Phase 3 (Q3): 전사 시스템 연동 및 클라우드 인프라 확장",
        "• Phase 4 (Q4): 전사 확대 적용 및 운영 자동화 체계 수립",
        "",
        "■ 보안 및 컴플라이언스 준수 사항",
        "• 모든 대외 유출 문서는 반드시 'Internal Use Only' 또는 '대외비' 워터마크 스탬프를 상단에 날인해야 합니다.",
        "• 이메일 발송 시 본문 인라인 이미지 테두리 및 원본 암호화를 준수합니다."
    ], bg_color=C_WHITE, border_color=C_BORDER, title_color=C_NAVY_DARK, font_size=9.2, radius=0.03)

    add_card(s6, 480, 182, 460, 331, "핵심 투자 예산 및 기대 효과 (대외비)", [
        "■ 부문별 예산 배정 현황 (단위: 억원)",
        "• AI/LLM 엔진 도입 및 인프라 구축: 15.0억원",
        "• 업무 자동화(RPA/Add-in) 도구 개발: 8.5억원",
        "• 사내 데이터 보안 및 감사 체계 강화: 6.2억원",
        "• 사용자 교육 및 변화관리 프로그램: 2.3억원",
        "• 예비비 및 유지보수: 3.0억원",
        "→ 총 예산: 35.0억원",
        "",
        "■ 정량적/정성적 기대 효과",
        "• 반복 보고서 작성 시간 75% 절감 (연간 12,000시간 절감 효과)",
        "• 슬라이드 이미지 공유 및 이메일 전송 원클릭화로 업무 민첩성 극대화",
        "• 회사 표준 폰트 및 템플릿 서식 준수율 100% 달성",
        "",
        "※ 상단 'Slide Stamp' 클릭 후 슬라이드 최상단 중앙에 스탬프가 나타나는지 확인하세요."
    ], bg_color=C_WHITE, border_color=C_BORDER, title_color=C_NAVY_DARK, font_size=9.2, radius=0.03)

    note_s6 = """[보안 스탬프 테스트]
Slide Stamp 프로시저는 슬라이드뿐만 아니라 슬라이드 마스터 및 커스텀 레이아웃까지 탐색하여 기존 스탬프를 정리하고 상단 중앙에 표준 스탬프를 재배치합니다."""
    set_notes(s6, note_s6)

    # -------------------------------------------------------------
    # SLIDE 7: [유첨] 분기별 세부 데이터 분석 (1/2)
    # -------------------------------------------------------------
    print("Building Slide 7: Korean Prefix Section 1...")
    s7 = pres.Slides.Add(7, ppLayoutBlank)
    add_header(s7, "[유첨] 분기별 세부 데이터 분석 (1/2)", "유첨_데이터분석", "Page Numbers > Section / Slide")

    add_card(s7, 20, 58, 920, 104, "국문 부록 접두어(유첨) 쪽번호 자동 부여 테스트", [
        "• 현재 이 슬라이드가 속한 Section 이름은 '유첨_데이터분석'입니다.",
        "• [Page No. : Section / Slide] 실행 시 이 섹션부터 연속 부록 묶음이 시작되어 [유첨1]이 부여됩니다.",
        "• 다음 유첨 슬라이드까지는 번호가 이어지며, 바로 뒤의 App_ 섹션은 별도 카운터로 다시 시작합니다.",
        "✅ Expected: 슬라이드 7=[유첨1], 슬라이드 8=[유첨2], 슬라이드 9=[App1]"
    ], bg_color=C_GREEN_LIGHT, border_color=C_GREEN_BORDER, title_color=C_GREEN, font_size=9.0, radius=0.025)

    add_card(s7, 20, 170, 445, 343, "Q1~Q4 제품 라인별 매출 분석", [
        "■ 분기별 매출 성장 추이",
        "• Q1: 1,120억원 (전년비 +8.4%)",
        "• Q2: 1,340억원 (전년비 +12.1%)",
        "• Q3: 1,450억원 (전년비 +15.3%)",
        "• Q4: 1,520억원 (전년비 +18.0%)",
        "",
        "■ 주요 제품군별 기여율",
        "• Enterprise Cloud Suite: 42.5%",
        "• Automation & AI Toolset: 31.2%",
        "• Maintenance & Consulting: 26.3%",
        "",
        "■ 시사점",
        "• 2026년 하반기 클라우드 전환 가속화에 따른 솔루션 매출 호조세 지속"
    ], bg_color=C_WHITE, border_color=C_BORDER, title_color=C_NAVY_DARK, font_size=9.2, radius=0.03)

    add_card(s7, 480, 170, 460, 343, "채널별 판매 비중 및 영업 이익률", [
        "■ 유통 채널별 점유율",
        "• 직판(Direct Sales): 58.0% (이익률 24.5%)",
        "• 전략 파트너사(Tier 1): 27.5% (이익률 18.2%)",
        "• 온라인 마켓플레이스: 14.5% (이익률 32.0%)",
        "",
        "■ 권역별 성장률",
        "• 국내 시장: 전년비 +9.8% 안정적 성장",
        "• 북미 시장: 전년비 +28.4% 가파른 확장세 기록",
        "• 동남아 시장: 신규 파트너십 체결로 +16.7% 성장",
        "",
        "※ Page No. : Section / Slide 버튼을 클릭하여 하단에 '유첨1'이 정확히 찍히는지 확인하세요."
    ], bg_color=C_WHITE, border_color=C_BORDER, title_color=C_NAVY_DARK, font_size=9.2, radius=0.03)

    note_s7 = """[연속 부록 규칙]
같은 종류의 유첨 또는 App_ 섹션이 인접하면 번호를 이어갑니다. 유첨과 App_이 맞닿으면 각각 1부터 시작합니다."""
    set_notes(s7, note_s7)

    # -------------------------------------------------------------
    # SLIDE 8: [유첨] 부서별 지표 세부 현황 (2/2) & 기존 쪽번호 감지
    # -------------------------------------------------------------
    print("Building Slide 8: Korean Prefix Section 2 & Manual Box...")
    s8 = pres.Slides.Add(8, ppLayoutBlank)
    add_header(s8, "[유첨] 부서별 지표 세부 현황 (2/2) & 수동 쪽번호 감지", "유첨_데이터분석", "Page Numbers > Section / Slide")

    add_card(s8, 20, 58, 920, 104, "수동 입력 쪽번호 텍스트박스 감지 및 정리 테스트", [
        "• 이 슬라이드 하단 중앙에는 사용자가 수동으로 직접 입력해 놓은 '유첨 2' 텍스트 상자가 배치되어 있습니다.",
        "• [Page No. : Section / Slide] 실행 시: 기존 번호 재생성 확인 후 '유첨2' 번호로 교체됩니다.",
        "• [Page No. : Clear] 실행 시에도 하단 중앙 10% 영역의 번호 상자를 인식하여 깔끔하게 일괄 삭제됩니다.",
        "✅ Expected: 수동 상자가 사라지고 PL_Section_PageNum 도형만 남음  ☐ Pass 기준: 중복 없이 '유첨2' 문구 1개만 존재"
    ], bg_color=C_AMBER_LIGHT, border_color=C_AMBER_BORDER, title_color=C_AMBER, font_size=9.0, radius=0.025)

    add_card(s8, 20, 170, 920, 323, "부서별 KPI 목표 달성률 현황", [
        "■ 경영지원본부: 98.4% (예산 집행률 최적화 및 인재 채용 목표 달성)",
        "■ 디지털혁신본부: 104.2% (사내 자동화 도구 조기 구축 및 파일럿 성공)",
        "■ 글로벌영업본부: 112.5% (북미/유럽 신규 엔터프라이즈 고객 유치 초과 달성)",
        "■ R&D연구소: 95.8% (차세대 특허 출원 12건 완료 및 기술 표준화 진행 중)",
        "",
        "■ 테스트 확인 안내",
        "• 이 슬라이드는 '유첨_데이터분석' 섹션의 2번째 슬라이드이므로 표준 번호 부여 시 '유첨2'가 됩니다.",
        "• 슬라이드 하단 중앙을 보시면 수동 입력된 가짜 쪽번호 상자가 위치해 있습니다."
    ], bg_color=C_WHITE, border_color=C_BORDER, title_color=C_NAVY_DARK, font_size=9.5, radius=0.03)

    # Manual Page Number Shape at bottom center
    manual_s8 = s8.Shapes.AddTextbox(msoTextOrientationHorizontal, 440, 508, 80, 22)
    manual_s8.Name = "Manual_Sample_PageNum_8"
    tr_m8 = manual_s8.TextFrame.TextRange
    tr_m8.Text = "유첨 2"
    tr_m8.Font.Name = "Arial Narrow"
    tr_m8.Font.Size = 10
    tr_m8.Font.Color.RGB = C_TEXT_MUTED
    tr_m8.ParagraphFormat.Alignment = ppAlignCenter

    note_s8 = """[수동 쪽번호 감지 테스트]
Mod04는 PL Tools 쪽번호 도형과 슬라이드 하단 10% 범위의 '유첨' 또는 'App' 계열 수동 텍스트박스를 감지하여 삭제/정리합니다."""
    set_notes(s8, note_s8)

    # -------------------------------------------------------------
    # SLIDE 9: [Appendix] 시스템 환경 및 아키텍처 (1/2)
    # -------------------------------------------------------------
    print("Building Slide 9: English Appendix Section 1...")
    s9 = pres.Slides.Add(9, ppLayoutBlank)
    add_header(s9, "[Appendix] 시스템 환경 및 아키텍처 (1/2)", "App_상세설정", "Page Numbers > Section / Slide")

    add_card(s9, 20, 58, 920, 104, "영문 부록 접두어(Appendix) 쪽번호 자동 부여 테스트", [
        "• 현재 이 슬라이드가 속한 구역(Section) 이름은 'App_상세설정'입니다 (대소문자 무관).",
        "• 앞의 유첨 섹션과 바로 인접해도 종류가 다르므로 [Page No. : Section / Slide] 실행 시 [App1]부터 시작합니다.",
        "• 연속된 App_ 섹션은 번호를 이어가고, 일반 섹션 또는 유첨 섹션이 나오면 다시 1부터 시작합니다.",
        "✅ Expected: 슬라이드 9=[App1], 슬라이드 10=[App2], 슬라이드 11=[App3]"
    ], bg_color=C_BLUE_LIGHT, border_color=C_BLUE_BORDER, title_color=C_BLUE, font_size=9.0, radius=0.025)

    card9_w = 296
    card9_h = 343
    add_card(s9, 20, 170, card9_w, card9_h, "1. UI Presentation Layer", [
        "■ RibbonX XML 2009/07",
        "• customUI 네임스페이스",
        "• Home 탭 'Send via Email', 'Export & Tools' 그룹 통합",
        "• Developer 탭 'PL Tools Settings', 'Update' 관리",
        "",
        "■ Dynamic Menu System",
        "• mnuSendViaNotes 실시간 빌드",
        "• 슬라이드 1·2·3 노트 동적 감지",
        "• 슬라이드 변경 시 실시간 라벨 갱신"
    ], bg_color=C_WHITE, border_color=C_BORDER, title_color=C_NAVY_DARK, font_size=9.2, radius=0.03)

    add_card(s9, 332, 170, card9_w, card9_h, "2. Execution & VBA Engine", [
        "■ COM Late Binding",
        "• Scripting.FileSystemObject",
        "• CDO.Configuration / Message",
        "• ADODB.Stream",
        "• MSXML2.DOMDocument",
        "",
        "■ RegEx & Performance",
        "• VBScript.RegExp 엔진",
        "• FreezeRedraw 화면 갱신 억제",
        "• 한글 UTF-8 인코딩 안전화"
    ], bg_color=C_WHITE, border_color=C_BORDER, title_color=C_NAVY_DARK, font_size=9.2, radius=0.03)

    add_card(s9, 644, 170, card9_w, card9_h, "3. Configuration & Security", [
        "■ User Registry (HKCU)",
        "• VBA GetSetting / SaveSetting",
        "• 사용자별 독립 설정 보장",
        "• 관리자 권한 불필요",
        "",
        "■ Security & Privacy",
        "• 안전한 파일명 정제 (PL_Sanitize)",
        "• 제목선 하단 삭제 전 자동 백업",
        "• 소스코드 내 민감정보 배제",
        "",
        "■ Developer 탭 추가 테스트",
        "• [Check for Updates] 클릭 → GitHub 릴리즈 버전 비교 후 SHA-256 검증 결과 팝업 확인"
    ], bg_color=C_WHITE, border_color=C_BORDER, title_color=C_NAVY_DARK, font_size=8.8, radius=0.03)

    note_s9 = """[Appendix 접두어 규칙]
섹션명이 'App'으로 시작하면 Standard 모드에서 'App. 1', 'App. 2' 형식으로 자동 번호가 부여됩니다."""
    set_notes(s9, note_s9)

    # -------------------------------------------------------------
    # SLIDE 10: 이미지 내보내기 & 쪽번호 일괄 정리 종합 테스트 (2/2)
    # -------------------------------------------------------------
    print("Building Slide 10: Export Images & Clear Numbers...")
    s10 = pres.Slides.Add(10, ppLayoutBlank)
    add_header(s10, "이미지 내보내기 & 쪽번호 일괄 정리 종합 테스트 (2/2)", "App_상세설정", "Export Images & Clear")

    card10_w = 296
    card10_h = 430
    add_card(s10, 20, 60, card10_w, card10_h, "1. 🖼️ 이미지 내보내기 (Export)", [
        "■ 슬라이드 범위 필터링 테스트",
        "• 리본 Slides 입력창에 범위 입력:",
        "  - 'All': 모든 보이는 슬라이드",
        "  - '1-3' 또는 '1~3': 1~3번 슬라이드",
        "    (하이픈/물결 둘 다 허용)",
        "  - '2,5,7': 지정 슬라이드만",
        "  - '5-1'(역순 범위): 자동 정렬",
        "    되어 1~5로 처리됨",
        "  - 'abc'나 '0' 입력: 경고 팝업",
        "    후 직전 값으로 자동 복원",
        "",
        "■ 해상도(Slide Width) 테스트",
        "• Settings > Slide Width에서",
        "  800 / 1000 / 1200 / 1400 px 선택",
        "",
        "■ 결과 확인",
        "• 'Export Images' 클릭 시",
        "  %USERPROFILE%\\Documents\\",
        "  PPT_ImageExport 폴더에 날짜별",
        "  고화질 PNG 파일로 저장됩니다.",
        "",
        "✅ Expected: 입력 범위와 동일한 개수의 PNG 생성",
        "☐ Pass 기준: 숨김 슬라이드(11번) 자동 제외 + 파일명 한글 보존"
    ], bg_color=C_WHITE, border_color=C_BORDER, title_color=C_NAVY_DARK, font_size=9.0, radius=0.03)

    add_card(s10, 332, 60, card10_w, card10_h, "2. ✉️ 이메일 직접 발송 (Send)", [
        "■ 원클릭 슬라이드 메일 전송",
        "• Developer 탭에서 SMTPServer,",
        "  EmailDomain 설정 확인",
        "• Home > [Send] 버튼 클릭 시",
        "  Slides 입력란의 슬라이드를",
        "  본인 이메일로 인라인 전송",
        "",
        "■ 옵션 반영 테스트",
        "• Settings > Draw image outline:",
        "  이미지 얇은 테두리 부여",
        "• Attach PPT file: PPT 파일 원본 첨부",
        "• High quality: PNG vs JPG 용량 선택",
        "• Slide Width: 800~1400px 반영",
        "",
        "⚠️ SMTP 미설정 환경에서는 전송이",
        "  실패할 수 있으니 UI/옵션 반영",
        "  여부만 확인해도 무방합니다.",
        "",
        "✅ Expected: 선택 옵션이 실제 전송",
        "  이미지·첨부에 그대로 반영",
        "☐ Pass 기준: PNG/JPG 용량 차이,",
        "  테두리 유무가 육안으로 구분됨"
    ], bg_color=C_WHITE, border_color=C_BORDER, title_color=C_NAVY_DARK, font_size=9.0, radius=0.03)

    add_card(s10, 644, 60, card10_w, card10_h, "3. 🧹 쪽번호 일괄 삭제 (Clear)", [
        "■ Page No. : Clear 테스트",
        "• Page Numbers > [Page No. : Clear] 버튼을 클릭하세요.",
        "",
        "■ 안전장치 및 삭제 로직",
        "• 실수로 인한 삭제 방지를 위해",
        "  실행 전 현재 파일을 자동 저장",
        "• 슬라이드 하단 10% 및 가로 중앙",
        "  15% 이내의 쪽번호 상자만 정확히",
        "  식별하여 일괄 제거합니다.",
        "",
        "※ 아래 중앙에 있는 테스트용 쪽번호 상자가 깔끔하게 지워지는지 확인하세요.",
        "",
        "✅ Expected: 실행 전 파일 자동 저장 후 하단 상자만 삭제",
        "☐ Pass 기준: 'App. 2' 상자 제거 + 본문 내용·서식은 그대로 유지"
    ], bg_color=C_WHITE, border_color=C_BORDER, title_color=C_NAVY_DARK, font_size=9.0, radius=0.03)

    # Manual Page Number Shape at bottom center
    manual_s10 = s10.Shapes.AddTextbox(msoTextOrientationHorizontal, 440, 508, 80, 22)
    manual_s10.Name = "Manual_Sample_PageNum_10"
    tr_m10 = manual_s10.TextFrame.TextRange
    tr_m10.Text = "App. 2"
    tr_m10.Font.Name = "Arial Narrow"
    tr_m10.Font.Size = 10
    tr_m10.Font.Color.RGB = C_TEXT_MUTED
    tr_m10.ParagraphFormat.Alignment = ppAlignCenter

    note_s10 = """[이미지 내보내기 & 쪽번호 삭제 종합 테스트]
1. Export Images: 입력된 번호 범위와 설정 너비로 PNG 저장
2. Page No. : Clear: 하단 중앙 쪽번호 텍스트박스 일괄 정리"""
    set_notes(s10, note_s10)

    # -------------------------------------------------------------
    # SLIDE 11: [숨김 슬라이드] 내보내기 제외 테스트
    # -------------------------------------------------------------
    print("Building Slide 11: Hidden Slide Test...")
    s11 = pres.Slides.Add(11, ppLayoutBlank)
    s11.SlideShowTransition.Hidden = msoTrue
    add_header(s11, "[숨김 슬라이드] 이미지 내보내기 / 이메일 발송 제외 테스트", "App_상세설정", "Hidden Slide Test")

    add_card(s11, 20, 68, 920, 255, "⚠️ 이 슬라이드는 '슬라이드 숨기기(Hidden)' 처리되어 있습니다", [
        "■ 숨김 슬라이드 필터링 검증 포인트",
        "",
        "1. 파워포인트 편집창 좌측 슬라이드 목록 썸네일에서 이 11번 슬라이드 번호에 취소선(/)이 표시됩니다.",
        "",
        "2. PL Tools의 [Export Images] 기능 실행 시:",
        "   - 슬라이드 범위에 'All' 또는 '1-11'을 입력하고 내보내기를 실행하더라도,",
        "   - 보이는 슬라이드(Visible Slides)만 처리되므로 이 11번 슬라이드는 이미지 파일로 생성되지 않아야 정상입니다.",
        "",
        "3. PL Tools의 [Send] 및 [Send via Notes] 이메일 발송 시:",
        "   - 이메일 본문에 삽입되는 인라인 이미지 목록에서도 이 숨김 슬라이드는 안전하게 제외됩니다.",
        "",
        "4. 검증 방법:",
        "   - Home > Export Images 실행 후 생성된 폴더 내 이미지 파일 목록에서 11번 슬라이드가 누락(제외)되어 있는지 확인하세요.",
        "",
        "✅ Expected: PPT_ImageExport 폴더 및 발송 메일 첨부 이미지 모두에서 11번 슬라이드 파일이 없음",
        "☐ Pass 기준: 'All' 입력 시 생성 파일 개수 = 전체 슬라이드 수 - 1 (숨김 슬라이드 자동 제외)"
    ], bg_color=C_RED_LIGHT, border_color=C_RED_BORDER, title_color=C_RED, font_size=9.6, radius=0.03)

    add_card(s11, 20, 335, 920, 165, "코드 안전장치 구현 상세 (Implementation Reference)", [
        "• Mod01_sendingEmail.bas (Line: ppt_ExportProcess):",
        "  If sld.SlideShowTransition.Hidden = msoFalse Then ... (보이는 슬라이드만 내보내기)",
        "",
        "• Mod03_ImgSave.bas (Line: ExportVisibleSlidesAsImages):",
        "  If sld.SlideShowTransition.Hidden = msoFalse Then ... (보이는 슬라이드만 PNG 저장)",
        "",
        "• 사용자 발표나 공유 시 숨겨둔 초안 슬라이드가 외부로 유출되는 것을 원천적으로 차단합니다."
    ], bg_color=C_SLATE_BG, border_color=C_BORDER, title_color=C_NAVY_DARK, font_size=9.8, radius=0.03)

    note_s11 = """[숨김 슬라이드 테스트]
sld.SlideShowTransition.Hidden = msoTrue 슬라이드는 ExportProcess에서 자동 필터링되어 이미지 생성 및 메일 첨부에서 제외됩니다."""
    set_notes(s11, note_s11)

    # -------------------------------------------------------------
    # SECTIONS SETUP
    # -------------------------------------------------------------
    print("Configuring PowerPoint Sections...")
    pres.SectionProperties.AddBeforeSlide(1, "01_기본기능")
    pres.SectionProperties.AddBeforeSlide(5, "02_서식및보안")
    pres.SectionProperties.AddBeforeSlide(7, "유첨_데이터분석")
    pres.SectionProperties.AddBeforeSlide(9, "App_상세설정")

    print(f"Total Sections created: {pres.SectionProperties.Count}")
    for s_idx in range(1, pres.SectionProperties.Count + 1):
        print(f"  Section {s_idx}: '{pres.SectionProperties.Name(s_idx)}' (First Slide: {pres.SectionProperties.FirstSlide(s_idx)}, Count: {pres.SectionProperties.SlidesCount(s_idx)})")

    # Save
    print(f"Saving presentation to: {target_path}")
    pres.SaveAs(target_path)
    pres.Close()
    ppt.Quit()
    print("Successfully built and saved release/샘플.pptx!")

if __name__ == "__main__":
    main()
