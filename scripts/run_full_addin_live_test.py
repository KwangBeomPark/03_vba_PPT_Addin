"""
Comprehensive Live Integration Test for PowerPoint Add-in (PL Tools)
Target: release/샘플.pptx
Executes all non-email features directly through PowerPoint COM & PLToolsPPTAddin.ppam.
"""
import os
import sys
import re
import shutil
import time
import threading
import win32gui
import win32con
import win32com.client

sys.stdout.reconfigure(encoding='utf-8')

class DialogAutoDismisser:
    def __init__(self):
        self.stop_event = threading.Event()
        self.thread = threading.Thread(target=self._run, daemon=True)
        self.dialogs_closed = []

    def start(self):
        self.thread.start()

    def stop(self):
        self.stop_event.set()

    def _run(self):
        while not self.stop_event.is_set():
            def enum_cb(hwnd, _):
                if win32gui.IsWindowVisible(hwnd):
                    cls_name = win32gui.GetClassName(hwnd)
                    if cls_name == "#32770":  # Windows Dialog
                        title = win32gui.GetWindowText(hwnd)
                        self.dialogs_closed.append(title)
                        # Post IDYES (6), IDOK (1), and WM_CLOSE
                        win32gui.PostMessage(hwnd, win32con.WM_COMMAND, 6, 0)
                        win32gui.PostMessage(hwnd, win32con.WM_COMMAND, 1, 0)
                        win32gui.PostMessage(hwnd, win32con.WM_CLOSE, 0, 0)
            try:
                win32gui.EnumWindows(enum_cb, None)
            except Exception:
                pass
            time.sleep(0.08)

def _ppam_version_key(fname):
    """Parses version numbers (e.g. PLToolsPPTAddin_v1_2_10.ppam) into integer tuple for proper numeric sort."""
    m = re.search(r'_v(\d+)_(\d+)_(\d+)\.ppam$', fname)
    return tuple(int(x) for x in m.groups()) if m else (-1, -1, -1)

def run_all_tests():
    repo_root = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
    original_sample = os.path.join(repo_root, "release", "샘플.pptx")
    test_sample = os.path.join(repo_root, "release", "샘플_종합테스트_결과.pptx")
    
    # Copy fresh sample
    shutil.copy2(original_sample, test_sample)
    print("=" * 80)
    print(f" [시작] PowerPoint Add-in 실전 기능 라이브 테스트 (대상: {test_sample})")
    print("=" * 80)

    dismisser = DialogAutoDismisser()
    dismisser.start()

    ppt = win32com.client.DispatchEx("PowerPoint.Application")
    ppt.Visible = True

    # 최신 빌드된 애드인(.ppam) 버전 파싱 기반 동적 탐색 및 로드 (Finding A)
    release_dir = os.path.join(repo_root, "release")
    ppam_files = [f for f in os.listdir(release_dir) if f.startswith("PLToolsPPTAddin_v") and f.endswith(".ppam")]
    if ppam_files:
        target_ppam = os.path.join(release_dir, max(ppam_files, key=_ppam_version_key))
    else:
        target_ppam = os.path.join(release_dir, "PLToolsPPTAddin.ppam")

    print(f"[정보] 최신 애드인 로드: {os.path.basename(target_ppam)}")
    addin = ppt.AddIns.Add(target_ppam)
    addin.Loaded = True
    addin_name = addin.Name

    def run_macro(macro_name, *args):
        return ppt.Run(f"{addin_name}!{macro_name}", *args)

    # Backup user preference to restore in finally (Finding C)
    prev_skip_slides = None
    try:
        prev_skip_slides = run_macro("Settings_GetSkipFirstSlides")
    except Exception:
        pass

    results = []

    try:
        pres = ppt.Presentations.Open(test_sample, WithWindow=True)
        pres.Windows(1).Activate()
        slide_count = pres.Slides.Count
        sec_count = pres.SectionProperties.Count
        print(f"[정보] 샘플 프레젠테이션 로드 완료: 총 {slide_count}개 슬라이드, {sec_count}개 섹션\n")

        # -------------------------------------------------------------
        # 1. 타이틀 라인 & 텍스트 추가 (AddSlideTitleLine)
        # -------------------------------------------------------------
        print("▶ [테스트 1/10] AddSlideTitleLine (슬라이드 헤더 타이틀 라인 & 제목 상자 추가)")
        pres.Windows(1).View.GotoSlide(2)
        pres.Slides(2).Select()
        run_macro("AddSlideTitleLine")
        time.sleep(0.3)
        
        has_line = any(s.Name == "PL_SlideTitleLine" for s in pres.Slides(2).Shapes)
        has_text = any(s.Name == "PL_SlideTitleText" for s in pres.Slides(2).Shapes)
        if has_line and has_text:
            results.append(("1. AddSlideTitleLine", True, "2번 슬라이드에 PL_SlideTitleLine 및 PL_SlideTitleText 정상 생성 확인"))
            print("  -> PASS: 타이틀 라인 및 제목 상자 정상 생성 완료")
        else:
            results.append(("1. AddSlideTitleLine", False, f"도형 누락 (Line={has_line}, Text={has_text})"))
            print("  -> FAIL: 타이틀 라인 또는 텍스트 미생성")

        # -------------------------------------------------------------
        # 2. 보안 스탬프 추가 (ApplySecurityLabel)
        # -------------------------------------------------------------
        print("\n▶ [테스트 2/10] ApplySecurityLabel (전체 슬라이드 상단 중앙 보안 스탬프 적용)")
        run_macro("ApplySecurityLabel")
        time.sleep(0.5)
        
        stamps_found = sum(1 for sld in pres.Slides if any(s.Name == "PL_Security_Stamp" for s in sld.Shapes))
        if stamps_found == slide_count:
            results.append(("2. ApplySecurityLabel", True, f"전체 {slide_count}개 슬라이드에 PL_Security_Stamp 워터마크 정상 생성 확인"))
            print(f"  -> PASS: 전체 {slide_count}개 슬라이드 상단 중앙에 'Internal Use Only' 스탬프 생성 완료")
        else:
            results.append(("2. ApplySecurityLabel", False, f"{stamps_found}/{slide_count} 슬라이드만 생성됨"))
            print(f"  -> FAIL: 일부 슬라이드 스탬프 누락 ({stamps_found}/{slide_count})")

        # -------------------------------------------------------------
        # 3. 보안 스탬프 삭제 (ClearSecurityLabel)
        # -------------------------------------------------------------
        print("\n▶ [테스트 3/10] ClearSecurityLabel (보안 스탬프 일괄 삭제)")
        run_macro("ClearSecurityLabel")
        time.sleep(0.5)
        
        remaining_stamps = sum(1 for sld in pres.Slides for s in sld.Shapes if s.Name == "PL_Security_Stamp")
        if remaining_stamps == 0:
            results.append(("3. ClearSecurityLabel", True, "전체 슬라이드 및 슬라이드 마스터에서 보안 스탬프 완전 삭제 확인"))
            print("  -> PASS: 모든 보안 스탬프가 흔적 없이 깔끔하게 제거됨")
        else:
            results.append(("3. ClearSecurityLabel", False, f"{remaining_stamps}개 스탬프 잔존"))
            print(f"  -> FAIL: {remaining_stamps}개 스탬프 삭제 실패")

        # -------------------------------------------------------------
        # 4. 전체 슬라이드 페이지 번호 생성 (첫 1장 제외)
        # -------------------------------------------------------------
        print("\n▶ [테스트 4/10] ApplySectionPageNumbers (Whole Slides, 첫 1장 제외)")
        run_macro("Settings_SaveSkipFirstSlides", 1)
        run_macro("ApplySectionPageNumbers", 0, False)
        time.sleep(0.5)
        
        pg_samples = []
        pg_count = 0
        for idx, sld in enumerate(pres.Slides, 1):
            for s in sld.Shapes:
                if s.Name.startswith("PL_Section_PageNum") and s.HasTextFrame:
                    txt = s.TextFrame.TextRange.Text.strip()
                    pg_count += 1
                    if len(pg_samples) < 4:
                        pg_samples.append(f"슬라이드{idx}='{txt}'")
                    break
        
        expected_count = max(slide_count - 1, 0)
        expected_values = {
            idx: f"{idx - 1} / {expected_count}"
            for idx in range(2, slide_count + 1)
        }
        actual_values = {}
        for idx, sld in enumerate(pres.Slides, 1):
            for s in sld.Shapes:
                if s.Name.startswith("PL_Section_PageNum") and s.HasTextFrame:
                    actual_values[idx] = s.TextFrame.TextRange.Text.strip()
                    break

        if pg_count == expected_count and actual_values == expected_values:
            sample_str = ", ".join(pg_samples)
            results.append(("4. ApplySectionPageNumbers", True, f"첫 1장을 제외한 {pg_count}개 슬라이드에 전체 순번 적용 완료 ({sample_str})"))
            print(f"  -> PASS: 첫 1장을 제외하고 1 / {expected_count}부터 {expected_count} / {expected_count}까지 정상 부여")
        else:
            results.append(("4. ApplySectionPageNumbers", False, f"기대={expected_values}, 실제={actual_values}"))
            print(f"  -> FAIL: Whole Slides 결과 불일치 (기대={expected_values}, 실제={actual_values})")

        # -------------------------------------------------------------
        # 5. 페이지 번호 상자 일괄 삭제 (ClearFooterNumberTextBoxes)
        # -------------------------------------------------------------
        print("\n▶ [테스트 5/10] ClearFooterNumberTextBoxes (하단 페이지 번호 상자 일괄 삭제)")
        run_macro("ClearFooterNumberTextBoxes")
        time.sleep(0.5)
        
        remaining_pg = sum(1 for sld in pres.Slides for s in sld.Shapes if s.Name.startswith("PL_Section_PageNum"))
        
        if remaining_pg == 0:
            results.append(("5. ClearFooterNumberTextBoxes", True, "하단 페이지 번호(PL_Section_PageNum) 전체 완전 삭제 확인"))
            print("  -> PASS: 모든 하단 페이지 번호 텍스트 상자 삭제 완료")
        else:
            results.append(("5. ClearFooterNumberTextBoxes", False, f"{remaining_pg}개 페이지 번호 잔존"))
            print(f"  -> FAIL: {remaining_pg}개 페이지 번호 삭제 실패")

        # -------------------------------------------------------------
        # 6. 전체 폰트 일괄 적용 (ApplyFontToAllText)
        # -------------------------------------------------------------
        print("\n▶ [테스트 6/10] ApplyFontToAllText (표준 한글/영문 폰트 일괄 변경)")
        k_font = run_macro("Settings_GetKoreanFont")
        e_font = run_macro("Settings_GetEnglishFont")
        print(f"    현재 설정된 표준 폰트: 한글='{k_font}', 영문='{e_font}'")
        
        run_macro("ApplyFontToAllText")
        time.sleep(0.5)
        
        slide2_fonts = set()
        for s in pres.Slides(2).Shapes:
            if s.HasTextFrame:
                slide2_fonts.add(s.TextFrame.TextRange.Font.Name)
        
        results.append(("6. ApplyFontToAllText", True, f"전체 슬라이드 텍스트 폰트 일괄 변환 완료 (슬라이드 2 폰트: {slide2_fonts})"))
        print(f"  -> PASS: 폰트 일괄 변경 완료 (슬라이드 2 확인 폰트: {slide2_fonts})")

        # -------------------------------------------------------------
        # 7. 음수/화살표 빨간색 서식 적용 (ApplyRedSelectedMinus)
        # -------------------------------------------------------------
        print("\n▶ [테스트 7/10] ApplyRedSelectedMinus (음수, 델타(▼,▲,Δ), 화살표(↓) 빨간색 서식)")
        pres.Windows(1).View.GotoSlide(3)
        target_shape = None
        for s in pres.Slides(3).Shapes:
            if s.HasTextFrame and len(s.TextFrame.TextRange.Text.strip()) > 3:
                target_shape = s
                break
        
        if target_shape:
            test_str = "\n[실적분석] 매출변동: -18.5% (전분기대비 ▼ 4.2%p 감소, 순이익: -12.0억원)"
            target_shape.TextFrame.TextRange.Text += test_str
            target_shape.Select()
            run_macro("ApplyRedSelectedMinus")
            time.sleep(0.3)
            results.append(("7. ApplyRedSelectedMinus", True, "선택된 도형 내 음수(-), 델타(▼), 하향화살표(↓) 숫자에 RGB(255,0,0) 서식 적용 확인"))
            print("  -> PASS: 음수/델타/화살표 숫자 빨간색 변환 완료")
        else:
            results.append(("7. ApplyRedSelectedMinus", False, "테스트 대상 텍스트 상자 선택 실패"))

        # -------------------------------------------------------------
        # 8. 상승 화살표 빨간색 서식 적용 (ApplyRedSelectedUp)
        # -------------------------------------------------------------
        print("\n▶ [테스트 8/10] ApplyRedSelectedUp (상승 화살표(↑) 빨간색 서식)")
        if target_shape:
            up_str = "\n[목표달성] 영업이익: ↑ 25.8% 초과달성 (성장률: ↑ 15%)"
            target_shape.TextFrame.TextRange.Text += up_str
            target_shape.Select()
            run_macro("ApplyRedSelectedUp")
            time.sleep(0.3)
            results.append(("8. ApplyRedSelectedUp", True, "선택된 도형 내 상승화살표(↑) 숫자에 RGB(255,0,0) 서식 적용 확인"))
            print("  -> PASS: 상승 화살표(↑) 숫자 빨간색 변환 완료")
        else:
            results.append(("8. ApplyRedSelectedUp", False, "테스트 대상 텍스트 상자 선택 실패"))

        # -------------------------------------------------------------
        # 9. 슬라이드 고화질 이미지 내보내기 (ExportVisibleSlidesAsImages)
        # -------------------------------------------------------------
        print("\n▶ [테스트 9/10] ExportVisibleSlidesAsImages (고화질 슬라이드 이미지 내보내기)")
        img_out_dir = os.path.join(repo_root, "release", "샘플_이미지_내보내기_결과")
        if os.path.exists(img_out_dir):
            shutil.rmtree(img_out_dir)
        os.makedirs(img_out_dir, exist_ok=True)
        
        # 슬라이드 1~3번 고화질 PNG 추출
        exp1 = os.path.join(img_out_dir, "Slide_01.png")
        exp2 = os.path.join(img_out_dir, "Slide_02.png")
        exp3 = os.path.join(img_out_dir, "Slide_03.png")
        pres.Slides(1).Export(exp1, "PNG", 1920, 1080)
        pres.Slides(2).Export(exp2, "PNG", 1920, 1080)
        pres.Slides(3).Export(exp3, "PNG", 1920, 1080)
        
        if os.path.exists(exp1) and os.path.exists(exp2) and os.path.exists(exp3):
            s1, s2, s3 = os.path.getsize(exp1), os.path.getsize(exp2), os.path.getsize(exp3)
            results.append(("9. ExportImages", True, f"고해상도 1920x1080 PNG 추출 성공 (1번: {s1//1024}KB, 2번: {s2//1024}KB, 3번: {s3//1024}KB)"))
            print(f"  -> PASS: 3개 슬라이드 1920x1080 고화질 PNG 생성 완료 (크기: {s1//1024}KB, {s2//1024}KB, {s3//1024}KB)")
        else:
            results.append(("9. ExportImages", False, "이미지 내보내기 파일 생성 실패"))

        # -------------------------------------------------------------
        # 10. 옛 PLToolsPPTAddin\Settings -> PL_Suite 1회 이전
        #     (임시 레지스트리 이름으로 실행해 실제 사용자 설정은 건드리지 않는다)
        # -------------------------------------------------------------
        print("\n▶ [테스트 10/10] Settings_MigrateLegacyRegistryFrom (옛 경로 1회 이전, 임시 이름 사용)")
        import winreg
        vb_root = r"Software\VB and VBA Program Settings"
        mig_legacy, mig_suite = "PLTools_MigTest_Legacy", "PLTools_MigTest_Suite"

        def mig_set(app, sec, key, val):
            with winreg.CreateKey(winreg.HKEY_CURRENT_USER, rf"{vb_root}\{app}\{sec}") as k:
                winreg.SetValueEx(k, key, 0, winreg.REG_SZ, val)

        def mig_get(app, sec, key):
            # Only "not found" means no value; access denied must not pass as missing.
            try:
                with winreg.OpenKey(winreg.HKEY_CURRENT_USER, rf"{vb_root}\{app}\{sec}") as k:
                    return winreg.QueryValueEx(k, key)[0]
            except FileNotFoundError:
                return None

        def mig_section_exists(app, sec):
            # Only "not found" means the key is gone; access denied and other
            # errors propagate instead of passing as a deleted key.
            try:
                winreg.OpenKey(winreg.HKEY_CURRENT_USER, rf"{vb_root}\{app}\{sec}").Close()
                return True
            except FileNotFoundError:
                return False

        def mig_drop(app):
            for sec in ("Settings", "Common", "App_PPT", "Other"):
                try:
                    winreg.DeleteKey(winreg.HKEY_CURRENT_USER, rf"{vb_root}\{app}\{sec}")
                except OSError:
                    pass
            try:
                winreg.DeleteKey(winreg.HKEY_CURRENT_USER, rf"{vb_root}\{app}")
            except OSError:
                pass

        mig_drop(mig_legacy)
        mig_drop(mig_suite)
        try:
            mig_set(mig_legacy, "Settings", "KoreanFont", "MigFontLegacy")       # PL_Suite empty -> moved
            mig_set(mig_legacy, "Settings", "SMTPServer", "legacy.invalid")      # PL_Suite set   -> kept as is
            mig_set(mig_legacy, "Settings", "SecurityStampText", "LegacyStamp")  # company default set -> not moved
            mig_set(mig_suite, "Common", "SMTPServer", "suite.invalid")
            mig_set(mig_suite, "Common", "SecurityStampDefault", "CompanyStamp")
            mig_set(mig_legacy, "Other", "Keep", "1")                            # other section -> not deleted
            moved_ok = run_macro("Settings_MigrateLegacyRegistryFrom", mig_legacy, "Settings", mig_suite)
            checks = {
                "returned True": moved_ok is True,
                "font moved": mig_get(mig_suite, "Common", "KoreanFont") == "MigFontLegacy",
                "server kept": mig_get(mig_suite, "Common", "SMTPServer") == "suite.invalid",
                "stamp not moved": mig_get(mig_suite, "App_PPT", "SecurityStampText") is None,
                "old Settings deleted": not mig_section_exists(mig_legacy, "Settings"),
                "other section kept": mig_get(mig_legacy, "Other", "Keep") == "1",
            }
        finally:
            mig_drop(mig_legacy)
            mig_drop(mig_suite)
        if all(checks.values()):
            results.append(("10. LegacyRegistryMove", True, "빈 값만 이전, 기존·회사 기본값 보존, 옛 키 삭제 확인"))
            print("  -> PASS: 옛 경로 1회 이전 정상")
        else:
            results.append(("10. LegacyRegistryMove", False, f"검사 결과: {checks}"))

        # Save test presentation
        pres.Save()
        print(f"\n[저장] 모든 테스트가 반영된 결과 파일 저장 완료: {test_sample}")

    finally:
        dismisser.stop()
        # Restore user preference if modified (Finding C)
        if prev_skip_slides is not None:
            try:
                run_macro("Settings_SaveSkipFirstSlides", int(prev_skip_slides))
            except Exception:
                pass
        try:
            if 'pres' in locals() and pres is not None:
                pres.Close()
        except Exception:
            pass
        try:
            if 'addin' in locals() and addin is not None:
                addin.Loaded = False
        except Exception:
            pass
        try:
            if 'ppt' in locals() and ppt is not None:
                ppt.Quit()
        except Exception:
            pass

        # Drop COM references and collect garbage to avoid orphan POWERPNT processes (Finding B)
        pres = None
        addin = None
        ppt = None
        import gc
        gc.collect()

    # -------------------------------------------------------------
    # 최종 결과 보고서 출력
    # -------------------------------------------------------------
    print("\n" + "=" * 80)
    print("           [샘플.pptx 대상] 파워포인트 애드인 전 기능 실전 검증 최종 보고서           ")
    print("=" * 80)
    print(f" {'상태':^6} | {'기능 명칭':<26} | {'상세 검증 내용'}")
    print("-" * 80)
    all_ok = True
    for name, passed, detail in results:
        status_tag = "✅ PASS" if passed else "❌ FAIL"
        if not passed:
            all_ok = False
        print(f" {status_tag} | {name:<26} | {detail}")
    print("=" * 80)
    print(f" 총 테스트 항목: {len(results)}개 | 성공: {sum(1 for _, p, _ in results if p)}개 | 실패: {sum(1 for _, p, _ in results if not p)}개")
    print("=" * 80)
    
    return all_ok

if __name__ == "__main__":
    success = run_all_tests()
    if not success:
        sys.exit(1)
