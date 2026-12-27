# PPT Ribbon Add-in 코드 지도

이 문서는 현재 프로젝트의 구조, 주요 코드 위치, 설정값, 보안 주의사항을 정리한 단일 기준 문서다.

## 1. 프로젝트 목적
- Microsoft PowerPoint 리본에 `PL Tools` 기능을 추가하는 VBA/RibbonX 기반 애드인 소스다.
- 주요 기능은 슬라이드 이미지 이메일 전송, 원본 PPT 첨부, 보이는 슬라이드 PNG 저장, 한글/영문 폰트 일괄 적용, 제목선·스탬프·쪽번호, 매뉴얼용 번호표와 설명 상자, 표 선 정리, 글상자 합치기·나누기다.
- 공개 GitHub 업로드 기준으로 소스와 문서만 포함하며, 실제 업무 PPT/애드인 바이너리/내보낸 이미지는 포함하지 않는다.

## 2. 사용 기술과 실행 환경
- Microsoft PowerPoint VBA
- Office RibbonX XML (`customUI` 2009/07 네임스페이스)
- Windows 사용자별 Registry 설정: VBA `SaveSetting` / `GetSetting`
- late binding COM 객체: `Scripting.FileSystemObject`, `CDO.Configuration`, `CDO.Message`, `ADODB.Stream`, `MSXML2.DOMDocument`
- 기본 환경: Windows PC + PowerPoint. 관리자 권한이나 특정 네트워크 연결을 전제로 하지 않는다.

## 3. 폴더 구조

```text
03_vba_PPT_Addin/
  .gitignore
  LICENSE
  README.md / README.ko.md / README.pl.md
  assets/
    icons/PLToolsPPTAddin.ico   (설치 파일 아이콘, scripts/make_installer_icon.py로 생성)
    manual.ko/en/pl.png         (전체 버튼 안내 그림)
    pltools-demo.ko/en/pl.gif   (자막 시연 영상)
    ppt_addin_infographic.svg
  docs/
    CODE_MAP.md                 (이 문서)
    manual/PLTools_Manual.ko/en/pl.pptx, .png   (2장 매뉴얼과 1쪽 그림)
    excel-vba-installer.md
    release-process.md
  installer/
    setup.iss                   (Inno Setup 사용자별 설치 파일)
  release/                      (로컬 빌드 산출물, 저장소에 넣지 않음. 서명본은 GitHub Releases)
  scripts/
    Build-Addin.ps1, Package-SignedAddin.ps1, Build-Installer.ps1
    Register-Addin.ps1, List-Addins.ps1, Install-KoreanLanguagePack.ps1
    Test-StaticChecks.ps1, Test-Icons.ps1, Test-ReleasePackaging.ps1
    Build-TestDeck.py, make_installer_icon.py
    test_*_live.py, run_full_addin_live_test.py, test_ribbon_and_msgbox.py
  src/
    ribbon/ribbonManu.xml
    vba/Mod00_Common.bas ... Mod11_TextBoxes.bas, Mod_RibbonState.bas, Cls_AppEvents.cls
```

## 4. 주요 파일 역할
- `src/ribbon/ribbonManu.xml`: PowerPoint에 PL Tools 탭을 만들고 Home 탭(새 버전 버튼만)과 Developer 탭에 리본 UI를 추가하고 VBA 콜백을 연결한다.
- `src/vba/Mod00_Common.bas`: 공용 헬퍼(기본 제목/본문, 확장자 제거, 유니코드 보존 파일명 정제, 진행/결과 피드백, 실행 취소 단위 분리, ESC 취소 감지(`PL_IsCancelRequested`), HTML 인코딩, Boolean 파서, ScreenUpdating 토글, Win32 유니코드 `PL_MsgBox`)를 제공한다. PowerPoint에는 `Application.StatusBar`가 없으므로 `PL_UpdateStatusBar`/`PL_ClearStatusBar`/`PL_ReportResult`는 리본 `lblToolStatus` 라벨을 갱신한다. `Application.ScreenUpdating`도 PowerPoint에는 없어 `PL_SetScreenUpdating`은 사실상 동작하지 않는다(대량 서식 속도는 `PL_FreezeRedraw`가 담당).
- `src/vba/Mod07_NotesEmail.bas`: Slide 1·2·3 노트의 `[PL_TOOLS_EMAIL]` 구조화 블록(`[Mail]`, `[TO]`, `[SUBJECT]`, `[BODY]` 등 태그 기반 및 `Key = Value` 호환)을 읽고/파싱/생성하여 이메일을 전송하며, 리본 레이블 동적 생성 함수를 제공한다. 리본 레이블은 가독성을 위해 `N. [프로필명]` 형태로 축소 표시된다.
- `src/vba/Mod_RibbonState.bas`: 리본 콜백, 전역 UI 상태, 설정값 로드/무효화, `Update` 그룹의 버전 표기(`GetLabel_UpdateGroup`), 버튼 실행 라우팅을 담당한다.
- `src/vba/Cls_AppEvents.cls`: 클래스 모듈. `Public WithEvents App As Application`으로 선택 변경·창 활성화·프레젠테이션 열기·새로 만들기 때 `Update_PollBackgroundCheck`를 불러, 백그라운드 업데이트 확인 답을 PL Tools 클릭 없이 업데이트 버튼에 반영한다. 확인이 진행 중이 아니면 바로 끝난다. `Build-Addin.ps1`과 `Test-StaticChecks.ps1`은 `.bas`와 `.cls`를 함께 읽는다.
- `src/vba/Mod01_sendingEmail.bas`: 보이는 슬라이드를 PNG로 내보내고 CID inline HTML 이메일로 전송한다.
- `src/vba/Mod02_Font.bas`: 현재 프레젠테이션의 텍스트, 표, 그룹 내부 텍스트에 설정 폰트를 적용하고, 선택된 글상자/도형/표 내의 수치에 조건부 색상 서식을 적용한다. 대량 루프 시 ESC 취소 방어가 적용된다.
- `src/vba/Mod03_ImgSave.bas`: 보이는 슬라이드를 실행별 고유 하위 폴더(`Documents\PPT_ImageExport`)에 한글 파일명을 보존하여 PNG로 저장한다. 슬라이드 번호 및 너비 설정을 연동하며 ESC 취소 방어가 적용된다. `Copy Slide`는 현재 슬라이드를 `Settings`의 Slide Width(`g_lWidth`, 기본 1000px)와 PNG/JPG 설정에 맞춘 임시 그림 파일로 내보낸 뒤 GDI+와 Win32 클립보드 API로 `CF_BITMAP`과 등록 형식 `PNG`를 함께 올리고 임시 파일을 삭제한다.
- `src/vba/Mod04_Template.bas`: 슬라이드 제목선(설정된 Top/Weight/Color/Size 반영), 사용자 설정 보안 라벨(`Internal Use Only` 등) 스탬프, Whole Slides 및 Section / Slide 페이지 번호 도형 추가/업데이트, 하단 중앙 번호 텍스트박스 정리와 스마트 스코프(선택 슬라이드 또는 전체 슬라이드) 및 동적 기준선 기반 제목선 아래 콘텐츠 정리를 담당한다. 모든 대량 루프에 ESC 취소 방어가 적용된다.
- `src/vba/Mod05_Settings.bas`: `PL_Suite\App_PPT` 레지스트리 기반 설정 저장/조회(폰트, SMTP, 도메인, 보안스탬프, 쪽번호 앞 N장 제외, 템플릿 구분선 Top/Weight/Color/FontSize 등)와 옛 `PLToolsPPTAddin\Settings` 값의 1회 이전(`Settings_MigrateLegacyRegistry`)을 담당한다.
- `src/vba/Mod06_AutoConfig.bas`: 최초 로드 시 민감하지 않은 기본값(폰트, 포트 및 템플릿 구분선 기본값 `cAUTO_DIVIDER_*`)을 중앙 집중화하여 관리한다. SMTP 서버와 수신자 이메일은 자동 생성하지 않는다.
- `src/vba/Mod08_Update.bas`: 공개 GitHub 릴리즈 채널을 조회하여 최신 버전을 비교하고, SHA-256 해시를 검증하여 안전하게 다운로드한다(수동 `Check for Updates`는 동기 요청). 리본 로드 시 날짜 기준 하루 1회(`Int(Now) > Int(lastCheck)`) 비동기 요청을 보내고, 모든 리본 콜백이 호출하는 `EnsureInitialized`에서 `WaitForResponse(0)`로 응답을 확인해 새 버전 배지를 갱신한다. 백그라운드 확인은 다운로드·대화상자를 절대 띄우지 않는다.
- `src/vba/Mod09_Adjust.bas`: `Adjust` 그룹의 `Line - / +`(0.1줄 또는 1pt). 모든 값을 읽어 둔 뒤 절대값으로 쓴다(차이 유지, 병합 셀 중복 적용 방지). 하나라도 최솟값이면 아무것도 바꾸지 않는다. 맞춤·간격 버튼은 PowerPoint 기본 명령(`idMso`)이라 코드가 없다. 선택한 도형은 `Mod00_Common.bas`의 `PL_SelectedShapes`(그룹 안에서 고른 도형은 그 도형만), 표의 셀은 `PL_HasSelectedCells`로 가린다(셀 여러 개 선택은 글자 선택이 아니라 도형 선택으로 온다).
- `src/vba/Mod10_Table.bas`: `Table Lines`(`FormatTableLines`). 표 스타일 `No Style, No Grid`를 `SaveFormatting=False`로 적용해 스타일·수동 선과 배경을 한 번에 지운 뒤 머리글 위아래와 맨 아래 선만 긋는다. `ApplyStyle`은 `SaveFormatting` 값과 상관없이 글자의 글꼴 이름(영문·한글·복합)과 기울임을 지우므로 조각별로 적어 두었다가 바뀐 것만 되돌린다(`FontParts`, `RestoreFonts`, 1.7.1). 한계: 영문 테마 글꼴은 실제 이름으로만 읽혀서, 테마 제목 글꼴은 이름으로 돌아오고(테마 연결이 끊김) 테마 본문 글꼴과 같은 이름을 직접 고른 글자는 테마를 따라가게 된다. 보이는 모양은 같다. 그 사이 늘어난 행 높이는 PowerPoint가 스스로 되돌린다. 머리글 줄 수(`HeaderRowCount`)는 바꾸기 전에 읽는다. 병합 셀은 각 칸의 `Cell.Shape`가 병합 영역 전체의 위치를 돌려주는 것으로 알아낸다(`Cell.Merged`는 오류가 났다). 배경이 있던 셀에서 읽히던 글자가 배경 제거로 안 보이게 되면 색을 바꾼다(`ReadableParts`, `ColorBehind`).
- `src/vba/Mod11_TextBoxes.bas`: `Merge Text`(`MergeTextBoxes`), `Split Text`(`SplitTextBoxes`). 나누기는 상자를 복제해 자기 부분만 남기므로 서식이 모두 남는다. 합치기는 클립보드를 쓰지 않으려고 `CopyFont`·`CopyParagraphFormat`이 서식을 하나씩 옮긴다. 상자에 맞춰 줄어든 글자는 보이는 크기와 줄 간격으로 굳힌다(`StopShrinkingText`).
- `assets/manual.ko/en/pl.png`: README 기능별 가이드 첫머리의 전체 버튼 안내 그림이다. 실제 PL Tools 탭 화면을 담고 있으므로 리본 구성이 바뀌면 다시 만든다.
- `assets/pltools-demo.ko/en/pl.gif`, `docs/manual/PLTools_Manual.ko/en/pl.pptx`·`.png`: 1.7.1 화면을 녹화한 자막 시연과, 그 영상을 넣은 2장 매뉴얼(1쪽 요약, 2쪽 영상)이다. 세 README 맨 위에서 연결한다. 시연에 나오는 버튼의 모양이나 결과가 바뀌면 세 언어를 함께 다시 만든다. 영상이 파일에 들어 있으므로 GIF만 바꾸면 매뉴얼에는 옛 영상이 남는다.
- `scripts/Build-Addin.ps1`: PowerPoint VBA 프로젝트 모듈 import 및 버전형 바이너리(`.ppam`/`.pptm`) 패키징 스크립트다. (VBA 컴파일은 PowerPoint 내 Debug > Compile VBAProject 수동 작업 필요)
- `scripts/Package-SignedAddin.ps1`: `-StageOnly`는 기존 배포 파일을 보존하며 `build/`의 고유 디렉터리에 사전 변환한다. `-PackageOnly`는 최종 PPAM 경로와 실제 Office 검증을 확인한 최종 SHA-256을 명시해야 하며, PPAM·버전별 매니페스트·체크섬 세 파일을 준비한다. 서명 파트 존재 검사와 실제 Office 서명 검증을 구분하고 기존 공식 파일 교체·설치는 금지한다. `scripts/Test-ReleasePackaging.ps1`은 격리된 중립 ZIP fixture로 배포 보호를 검증한다.
- `scripts/Register-Addin.ps1`: 빌드된 최신 버전 애드인을 현재 사용자 환경에 등록/활성화한다. PowerPoint는 종료 시 메모리 상태로 추가 기능 레지스트리 키를 다시 쓰므로, 자동 로드는 개체 모델의 `AddIn.AutoLoad`로 설정하고 다른 PL Tools 버전의 `AutoLoad`는 끈다(레지스트리 직접 쓰기만으로는 이전 버전이 계속 로드됨).
- `scripts/Test-StaticChecks.ps1`: RibbonX XML·콜백 연결·안전장치의 정적 검사를 수행한다. `imageMso` 중복, KeyTip 누락/형식/범위 내 접두어 충돌, 명령별 `PL_BeginUndoEntry` 호출 위치(첫 변경 이전), 결과 피드백, 백그라운드 업데이트 확인의 비동기·무다운로드·레지스트리 미사용도 검사한다.
- `scripts/Test-Icons.ps1`: 리본 XML과 동적 메뉴의 모든 `imageMso`가 실제 Office 아이콘인지 PowerPoint `GetImageMso`로 확인한다(`E_INVALIDARG` = 없는 이름). 잘못된 이름은 오류 없이 빈 아이콘으로 표시되므로 이 검사로만 잡힌다.
- `scripts/test_adjust_tools_live.py`: PL Tools 탭에 Office가 실제 할당한 KeyTip을 UI Automation `AccessKey`로 읽어 XML과 비교하고(1.7.0에서 `Test-RibbonKeytips.ps1`을 대신함. 설치하지 않은 빌드도 확인할 수 있음), 새 버튼을 실제 리본에서 눌러 줄간격, 번호 다시 매기기, 끼워 넣기를 검증한다. 키 입력은 보내지 않는다. Office가 그룹에 붙이는 `Z1`~`Z5`는 비교에서 뺀다.
- `scripts/test_table_text_live.py`: `Table Lines`, `Merge Text`, `Split Text`를 실제 리본에서 눌러 선·배경·머리글, 합친 순서와 서식, 나눈 뒤 글자 위치(0.6pt 이내), 실행 취소 1회, 거절 조건을 검증한다. 표 설정값은 애드인을 통해 읽고 되돌린다(앱 안에서 실행한 Python은 HKCU의 사본을 본다).
- `scripts/test_ux_features_live.py`: 결과 라벨 문구, 실행 취소 1회 복구, 슬라이드 PNG 클립보드 형식, 업데이트 버튼 라벨(캐시/비활성/시작 시 비동기 확인)를 라이브 검증한다. `--keys`는 PowerPoint를 앞으로 가져와 키를 보내므로 사용자가 PC를 쓰지 않을 때만 사용한다. 대화상자 자동 닫기는 `POWERPNT.EXE` 소유 창에만 적용한다.
- `scripts/Build-TestDeck.py`: 공식 11슬라이드 4섹션 품질 검증용 프레젠테이션(실행 시 임시 생성)을 자동 빌드한다.
- `scripts/test_page_numbers_live.py`: 설치된 추가 기능을 PowerPoint에서 직접 호출해 첫 N장 제외, 일반 섹션, 분리·연속 부록 구간, Whole Slides 재계산을 검증한다.
- `scripts/run_full_addin_live_test.py`: 샘플 덱을 대상으로 전체 비-이메일 기능(제목선, 스탬프, 쪽번호, 폰트, 수치색상, 이미지 내보내기, 레지스트리 동기화)을 원클릭으로 일괄 자동 검증한다. 저장소에 없는 `release\샘플.pptx`가 있어야 돌아간다.

## 5. 핵심 전역 변수와 상수
- `src/vba/Mod_RibbonState.bas` 전역: `g_Ribbon`, `g_bOutline`, `g_bHighQuality`(True=PNG/False=JPG), `g_sSlideNumbers`(`All`/`1-5`/`1,3,5`), `g_sEmailSubject`, `g_lWidth`, `g_sKoreanFont`, `g_sEnglishFont`, `g_sSMTPServer`, `g_lSMTPPort`, `g_sEmailDomain`, `g_bAttachPPT`; 모듈 내부 `bInitialized`
- `src/vba/Mod05_Settings.bas` 상단 상수: 앱명 `PL_Suite`(`cAPP_SUITE`), 섹션 `App_PPT`(`cSEC_APP_PPT`), 한 번만 읽는 옛 위치(`cSEC_COMMON`, `cAPP_NAME_LEGACY`), Registry key 이름(`cKEY_*`)
- `src/vba/Mod06_AutoConfig.bas` 상단 상수: 모든 기본값(`cAUTO_*`: 폰트, SMTP, 도메인, 구분선, 제목 크기, 강조색, 쪽번호 형식, 스탬프 색, 번호표, 표 선)이 중앙 집중화되어 관리된다. 공개 저장소 기준으로 SMTP 서버와 이메일 도메인 기본값은 빈 값이다.
- `src/vba/Mod00_Common.bas` 상단 상수: 슬라이드 번호 입력 상한과 Notes `SlideWidth` 허용 범위(320~4096)를 공용 파서에서 강제한다.
- `src/vba/Mod04_Template.bas` 상단 상수: 재실행 시 기존 도형을 찾기 위한 도형 이름 상수. 섹션별 페이지 번호 삭제 대상은 도형 이름 `PL_Section_PageNum`과 일치하는 도형으로 제한한다.

## 6. 주요 기능별 코드 위치
(프로시저 이름 기준. 라인 번호는 수정마다 어긋나므로 기재하지 않는다.)
- 리본 초기화: `Mod_RibbonState.bas`의 `Ribbon_onLoad`, `EnsureInitialized`
- 설정 로드/화면 갱신: `Mod_RibbonState.bas`의 `LoadSettingsGlobals`, `InvalidateSettingsControls`
- 이메일 전송 실행: `Mod_RibbonState.bas`의 `OnAction_SendSlides`, `Mod01_sendingEmail.bas`의 `ppt_MainEngine`
- 슬라이드 이미지 추출: `Mod01_sendingEmail.bas`의 `ppt_ExportProcess`
- CID 이메일 생성/전송: `Mod01_sendingEmail.bas`의 `mail_SendCidEmail` (To/Cc 헤더 설정 포함)
- 노트 기반 이메일 전송: `Mod07_NotesEmail.bas`의 `NotesEmail_ProcessAndSend`, `NotesEmail_BuildSendViaNotesMenu`, `NotesEmail_GetDynamicLabel`
- 한글 제목 인코딩: `Mod01_sendingEmail.bas`의 `EncodeSubjectUTF8`
- 공용 파일명 정제 / 진행·결과 피드백 / ESC 취소 감지: `Mod00_Common.bas`의 `PL_SanitizeFileName`, `PL_UpdateStatusBar`, `PL_ClearStatusBar`, `PL_ReportResult`, `PL_IsCancelRequested` → `Mod_RibbonState.bas`의 `RibbonState_SetToolStatus`, `RibbonState_ClearProgressStatus`, `RibbonState_GetToolStatus`. 진행 문구는 명령 종료 시 지워지고 결과 문구는 다음 명령 시작(`BeginCommand`)까지 유지된다. 라벨 문구는 표식·시각 포함 `cMAX_STATUS_LEN`(25자) 이내로 자르고 진행 갱신은 0.3초 간격으로 제한한다.
- 마우스 위치: `Mod00_Common.bas`의 `PL_GetCursorScreenPos`. Office는 매크로를 시스템 DPI 인식으로 돌려 배율이 다른 모니터에서 `GetCursorPos`가 환산된 값을 주므로, 읽는 동안만 스레드를 PowerPoint 창의 DPI 인식 방식에 맞춘다. `PointsToScreenPixelsX/Y`는 창 기준 픽셀이라 그대로 쓴다. `GetCursorPos`를 다른 곳에서 직접 부르지 않는다.
- 실행 취소 단위 분리: `Mod00_Common.bas`의 `PL_BeginUndoEntry`(late bound `Application.StartNewUndoEntry`). 확인 대화상자 이후, 명령의 첫 문서 변경 직전에 호출한다.
- 슬라이드 PNG 클립보드 복사: `Mod03_ImgSave.bas`의 `CopyCurrentSlideAsPng`, `CopyPngFileToClipboard`, `ReadFileBytes` (Slide Width `g_lWidth` 반영, `PowerPointWindowHandle`은 `Mod00_Common.bas`의 `PL_PowerPointWindowHandle` 사용)
- 폰트 일괄 적용: `Mod02_Font.bas`의 `ApplyFontToAllText`, `ApplyFontToCurrentSlide`, `ApplyFontToSlideMasters`, `ApplyFontToShape`, `ApplyFontToTextRange`
- 수치 색상 서식: `Mod02_Font.bas`의 `ApplyRedSelectedMinus`, `ApplyRedSelectedUp`, `ProcessSelectionForNumberColor`, `ProcessShapeForNumberColor` (설정된 RedHighlightColor 반영)
- 보이는 슬라이드 이미지 저장: `Mod03_ImgSave.bas`의 `ExportVisibleSlidesAsImages` (한글 파일명 보존, 슬라이드 범위/너비 설정 연동, ESC 취소 방어)
- 파일명 안전화: `Mod03_ImgSave.bas`의 `GetSafePresentationBaseName` (Mod00 `PL_SanitizeFileName` 사용)
- 템플릿 도구: `Mod04_Template.bas`의 `AddSlideTitleLine`, `ApplySecurityLabel`, `ClearSecurityLabel`, `ApplySectionPageNumbers`, `ClearFooterNumberTextBoxes`, `ClearBelowTitleLine`
- 보안 스탬프 정리: `Mod04_Template.bas`의 `DeleteSecurityStamps`, `DeleteSecurityStampsFromMasters`, `IsSecurityStampShape`
- 전체/섹션 페이지 번호 생성: `Mod04_Template.bas`의 `ApplyWholeSlidesPageNumbers`, `ApplySectionSlidePageNumbers`, `GetAppendixPageNumberText`, `AddPageNumShape` (설정된 PageNumberFormat 반영)
- 연속 부록 섹션 판정: `Mod04_Template.bas`의 `GetAppendixSectionKind`와 `previousAppendixKind` 상태. 인접한 같은 종류의 `App_` 또는 `유첨` 섹션만 번호를 이어간다.
- 하단 중앙 번호 텍스트박스 정리: `Mod04_Template.bas`의 `CountFooterNumberTextBoxes`, `DeleteFooterNumberTextBoxes`, `IsFooterNumberTextBox`, `IsBottomCenterShape`, `IsManualPageNumberText`, `SavePresentationBeforeCleanup`
- 매뉴얼 도구(1.6.0, 1.7.0부터 PL Tools 탭 `Manual` 그룹): `Mod04_Template.bas`
  - 번호표: `AddNumberBadge`, `NextBadgeNumber`, `HighestBadgeNumber`/`HighestBadgeIn`(그룹 안 번호표도 센다), `IsBadgeShape`(설명 상자 부품 `PL_NOTES` 태그는 번호표로 세지 않는다), `CreateBadgeShape`(항상 원), `BadgeTextColorFor`(바탕색 밝기 YIQ 기준으로 숫자를 흰색/검정으로).
  - 번호 다시 매기기(1.7.0): `RenumberBadges`(모든 계산과 질문을 끝낸 뒤 `PL_BeginUndoEntry`, 그다음 줄 삭제/보관 → `ApplyBadgeLabels` → `BuildNotesBox` 정렬), `MapBadgeSequence`(숫자·대문자·소문자 각각 옛 번호 → 새 번호. 키는 `LabelKey`라서 `03`과 `3`은 같음), `BadgeSequenceStart`(슬라이드의 번호표나 줄에 1이 있거나 앞 슬라이드에 같은 형식이 없으면 1, 앞 슬라이드 최고 번호+1에서 시작하면 이어서, 그 밖에는 질문), `FindRowsWithoutBadge`, `DeleteNotesRows`(설명 상자 부품을 지우는 유일한 곳), `MarkRowsKept`(`cNOTES_KEPT_LABEL` `?`), `SetBadgeLabel`(글자 수에 맞춰 크기 조정, 직접 바꾼 크기는 유지). 설명 상자가 둘 이상이거나 다른 도형과 묶여 있으면 아무것도 바꾸지 않는다.
  - 끼워 넣기(1.7.0): `AddNumberBadge`가 선택한 번호표의 다음 번호가 이미 있으면 `MakeRoomForBadge`로 첫 빈 번호까지 1씩 민다. 번호표가 없는 줄이 가진 번호도 함께 민다. 그 번호를 줄만 가지고 있으면 밀지 않는다(지운 번호표를 다시 넣는 경우).
  - 설명 상자: `AddNotesBox`(1차로 대상 슬라이드를 훑어 새 상자·빠진 줄·번호표가 사라진 줄·막힌 슬라이드를 모은 뒤, 빠진 줄이 있으면 `vbYesNoCancel`로 묻고 그다음에 `PL_BeginUndoEntry`, 2차로 `BuildNotesBox`), `ManualTargetSlides`, `CollectSlideBadges`/`CollectBadgesIn`, `OrderByLabel`, `FindNotesBox`(0/1/2개, 테두리가 지워져도 부품이 있으면 기존 상자), `NotesRowLabels`, `CollectNotesParts`, `PairNotesParts`(확인창과 만들기가 함께 쓰는 줄 짝짓기: 같은 행 ID를 가진 부품이 여럿이면 서로 바로 옆에 있는 번호표·설명 쌍(`PairBeats`/`PairGap`: 번호표 오른쪽 끝+간격과 설명 왼쪽 사이의 거리에, 번호표 가운데가 설명의 세로 범위를 벗어난 만큼을 더함. 설명 안으로 들어간 번호표는 `cNOTES_OVERLAP_PENALTY`로 왼쪽 번호표보다 뒤. 거리가 먼저, 번호 일치는 그다음), 쌍이 없으면 번호가 맞는 번호표(`BadgeBeats`)·가장 위의 설명이 ID를 갖고 나머지는 `FreeRowId`로 새 ID; 도형 순서와 무관), `NotesBoxIsWhole`(그룹인 상자에만 씀. 상자가 테두리를 품은 그룹 하나이고 떨어진 부품·ID 충돌·빠진 부품·추가할 줄이 없으면(번호표 없는 설명 줄은 사본을 만들 번호표가 슬라이드에 있을 때만 빠진 부품으로 봄) 그룹을 풀지 않고 그룹 안에서 정렬: 애니메이션·클릭 트리거·대체 텍스트 유지), `UngroupNotesGroups`/`RecordNotesEffects`/`RestoreNotesEffects`(풀어야 할 때만: 그룹을 풀면 애니메이션이 사라지므로 모든 설명 그룹의 효과를 풀기 전에 한 번에 기록하고(대체 텍스트는 모든 그룹 것을 줄바꿈으로 이어 붙임), 새 그룹에 효과 종류·트리거·길이·지연·나가기·방향으로 다시 붙인 뒤 `MoveTo`로 원래 자리에 둠(`AddEffect`는 위치가 개수와 같으면 맨 뒤에 붙임). 붙인 뒤 자리와 트리거를 다시 읽어 다르면 실패로 셈. 한 효과가 제자리에 못 가면 뒤의 효과도 자리를 믿을 수 없어 실패로 셈. 기록할 때 설정을 읽지 못한 효과도 `notKept`로 셈. 클릭 트리거 효과와 복원 실패는 `notKept`로 세어 끝 메시지에 알림), `BuildNotesBox`(새 상자와 부품이 모두 떨어져 있는 상자는 묶지 않고, 아래 단계 중 그룹 풀기·다시 묶기·애니메이션 복원만 건너뛴 채 제자리에서 정렬·복구하며 테두리를 돌려줌(1.6.1). 테두리가 지워졌으면 두 경로 모두 새 테두리를 `PlaceFrameAtParts`로 남은 줄 자리에 둠(설명 열 왼쪽에서 번호표 열·간격·여백을 빼고, 너비는 설명 오른쪽 끝까지, 설명이 없으면 번호표 기준이고 오른쪽 여백까지 남은 너비를 넘지 않음, 슬라이드 위로는 나가지 않음. 설명 기준으로 둔 테두리는 번호표 사본을 다시 만든 뒤 최종 번호표 열 너비 차이만큼 왼쪽 끝을 고쳐 설명이 움직이지 않게 함). 그룹인 상자(1.6.0이 만들었거나 직접 묶은 것)는 그룹 풀기(필요할 때만)부터: 그룹 풀기 → 짝을 잃은 줄의 빠진 부품 복구(번호표 사본은 슬라이드 번호표에서 먼저, 그다음 상자 안 사본에서: 한 번에 모두 복구) → 빠진 줄 추가 → `LayoutNotesRows`(가장 넓은 번호표 기준 공통 설명 열, 테두리는 슬라이드 안에 두고 슬라이드보다 넓지 않게, 설명 폭은 최소 폭 아래로 내려가지 않음, 설명이 슬라이드 밖으로 나가면 False를 돌려 `AddNotesBox`가 번호표 사본을 줄이라고 알림, 번호표 없는 설명 줄도 배치) → `GroupNotesParts`(`NotesPartsRange`로 최상위 부품을 모아 묶음)와 대체 텍스트 복원, 줄은 지우지 않는다. 슬라이드 하나에 만들면 `AddNotesBox`가 그룹은 그룹째, 떨어진 상자는 `NotesPartsRange`로 부품 전체를 선택한다. `IsClearableShapeBelowY`(Clear Content Below Divider)는 떨어진 상자 부품을 `NotesBoxTop`(최상위 부품 중 가장 위) 기준으로 판단해 그룹처럼 통째로 남기거나 지운다. 줄 판정은 `NotesRowLabels`와 같은 규칙), `CreateNotesFrame`(오른쪽 30%, 구분선 `FindTitleSeparatorY` 아래, 0.5pt 검정, 바탕 없음), `CreateNotesBadge`, `CreateNotesText`(11pt, `TemplateKoreanFont`/`TemplateEnglishFont`, 자동 줄바꿈).
  - 태그: 그룹 이름 `PL_NotesBox`, 부품 `PL_NOTES` = `group`/`frame`/`badge`/`text`, 줄 번호 `PL_NOTES_ROW`.
  - 다른 정리 기능의 보호: `IsFooterNumberTextBox`(Page No. : Clear)와 `IsSecurityStampShape`(Add/Clear Stamp)는 `PL_NOTES` 부품을 지우지 않는다. `Clear Content Below Divider`는 원래 구분선 아래 내용을 모두 지우므로 설명 상자도 지운다(백업 후).
  - 강조 상자: `AddHighlightBox`(슬라이드 정중앙, 번호표 색 1.5pt 테두리, 바탕 없음, 이름 `PL_HighlightBox`).
- 설정 저장/검증: `Mod05_Settings.bas`의 `Settings_*` 함수군 (빈 폰트/SMTP 서버 값은 저장 함수가 False를 반환해 거부, 보안 스탬프 문구 및 표지 제외, 템플릿 구분선 Top/Weight/Color/FontSize 설정 관리 포함)
- 발신자 이메일 생성: `Mod06_AutoConfig.bas`의 `AutoConfig_GetSenderEmail`
- 기본값 초기화: `Mod06_AutoConfig.bas`의 `AutoConfig_InitializeDefaults`
- 업데이트 확인: `Mod08_Update.bas`의 `Update_GetCurrentVersionLabel`, `Update_CheckForLatestRelease`
- 백그라운드 업데이트 확인/배지: `Mod08_Update.bas`의 `Update_StartBackgroundCheck`(`Ribbon_onLoad`에서 호출), `Update_PollBackgroundCheck`(`EnsureInitialized`에서 호출), `Update_IsNewerVersionKnown`, `Update_GetKnownLatestVersion`, `Update_Get/SetAutoCheckEnabled`, `Update_RecordCheckResult`, `Update_LoadState`, `Update_SaveState`
- 옛 레지스트리 1회 이전: `Mod05_Settings.bas`의 `Settings_MigrateLegacyRegistry`(→ `Settings_MigrateLegacyRegistryFrom`, 시험용으로 앱·섹션 이름을 인수로 받음). `Mod06_AutoConfig.bas`의 `AutoConfig_InitializeDefaults`가 기본값을 쓰기 전에 호출한다.

## 7. 설정값 위치
- Registry 저장 경로(유일): `HKEY_CURRENT_USER\Software\VB and VBA Program Settings\PL_Suite\App_PPT`. 1.5.2부터 모든 값을 여기 둔다. 예전에 공용 구역 `PL_Suite\Common`에 있던 값은 처음 시작할 때 한 번만 비어 있는 값으로 복사한다(`Settings_ImportCommonOnce`). 값은 PL Tools·개발자 탭 입력이나 별도 설치기(`docs/excel-vba-installer.md`의 키 계약)가 쓴다. 스키마 버전(`SchemaVersion`) 검사와 설치 bat 검색은 없다.
- 옛 경로 `PLToolsPPTAddin\Settings`는 읽지도 쓰지도 않는다. 시작할 때 `PL_Suite` 대상이 비어 있는 값만 옮기고(보안 스탬프는 `App_PPT\SecurityStampDefault`도 비어 있을 때만) 옛 키를 지운다. 오류가 나면 지우지 않고 다음 시작 때 다시 시도한다.
- 저장 key: `KoreanFont`, `EnglishFont`, `SMTPServer`, `SMTPPort`, `EmailDomain`, `SecurityStampText`, `SecurityStampDefault`, `SkipFirstSlides`, `DividerTop`, `DividerWeight`, `DividerColor`, `TitleFontSize`, `RedHighlightColor`, `PageNumberFormat`, `StampColor`, `BadgeFillColor`, `BadgeSize`, `BadgeStyle`, `TableLineColor`, `TableLineWeight`, `CommonImported` (`ClipboardExportWidth`, `AdditionalRecipients`, `ExportImagePath`는 없앴다. `ClipboardExportWidth`는 2026-11-21에 삭제했다. 옛 값은 읽지 않으며 이전 때 버린다. `SkipCoverPageNumber`는 기존 설정 마이그레이션용)
- SMTP 서버와 이메일 도메인 기본값은 빈 값이다. 발신자(Sender) 이메일은 Windows 현재 사용자명(`USERNAME`)과 설정된 `EmailDomain`을 결합하여 생성한다. 이메일 도메인이 비어 있으면 발신자 주소를 만들지 않고 이메일 전송 전 설정 필요 메시지로 막는다.
- 보안 스탬프 문구는 사용자가 정한 `App_PPT\SecurityStampText`, 설치기가 쓴 회사 기본값 `App_PPT\SecurityStampDefault` 순으로 조회하며, 둘 다 없으면 기본값 `Internal Use Only`가 안전하게 사용된다.
- 템플릿 도구 설정은 `PL_Suite\App_PPT`에 `DividerTop`(기본 36), `DividerWeight`(기본 0.25), `DividerColor`(기본 #000000), `TitleFontSize`(기본 18), `RedHighlightColor`(기본 #DC3232), `PageNumberFormat`(기본 1), `StampColor`(기본 #808080), `TableLineColor`(기본 #808080), `TableLineWeight`(기본 1), `BadgeFillColor`(기본 #C00000), `BadgeSize`(기본 0.2), `BadgeStyle`(기본 number)로 영구 저장 및 관리된다.
- 앞 슬라이드 제외(`SkipFirstSlides`) 기본값은 `0`이며 프레젠테이션 맨 앞 N장에만 쪽번호를 생략한다. 기존 `SkipCoverPageNumber=True`는 새 키가 없을 때 `1`로 마이그레이션한다.
- 업데이트 자동 확인 상태는 레지스트리가 아니라 `%LOCALAPPDATA%\PLToolsPPTAddin\update-check.ini`(`LastCheck=yyyymmddhhnnss`, `LatestVersion=x.y.z`, `AutoCheck=True/False`)에 저장한다. 중앙 레지스트리 명세가 실행 중 데이터를 `PL_Suite`에 기록하지 못하게 하기 때문이다. 파일이 없으면 자동 확인은 켜진 상태로 간주한다. 수동 `Check for Updates` 결과도 같은 파일에 기록된다.
- `Send to me`의 수신자(To)는 발신자 자신이다. 다른 수신자는 Send via Notes 블록의 `[TO]`·`[CC]`로 정한다. To 수신자는 서로의 주소를 볼 수 있다.

## 8. 임시 경로와 산출물
- 이메일 전송용 임시 이미지/첨부 복사본: `%TEMP%\PPT_Capture_Temp\yyyy-mm-dd_hhnnss`
- 이미지 저장 기능 산출물: `문서\PPT_ImageExport\<safe-presentation-name>_yyyymmdd_hhnnss[_nn]` (매 실행 새 폴더)
- 이메일 전송 임시 폴더는 전송 시도 후 삭제된다.
- `Copy Slide` 임시 파일: `%TEMP%\PLTools_SlideCopy_<임의이름>.png` (클립보드 복사 후 즉시 삭제)
- `release/`는 로컬 빌드·서명·패키징 산출물 폴더다. 저장소에는 넣지 않고, 서명한 설치 파일은 GitHub Releases에 올린다.
- 공개 저장소에는 `.pptm`, `.ppam`, 설치 파일, 내보낸 이미지, 로그, 백업 파일, Office 임시 파일을 포함하지 않는다. README용 `assets/manual.*.png`와 아이콘만 이미지로 포함한다.

## 9. Ribbon 콜백 목록
- XML onLoad: `Ribbon_onLoad`
- Settings 메뉴 토글(아웃라인/PPT첨부/화질): `GetPressed_tgl`, `OnAction_tgl`. `tglQuality`는 눌림=PNG(고화질), 해제=JPG(용량↓).
- Slide Width 서브메뉴 토글(800/1000/1200/1400, 라디오식): `GetPressed_width`, `OnAction_width`. 하나 선택 시 나머지를 Invalidate.
- 라벨/입력: `GetText_Settings`, `OnChange_SettingsText`
- 버튼/메뉴: `OnAction_SendSlides`, `OnAction_SendViaNotes`, `GetContent_SendViaNotes`, `GetLabel_SettingsGroup`, `GetSupertip_FontBtn`, `OnAction_ApplyFont`, `OnAction_ApplyFontCurrentSlide`, `OnAction_ApplyFontMasters`, `OnAction_RedSelectedMinus`, `OnAction_RedSelectedUp`, `OnAction_ImgSave`, `OnAction_Template`, `GetLabel_SkipFirstSlides`, `GetPressed_SkipFirstSlides`, `OnAction_SkipFirstSlides`, `OnAction_SkipFirstSlidesCustom`
- 분할 버튼(1.7.0): `splMergeText`, `splApplyFont`, `splAddTitle`, `splPageNumbers`. 단추(`btn…Main`)는 메뉴 첫 항목과 같은 명령을 실행한다. 실측: Office는 분할 버튼에서 메뉴의 KeyTip만 보여 주고 `splitButton`과 단추의 `keytip`은 무시하므로, 메뉴 첫 항목이 있어야 키보드로 주 기능을 쓸 수 있다.
- `mnuApplyFont`는 `Current Slide Only`, `All Slides`, `Slide Masters & Layouts`, `Font Settings` 순이다. 수치 색상 단추(`btnRedSelectedMinus`, `btnRedSelectedUp`)는 `Table` 그룹에, 색 선택은 `Table Settings`에 있다. 완료 팝업 없이 결과를 상태 문구로 남긴다(`m_lFontTextCount`, `m_lRecolorCount` 카운터).
- `Highlight Minus`는 선택된 글상자, 도형, 표, 그룹 내에서 마이너스(`-`, `−`), 델타/삼각형(`Δ`, `△`, `▲`, `▼`) 수치나 하향 화살표(`↓`) 수치 단어를 정규식으로 탐색하여 설정된 `RedHighlightColor` (기본 `#DC3232`) 빨간색으로 변경한다. 표 셀 안의 커서만 있으면 표 전체에 적용한다.
- 업데이트 버튼/복사 콜백: `OnAction_CopySlidePng`, `GetLabel_HomeUpdate`/`GetImage_HomeUpdate`(PL Tools 탭 `btnTabCheckForUpdates`는 항상 보이고, 홈 탭 `grpHomeUpdate`/`btnHomeCheckForUpdates`는 `GetVisible_HomeUpdate`에 따라 새 버전을 알 때만 보임. 새 버전을 알면 `New vX.Y.Z`와 빨간 느낌표 `HighImportance`, 아니면 `Check Updates`와 `Info`. 글씨와 아이콘은 `RibbonState_HomeUpdateLabel`/`RibbonState_HomeUpdateImage`가 정하고 라이브 시험도 이 둘을 읽음. 클릭 시 `OnAction_CheckForUpdates`), `GetLabel_CheckForUpdates`(개발자 탭 버튼 라벨), `GetPressed_AutoUpdateCheck`, `OnAction_AutoUpdateCheck`(`tglAutoUpdateCheck`), `RibbonState_InvalidateUpdateBadge`, `GetLabel_UpdateGroup`(`grpUpdate` 라벨 `Update (vX.Y.Z)`), `OnAction_Adjust`, `OnAction_RenumberBadges`.
- KeyTip: 모든 대화형 컨트롤에 `keytip`을 지정한다. PL Tools 탭은 `PL`이고 그 안은 `AL/AC/AR/AT/AM/AB/DH/DV` 맞춤·간격, `LD/LU` Line, `XM` Merge Text, `XS` Split Text, `TL` Table Lines, `TM/TU` Highlight, `TS` Table Settings, `B` Add Badge, `R` Renumber Badges, `N` Notes Box, `H` Highlight Box, `G` Badge Settings, `AF` Apply Font, `I` Add Title, `P` Page Numbers, `M` Send to me, `O` Settings, `S` Slides, `C` Copy Slide, `E` Export Images, `V` Send via Notes, `U` 업데이트. 홈 탭에 잠깐 나타나는 업데이트 버튼만 `YU`. 메뉴 안은 한 글자, 동적 Send via Notes 버튼은 `1`~`3`. 개발자 탭은 `YD/YS/YP` 메일 설정 입력, `YU` Check for Updates, `YL` Daily Update Check.
- 아이콘: 리본 전체에서 `imageMso`를 중복 사용하지 않는다. 1.3.0에서 존재하지 않는 이름이라 빈 아이콘으로 보이던 `SlideMasterView`(→ `ThemeFontsGallery`)와 `FilePageSetup`(→ `NumberingGallery`)을 교체했고, 1.4.0에서 쪽번호 전용 메뉴 `mnuPageNumbers`에 유효한 `HeaderFooterInsert`를 적용했다. 1.7.0에서 이름은 유효하지만 빈칸으로 그려지던 `FontSize`(→ `AsianLayoutMenu`)와 `NumberFormatsDialog`(→ `NumberStyleGallery`)를 바꾸고 정적 검사로 막았다.
- `Highlight Up`는 선택된 글상자, 도형, 표, 그룹 내에서 상향 화살표(`↑`) 수치 단어만 정규식으로 탐색하여 설정된 `RedHighlightColor` (기본 `#DC3232`) 빨간색으로 변경한다. (일반 `+` 제외)
- `btnSendViaNotes` 리본 메뉴의 버튼들(`btnSendViaNotes1`~`3`)은 `NotesEmail_GetDynamicLabel` 콜백을 통해 동적으로 레이블을 표시한다. 슬라이드 노트를 검사하여 설정이 없으면 `N. SetUpNote`, 설정이 있으면 `N. [Mail태그명]`(또는 `N. Send`)을 표시하며 최대 32자(한글 보존)로 제한한다.
- `grpEmail`의 첫 번째 열은 위에서부터 `Send to me` -> `Settings` -> `Slides:` 순으로 배치된다.
- PL Tools 탭(1.7.0, `insertAfterMso="TabHome"`)은 `Adjust`, `Table`, `Manual`, `Format`, `Send`, `Update` 그룹 순서다. 컨트롤 id는 홈 탭에 있을 때와 같게 두었다. 빠른 실행 도구 모음의 단추는 `%LOCALAPPDATA%\Microsoft\Office\PowerPoint.officeUI`에 `xmlns:x1="<ppam 전체 경로>"`와 `x1:<컨트롤 id>`로 저장된다. 실측: 경로가 같으면 탭을 옮겨도 단추가 남고, 파일 이름의 버전이 바뀌면 사라진다.
  - `mnuTemplate` (Add Title `⌄`): `Add Title` -> `Clear Content Below Divider` -> `Title Settings` -> 구분선 -> `Add Stamp` -> `Clear Stamp` -> `Stamp Settings` 순으로 배치된다.
  - `mnuPageNumbers` (Page Numbers `⌄`): `Page No. : Whole Slides` -> `Page No. : Section / Slide` -> `Page No. : Clear` -> 구분선 -> `Skip First N Slides: N` -> `Format` 순으로 배치된다.
  - `grpManual`: `Add Badge`(`btnAddNumberBadge`, 큰 단추) -> `Renumber Badges`(큰 단추) -> `Notes Box` -> `Highlight Box` -> `Badge Settings`(Color, Size, Style). 1.6.0에서 번호표 모양, 글자색, 크기 직접 입력을 없앴다(예전 레지스트리 값은 남아 있지만 읽지 않는다).
- `Page No. : Whole Slides`는 섹션을 무시하고 앞 N장을 제외한 슬라이드에 `현재 / 전체` 연속 번호를 부여한다.
- `Page No. : Section / Slide`는 일반 섹션을 `현재 페이지 / 논리 섹션 전체 페이지`로 표시한다. 인접한 일반 섹션의 숫자 접두어가 같으면(`01_기본기능`, `01_서식및 보안`) 하나로 묶어 전체 페이지 수를 공유한다. 인접한 같은 종류의 `App_` 또는 `유첨` 섹션은 각각 연속 부록 번호 묶음으로 처리하며, 서로 다른 종류가 맞닿으면 새 번호로 시작한다.
- `btnClearFooterNumbers` 리본 라벨은 `Page No. : Clear`이며, 현재 프레젠테이션 저장 후 PL Tools 쪽번호와 하단 중앙의 번호 형식 텍스트박스를 삭제한다.
- 이메일 전송 이미지 형식은 Settings 메뉴의 `High quality (PNG)` 토글로 선택한다. ON=PNG(고화질), OFF=JPG(용량↓). `ppt_MainEngine`/`ppt_ExportProcess`의 `bHighQuality` 인자로 전달된다. `Export Images`(Mod03)와 Send via Notes 기본 경로는 여전히 PNG 기준이다.

## 10. 템플릿 도구 특수 규칙
- `Add Title`(`AddSlideTitleLine`)는 설정된 구분선 위치(`DividerTop`), 두께(`DividerWeight`), 색상(`DividerColor`), 제목 폰트 크기(`TitleFontSize`)를 동적으로 반영하여 생성/갱신한다. 대량 슬라이드 작업 시 ESC 키 입력을 감지(`PL_IsCancelRequested`)하여 즉시 안전하게 작업을 중단한다.
- `Internal Use Only Stamp`(`ApplySecurityLabel`)는 슬라이드뿐만 아니라 슬라이드 마스터 및 레이아웃에 들어있는 기존 스탬프까지 일괄 삭제한 후, 영문 `Arial Narrow` 폰트(한글 커스텀 문구 시 설정 한글 폰트)로 상단 중앙에 표준 스탬프를 즉시 생성한다.
- `Clear Security Stamp`(`ClearSecurityLabel`)는 전체 슬라이드와 슬라이드 마스터/레이아웃에서 보안 스탬프를 일괄 삭제한다.
- `Page No.` 도구들은 기존 `PL_Section_PageNum` 도형과 하단 중앙의 `1 / 10`, `유첨1`, `App1` 계열 수동 번호를 감지하여 사용자 확인 후 정리하고 재부여한다.
- `Skip First N Slides`는 맨 앞 N장만 번호 계산에서 제외한다. Whole Slides 모드의 첫 포함 슬라이드는 `1 / (전체-N)`, Section / Slide 모드의 첫 포함 슬라이드는 해당 섹션의 `1 / 포함 페이지 수` 또는 부록 `1`부터 시작한다.
- `App_`(대소문자 무시)와 `유첨`은 별도 부록 종류다. 같은 종류가 인접할 때만 번호를 이어가며, 다른 종류 또는 일반 섹션이 나오면 다음 부록은 다시 1부터 시작한다.
- `Page No. : Clear`(`Clear Footer Numbers`)는 실행 전 현재 프레젠테이션을 저장한다. 저장되지 않은 파일이거나 저장 실패 시 삭제하지 않는다.
- `Page No. : Clear`는 `PL_Section_PageNum` 이름의 도형을 위치나 문구와 무관하게 삭제한다. 수동 번호는 일반 텍스트박스, 하단 중앙 위치, 한 줄 20자 이하, `1 / 10`/`유첨1`/`App1` 계열 패턴을 모두 만족할 때만 삭제한다.
- `Clear Content Below Divider`는 스마트 스코프를 지원한다. 사용자가 슬라이드를 1장 이상 선택한 경우 선택 슬라이드에만 적용하고, 그렇지 않으면 전체 슬라이드에 적용한다. 슬라이드에 놓인 `PL_SlideTitleLine` 도형을 찾아 그 아래의 일반 콘텐츠만 삭제한다. 자리표시자와 PL Tools 제목·구분선·스탬프·페이지 번호 도형은 보존한다. 삭제 전 현재 파일을 저장하고 같은 폴더에 `*_BeforeClearBelowTitleLine_yyyymmdd_hhnnss` 백업 복사본을 만든다. ESC 키 취소 방어를 지원한다.

## 11. 외부 의존성과 보안 주의사항
- CDO 메일 전송은 인증과 SSL이 필요 없는 SMTP 서버를 사용자가 직접 입력하는 전제다.
- CDO `From`은 `Mod06_AutoConfig.bas`에서 생성된 사용자 이메일을 사용하고, `Send to me`의 `To`도 같은 주소다. Send via Notes 경로에서는 블록의 `To`가 To 헤더 override로, `Cc`는 실제 Cc 헤더로 전달된다(`To`가 비면 발신자에게 보낸다).
- 인증 정보가 필요한 SMTP로 확장할 경우 `SaveSetting`, 평문 파일, Base64 저장은 금지한다.
- 회사 내부 SMTP IP, 회사 이메일 도메인, 개인 사용자 경로, 실제 고객명은 코드와 문서에 넣지 않는다.
- PowerPoint 파일 자체에는 문서 속성, 숨김 슬라이드, 메모, 포함 파일이 있을 수 있으므로 GitHub에 올리지 않는다.

## 12. 알려진 리스크
- PowerPoint COM/VBA 동작은 Office 버전과 매크로 보안 정책의 영향을 받는다.
- `Scripting.FileSystemObject`, `CDO.Message`, `ADODB.Stream`, `MSXML2.DOMDocument` 생성은 조직의 보안 정책에 따라 차단될 수 있다.
- SMTP 서버가 인증/SSL을 요구하면 현재 메일 전송은 실패한다.
- PowerPoint 섹션명 판별은 현재 `유첨` 또는 `App` 시작 문자열 기준이다.
- `Clear Footer Numbers`는 제한된 위치/텍스트 패턴 조건을 사용하지만, 사용자가 의도적으로 하단 중앙에 짧은 번호형 텍스트를 둔 경우 삭제될 수 있다. 실행 전 저장된 현재 버전으로 복구할 수 있게 먼저 저장한다.
- `Debug > Compile VBAProject`와 실제 리본 클릭 테스트는 PowerPoint 내부에서 수동으로 확인해야 한다.
- VBA에는 타이머가 없어 업데이트 버튼의 `New vX.Y.Z` 표시는 비동기 응답이 도착한 뒤 처음 오는 PL Tools 리본 콜백(메뉴 열기, 입력 등) 또는 PowerPoint 이벤트(`Cls_AppEvents`: 선택 변경, 창 활성화, 프레젠테이션 열기·새로 만들기) 시점에 나타난다. `Ribbon_onLoad`가 `RibbonState_HookAppEvents`로 이 이벤트를 한 번 연결한다. 아무것도 클릭하지 않으면 그때까지는 바뀌지 않는다. 오프라인·프록시 차단 시에는 조용히 포기하고 다음 시작 때 다시 확인한다.
- 여러 PL Tools 버전이 동시에 로드되면 리본이 중복되고 KeyTip이 Office에 의해 재할당된다. 새 빌드 후에는 `Register-Addin.ps1`로 단일 버전만 자동 로드되게 한다.
- 리본에는 결과 라벨이 없다(2026-11-21에 `lblToolStatus`를 제거했다. 결과 문구 길이에 따라 Tools 그룹이 넓어졌기 때문이다). `PL_ReportResult`/`PL_UpdateStatusBar`는 결과를 내부 문자열(`RibbonState_GetToolStatus`)에만 기록하며, 이 문자열은 라이브 시험이 읽는다. 사용자에게 알려야 하는 결과는 `PL_MsgBox`로 띄운다.

## 12-1. Send via Notes 블록 규칙
- 대상은 Slide 1, 2 또는 3의 노트 본문 자리표시자(`ppPlaceholderBody`)다.
- 블록은 `[PL_TOOLS_EMAIL]` ~ `[/PL_TOOLS_EMAIL]` 태그로 구분된다.
- **태그 기반 구조**:
  - `[MAIL]` (선택): 메일 프로필명 (예: `Sending Manager`). 리본 버튼 레이블에 표시됨.
  - `[TO]` (선택, 빈 값이면 발신자에게 보냄, 여러 줄 입력 지원)
  - `[CC]` (선택, 실제 Cc 헤더로 전송, 여러 줄 입력 지원)
  - `[SUBJECT]` (필수, 빈 값 불가)
  - `[SLIDES]` 또는 `[SLIDENUMBERS]` (필수, "All" 또는 "1-5", "1,3,5" 형식)
  - `[OUTLINE]` 또는 `[DRAWOUTLINE]` (True/False)
  - `[ATTACH_PPT]` 또는 `[ATTACHPPT]` (True/False)
  - `[WIDTH]` 또는 `[SLIDEWIDTH]` (320~4096 정수)
  - `[BODY]` (선택, 다중 라인 본문)
- **하위 호환성**: `Key = Value` 형태의 기존 슬라이드 노트도 자동 감지하여 동일하게 파싱한다.
- `SlideNumbers`는 필수다. 여는/닫는 태그 누락, 태그 역순, 잘못된 이메일/숫자/Boolean/슬라이드 목록 값, 알 수 없는 태그, 중복 태그, 누락된 `SlideNumbers`면 전송을 막고 사유를 표시한다.
- SMTP 서버/포트/도메인은 이 블록이 아니라 Developer 탭 설정에서 온다.
