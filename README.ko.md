# 📊 PPT 리포팅 워크플로 애드인: 보고서 서식 일괄 정리 및 검토용 공유 도구

*다른 언어로 보기: [English](README.md), [한국어](README.ko.md), [Polski](README.pl.md)*

**[📘 사용법 한 장으로 보기](#한-장-사용법)** · **[🎬 62초 영상 보기](#사용-모습-보기)** · **[⬇️ 매뉴얼 PPT 받기](https://raw.githubusercontent.com/KwangBeomPark/03_vba_PPT_Addin/main/docs/manual/PLTools_Manual.ko.pptx)**

> **보고서 취합 공수 절감 · 폰트 및 서식 일괄 표준화 · 파워포인트 내 빠른 메일 공유**

**PPT 리포팅 워크플로 애드인**은 여러 팀원이 작성한 슬라이드를 취합하거나 정기 보고서를 다듬을 때 발생하는 반복적인 서식 정리 수작업을 줄이기 위해 제작된 실무 도구입니다.

보고서 작성 시 폰트 통일, 제목선 맞춤, 보안 라벨 적용, 쪽번호 정리를 일일이 손으로 수정하는 공수를 리본 탭 버튼 클릭으로 간소화했습니다. 또한 작성 중인 슬라이드나 완성본을 파워포인트 안에서 아웃룩 메일로 즉시 공유할 수 있어 보고서 작성 부담을 실질적으로 덜어줍니다.

<p align="center">
  <img src="assets/ppt_addin_infographic.svg" width="950" alt="PPT 리포팅 워크플로 애드인 기술 아키텍처 인포그래픽">
</p>

## 한 장 사용법

<p align="center">
  <a href="https://raw.githubusercontent.com/KwangBeomPark/03_vba_PPT_Addin/main/docs/manual/PLTools_Manual.ko.pptx"><img src="docs/manual/PLTools_Manual.ko.png" width="926" alt="PL Tools 한 장 사용법: Adjust로 상자 맞춤, Table Lines로 표 정리, Apply Font로 글꼴 통일, Alt P L B로 번호표 붙이기, 처음 한 번만 할 일 세 가지와 막힐 때 볼 것"></a>
</p>

*그림을 누르면 사용 영상이 들어 있는 2장짜리 PowerPoint 파일(약 3.7MB)을 받습니다. 영상은 슬라이드 쇼(F5)에서 움직입니다. 다른 언어:* [English](https://raw.githubusercontent.com/KwangBeomPark/03_vba_PPT_Addin/main/docs/manual/PLTools_Manual.en.pptx) · [Polski](https://raw.githubusercontent.com/KwangBeomPark/03_vba_PPT_Addin/main/docs/manual/PLTools_Manual.pl.pptx)

## 사용 모습 보기

<p align="center">
  <img src="assets/pltools-demo.ko.gif" width="926" alt="자막이 있는 PL Tools 데모: 상자 맞춤, 표 정리, 글꼴 통일, 매뉴얼 번호표">
</p>

*62초, 예시 자료로 PowerPoint에서 녹화했습니다. 글꼴은 `Apply Font`에 정해 둔 것으로 바뀌며, 영상은 기본 글꼴입니다.*

## 업무 상황별 사용법

| 업무 상황 | PL Tools 탭 기능 | 기대 결과 |
| --- | --- | --- |
| 실무진과 빠르게 검토 | `Send to me` | `Slides` 범위만 정하면 본인에게 즉시 전송 |
| 같은 자료를 목적별로 배포 | `Send via Notes` | 노트에 저장한 수신자, 제목, 본문, 첨부, 이미지 옵션을 프리셋처럼 재사용 |
| 완성본을 보고서 형식으로 정리 | `Apply Font` + `Add Title` | 리포트 폰트, 제목선, 슬라이드 스탬프, 섹션별 쪽번호를 일괄 적용 |
| 메신저·메일에 슬라이드 즉시 공유 | `Copy Slide` | 현재 보고 있는 슬라이드를 `Settings`의 Slide Width(기본 1000px) 그림으로 클립보드에 복사 |
| 단계별 매뉴얼 작성 | `Add Badge` + `Notes Box` + `Renumber Badges` | 화면 캡처에 번호표를 달고 옆에 설명을 쓰고, 하나를 지우면 번호를 다시 맞춤 |
| 보고서 표 정리 | `Table Lines` | 표를 선택하고 한 번 누르면 머리글 위아래와 맨 아래만 선이 있는 표로 정리 |
| 글상자 정리 | `Merge Text` / `Split Text` | 여러 글상자를 하나로 모으거나, 글자 크기가 바뀌는 곳에서 나눔 |
| 슬라이드 이미지만 별도 활용 | `Export Images` | 보이는 슬라이드만 PNG로 저장 |

`Slide 1 Notes`, `Slide 2 Notes`, `Slide 3 Notes`의 의미는 사용자가 정할 수 있습니다. 예를 들면 Slide 1은 실무진 검토용, Slide 2는 완성 자료 전체 공유용, Slide 3은 경영진 보고용 프리셋으로 운영할 수 있습니다. 번호 자체에 의미가 고정된 것은 아니므로 자료별 전송 목적에 맞게 사용하면 됩니다.

## 기능별 가이드

PL Tools 탭의 모든 버튼을 한눈에 보면 다음과 같습니다.

![묶음별로 정리한 PL Tools 탭의 모든 버튼](assets/manual.ko.png)

### 1. 메일 공유

- **`Send to me`**: `Slides` 입력란에 `All`, `1-5`, `1~5`, `1,3,5` 같은 범위를 넣고 누릅니다. 제목은 `[PL Tools] <프레젠테이션 제목>`으로 자동으로 정해지고, 다른 것을 묻지 않고 본인 메일 주소로 보냅니다.
- **`Settings`**: 메일 흐름에 필요한 이미지 외곽선, 원본 PPT 첨부, PNG/JPG 품질, 슬라이드 너비를 한 메뉴에서 설정합니다.
- **용량 제한**: 보내기 전에 슬라이드 이미지와 첨부 파일의 용량을 더해, 10MB를 넘으면 먼저 묻고 20MB 이상이면 보내지 않습니다.
- **`Attach PPT file`** (`Settings` 안): 원본 PPT를 함께 보낼 때는 파일 저장 여부와 저장되지 않은 변경사항을 확인합니다.

### 2. 슬라이드 노트 기반 전송 프리셋

`Send via Notes`는 메뉴에서 고른 Slide 1, 2 또는 3의 노트에서 `[PL_TOOLS_EMAIL]` 블록을 읽습니다. 리본 버튼 레이블은 노트 설정 유무 및 `[Mail]` 태그 내용에 따라 동적으로 변경됩니다(예: 미설정 시 `1. SetUpNote`, 설정 시 `1. [To Manager]`, 메일 태그 미지정 시 `1. Send`).

태그(`[MAIL]`, `[TO]`, `[CC]`, `[SUBJECT]`, `[SLIDES]`, `[OUTLINE]`, `[ATTACH_PPT]`, `[WIDTH]`, `[BODY]`) 기반으로 동작하여 수신자 줄바꿈 및 서식 오류를 원천 방지하며, 기존 `Key = Value` 형태의 노트도 호환됩니다.

첫 실행 시 블록이 없으면 기본 태그 블록을 노트에 추가하고 리본 레이블을 즉시 갱신합니다. 사용자가 값을 검토·수정한 뒤 다시 실행하면 설정을 확인하고 발송합니다.

각 설정은 한 번만 사용할 수 있습니다. 알 수 없는 태그, 잘못된 값, 누락된 `[SLIDES]` 블록은 실행 가능한 오류 메시지와 함께 발송을 중단하므로, 오타가 전체 슬라이드 전송으로 조용히 바뀌지 않습니다. `[WIDTH]`는 320~4096 범위의 정수여야 합니다.

메뉴는 열 때마다 다시 구성되므로, 노트를 직접 수정했거나 다른 문서로 전환한 뒤에도 세 개의 레이블은 항상 현재 보고 있는 문서의 상태를 나타냅니다.

이미지 화질은 의도적으로 노트 블록의 설정 대상이 **아닙니다**. `Send via Notes`는 항상 고화질 PNG로 내보내며, 리본의 `High quality (PNG)` 토글은 `Send to me`와 `Copy Slide`에만 적용됩니다.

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
[주간보고] 프로젝트 진행 현황
[/SUBJECT]
[SLIDES] 1-5 [/SLIDES]
[OUTLINE] False [/OUTLINE]
[ATTACH_PPT] False [/ATTACH_PPT]
[WIDTH] 1000 [/WIDTH]
[BODY]
안녕하세요.
금주 슬라이드 공유드립니다.
감사합니다.
[/BODY]
[/PL_TOOLS_EMAIL]
```

SMTP 서버, SMTP 포트, 발신자 도메인 같은 환경 설정은 노트가 아니라 PowerPoint 개발자 탭의 `PL Tools Settings`에서 관리합니다.

### 3. 리포트 작성 보조

- **`Adjust` (그룹)**: 손으로 조금씩 맞추는 작업을 한 번에 한 칸씩 합니다.
  - 왼쪽·가운데·오른쪽·위·중간·아래 맞춤, 가로·세로 간격 동일하게: PowerPoint 기본 명령 그대로라서 PowerPoint의 `슬라이드에 맞춤` / `선택한 개체 맞춤` 설정을 따릅니다.
  - **`Line -` / `Line +`**: 글상자 안의 줄간격을 한 번 누를 때마다 0.1줄 좁히거나 넓힙니다(pt로 정한 줄간격은 1pt).
  - **`Merge Text`**: 글상자를 두 개 이상 선택하고 누르면 맨 위 글상자 하나로 합칩니다. 위에서 아래로, 나란히 있으면 왼쪽부터 이어 붙입니다. 글마다 원래 글꼴·크기·색·글머리 기호를 그대로 둡니다. `⌄`의 `Use Format of Top Box`는 전부 맨 위 글상자의 서식으로 통일합니다. 합쳐서 없어지는 글상자에 애니메이션이나 클릭 동작이 있었으면 알려 줍니다.
  - **`Split Text`**: 글상자를 글자 크기가 바뀌는 곳에서 나눕니다. 예를 들어 24pt 제목 아래 12pt 본문 세 줄이면 제목과 본문, 두 개가 됩니다. 크기가 모두 같으면 문단마다 하나씩 나눕니다. 한 줄에 크기가 섞여 있으면 가장 큰 글자로 봅니다. 글자는 있던 자리에 그대로 있고, 자동 번호도 이어집니다. `Shift+Enter`로 바꾼 줄은 같은 문단이라 나누지 않습니다.
  - `Merge Text`와 `Split Text`는 일반 글상자에서만 됩니다. 표, 슬라이드 제목 같은 개체 틀, 도형, 그룹 안의 글상자, PL Tools가 만든 상자(번호표, 설명 상자, 제목 등)가 섞여 있으면 안내만 하고 아무것도 바꾸지 않습니다. 회전했거나 세로쓰기이거나 여러 단인 글상자는 나누지 않습니다.
- **`Table` (그룹)**: 보고서용 표를 한 번에 정리합니다.
  - **`Table Lines`**: 표를 선택하고 누르면 머리글 위아래와 표 맨 아래에만 선을 긋고 머리글을 굵게 합니다. 다른 선과 셀 배경은 지웁니다. 글꼴, 기울임, 글자색(예: 빨간 `-5%`), 크기, 정렬, 열 너비는 그대로입니다. 배경을 지우면 안 보이게 될 흰 머리글 글자는 읽히는 색으로 바꿉니다. 머리글은 첫 줄입니다. 머리글이 두 줄이면 그 두 줄의 셀을 선택하고 누릅니다(머리글 셀이 아래로 병합돼 있으면 자동으로 압니다). 표 안에 커서만 있어도 되고, 표를 여러 개 선택해도 됩니다.
  - **`Table Settings`**: 선 색(회색 `#808080` 기본, 진회색, 검정, 남색, `More Colors...`)과 선 굵기(0.5·0.75·1·1.5·2.25pt 또는 0.25~6pt 직접 입력, 기본 1pt), 아래 `Highlight` 색을 고릅니다. 고른 값은 기억되고, 이미 정리한 표는 `Table Lines`를 다시 누르면 새 값으로 바뀝니다.
  - **`Highlight Minus`**: 선택한 글상자, 도형, 표의 텍스트 내에서 마이너스(`-1.1%p`), 델타/삼각형(`Δ`, `△`, `▲`, `▼`) 및 하향 화살표(`↓`) 수치 단어를 찾아 `Table Settings`의 `Highlight Color`에서 고른 색(기본 빨강 `#DC3232`)으로 변경합니다. 하이픈 앞에 붙은 글자 덩어리가 숫자로 시작하면(`2024-05-01`, `010-1234-5678`, `1-5`, `3%-5%`, 띄어 쓴 `3% - 5%`) 구분자로 보고 바꾸지 않습니다. 영문으로 시작하면 단위나 화살표가 붙은 값만 음수로 봅니다(`YoY-5%`·`FY24-5%`는 변경, `A-1`은 유지). 앞이 공백·괄호·한글·문장 시작이면(`매출 -5%`, `(-3.2%p)`) 음수로 처리합니다. 유니코드 마이너스 `−`는 항상 음수로 처리합니다. 표 셀 안에 커서만 있어도 해당 표 전체에 적용되고, 셀을 여러 개 선택하면 그 셀에만 적용됩니다.
  - **`Highlight Up`**: 선택한 글상자, 도형, 표의 텍스트 내에서 상향 화살표(`↑`) 수치 단어를 찾아 `Highlight Color` 색으로 변경합니다. (일반 `+` 제외)
  - **`Highlight Color`**: 빨강 `#DC3232`, 진빨강 `#C00000`, 원색 빨강 `#FF0000`과 `More Colors...`(Windows 색 선택 창)를 고르는 하위 메뉴입니다. 메뉴 이름에 지금 색이 보입니다. 이미 칠한 숫자의 색은 바뀌지 않습니다.
- **작업 결과와 취소**: 리본에는 결과 문구를 표시하지 않습니다(리본 폭이 길어지지 않도록). 성공하면 조용히 끝나고, 취소·실패·`Highlight`에서 바꿀 숫자가 없는 경우에는 안내창을 띄웁니다. 대량 슬라이드 작업은 `ESC` 키로 언제든 안전하게 취소할 수 있습니다.
- **실행 취소 한 번에 복구**: 폰트, 수치 색상, 템플릿 도구 명령은 각각 하나의 실행 취소 단위로 기록되어 `Ctrl+Z` 한 번으로 명령 전체가 되돌아가며, 그 직전에 한 편집은 유지됩니다.
- **`Apply Font`**: 한 번 누르면 지금 보고 있는 슬라이드에 설정한 폰트를 적용합니다. 나머지는 옆의 `⌄`에 있습니다. (대량 작업 시 ESC 취소 방어 지원)
  - **`Current Slide Only`** (= 단추 자체): 현재 보고 있거나 슬라이드 정렬 보기에서 선택한 슬라이드에만 폰트를 적용합니다.
  - **`All Slides`**: 전체 프레젠테이션의 모든 텍스트, 표, 다중 중첩 그룹(Nested Group) 및 SmartArt 다이어그램 노드에 폰트를 일괄 적용합니다.
  - **`Font Settings`**: `Asian Font`(한·중·일 글자)와 `English Font`(폴란드어 같은 악센트 문자를 포함한 라틴 문자와 숫자) 하위 메뉴에 지금 글꼴, 열린 문서에 쓰인 글꼴, 자주 쓰는 글꼴과 `Other Font...`가 나옵니다. `Use Fonts of Selected Text`는 PowerPoint 글꼴 상자로 서식을 입힌 글을 선택한 채 누르면 두 글꼴을 한꺼번에 가져옵니다(글꼴 이름을 칠 필요 없음). 기본값은 `Malgun Gothic` / `Arial Narrow`입니다.
  - **`Slide Masters & Layouts`**: 모든 슬라이드 마스터와 커스텀 레이아웃에 폰트를 일괄 적용하여 새 슬라이드 생성 시에도 서식을 유지합니다.
- **`Add Title`**: 한 번 누르면 제목과 구분선을 넣고, `⌄`에 정리·스탬프·설정이 있습니다.
  - **`Add Title`** (= 단추 자체): 메뉴에 있는 `Divider Position`(36·45·54·72pt 또는 직접 입력, 기본 36pt)과 `Divider Weight`(0.25·0.5·0.75·1·1.5pt 또는 직접 입력, 기본 0.25pt) 메뉴의 구분선 위치와 두께, `Title Size` 메뉴의 제목 크기(14·16·18·20·24pt 또는 직접 입력, 기본 18pt), `Title Color` 메뉴의 색(검정·진회색·남색·파랑 또는 `More Colors...`, 제목 글자와 구분선에 같은 색)을 반영하여 선택한 슬라이드 상단에 제목 영역과 구분선을 추가하거나 갱신합니다. 제목이 이미 있는 슬라이드에서 다시 실행하면 제목 글자는 그대로 두고 크기·색·위치만 새로 맞춥니다. (ESC 취소 방어 지원)
  - **`Clear Content Below Divider`**: 스마트 스코프를 지원하여 슬라이드가 선택되어 있으면 선택 슬라이드만, 선택되지 않았으면 전체 슬라이드를 대상으로 동작합니다. PL Tools 구분선(`PL_SlideTitleLine`)이 있는 슬라이드에서만, 같은 폴더에 백업 복사본을 만든 뒤 구분선 아래 내용을 지웁니다. 표지처럼 레이아웃이 넣어 둔 제목·부제목 자리표시자도 함께 지웁니다. PL Tools 제목과 구분선, 슬라이드 스탬프, 쪽번호, 날짜·바닥글 자리표시자는 남깁니다. (ESC 취소 방어 지원)
  - *(구분선)*
  - **`Add Stamp`**: 전체 슬라이드 상단 중앙에 스탬프(`Stamp Settings`의 문구, 기본 `Internal Use Only`)를 스탬프 색(기본 회색 `#808080`)으로 추가합니다. 슬라이드뿐 아니라 슬라이드 마스터와 레이아웃 내부의 기존 스탬프까지 말끔히 정리 후 영문은 `Arial Narrow`로 세팅하여 재생성합니다. (ESC 취소 방어 지원)
  - **`Clear Stamp`**: 전체 슬라이드와 슬라이드 마스터/레이아웃에 삽입된 스탬프를 일괄 삭제합니다.
  - **`Title Settings`**: `Add Title`이 쓰는 `Title Size`, `Title Color`, `Divider Position`, `Divider Weight` 하위 메뉴입니다.
  - **`Stamp Settings`**: `Stamp Text`(입력창에서 문구 수정, 비우면 기본 문구로)와 `Stamp Color`(회색·검정·빨강·남색 또는 `More Colors...`)입니다.
  - 메뉴 순서: `Add Title`, `Clear Content Below Divider`, `Title Settings`, 그다음 `Add Stamp`, `Clear Stamp`, `Stamp Settings`.
- **`Page Numbers`**: 한 번 누르면 전체 슬라이드에 번호를 매기고(`Page No. : Whole Slides`), `⌄`에 나머지가 있습니다.
  - **`Page No. : Whole Slides`** (= 단추 자체): 섹션을 무시하고 포함된 전체 슬라이드에 이 메뉴의 `Format`(`3 / 12`, `- 3 -`, `Page 3 of 12`, `3`)으로 연속 번호를 생성합니다. (ESC 취소 방어 지원)
  - **`Page No. : Section / Slide`**: 일반 섹션도 같은 `Format`으로 표기합니다. 예: `1 / 3`, `2 / 3`, `3 / 3`. 연속된 `01_기본기능`, `01_서식및 보안`처럼 앞 숫자가 같은 섹션은 하나로 묶어 `1 / 8`부터 `8 / 8`까지 표시합니다. 연속된 `App_`끼리와 연속된 `유첨`끼리는 각각 번호를 이어가며, 서로 맞닿아도 별도 카운터로 시작합니다. (ESC 취소 방어 지원)
  - **`Page No. : Clear`**: PL Tools 쪽번호와 하단 중앙 안전 영역(하단 10%, 좌우 15% 이내)의 단일 숫자(1~999) 및 하이픈(`- 1 -`) 형태 기존 쪽번호 텍스트박스를 안전하게 확인 후 일괄 정리합니다. (ESC 취소 방어 지원)
  - *(구분선)*
  - **`Skip First N Slides: N` (메뉴)**: 프레젠테이션 맨 앞의 N장에만 쪽번호를 생략합니다. 0~5장을 바로 선택하거나 `Custom...`에서 값을 입력합니다.
- **`Manual` (그룹)**: 단계별 매뉴얼(시스템 조작법, 업무 절차)을 만드는 도구입니다. 결과는 팀원이 그대로 고칠 수 있는 보통 PowerPoint 슬라이드입니다.
  - **`Add Badge`**: 다음 번호표(기본 1, 2, 3, …)를 만들고 선택합니다. 번호표를 선택한 채 누르면 그 번호표 + 1(번호표를 10으로 고쳐 두면 다음은 11), 아니면 마지막으로 만든 번호표 + 1이며 슬라이드를 넘겨도 이어집니다. `Add Badge`를 빠른 실행 도구 모음에 추가(오른쪽 클릭 > 빠른 실행 도구 모음에 추가)하고, 마우스를 원하는 자리에 둔 채 `Alt`+그 번호를 누르면 마우스 자리에 생깁니다. PowerPoint는 이 단추를 버전이 들어 있는 애드인 파일 이름으로 기억하므로, 업데이트한 뒤에는 다시 추가해야 합니다. 리본에서 누르면 직전 번호표 옆에 생기므로 끌어다 놓으면 됩니다.
  - **`Add Badge`로 끼워 넣기**: 2번을 선택하고 눌렀는데 3번이 이미 있으면, 새 번호표가 3번이 되고 원래 3·4번은 4·5번으로 밀립니다(첫 빈 번호까지). 설명 상자의 줄도 함께 밀립니다. 뒤 슬라이드는 바꾸지 않으므로 필요하면 그 슬라이드에서 `Renumber Badges`를 누릅니다.
  - **`Renumber Badges`**: 지금 보는 슬라이드에서 빠진 번호를 메웁니다. 1·3·4 → 1·2·3. 순서는 놓인 자리가 아니라 지금 번호 순서입니다. 같은 번호가 두 개면 계속 같은 번호를 쓰고, 숫자·A B C·a b c는 따로 셉니다. 설명 상자의 줄도 번호표를 따라갑니다. 지운 번호표의 줄은 비어 있으면 바로 지우고, 글이 있으면 한 번 묻습니다(`예`는 삭제, `아니요`는 `?`로 표시해 맨 아래에 보관, `취소`는 아무것도 바꾸지 않음). 앞 슬라이드에서 번호가 이어지면(앞이 9, 여기가 10) 계속 이어 가고, 분명하지 않으면 묻습니다. 설명 문장 속 번호("2번을 누른 뒤")는 바꾸지 않습니다.
  - **`Notes Box`**: 지금 보는 슬라이드(썸네일 창에서 여러 장을 고르면 그 슬라이드마다)의 오른쪽 30% 자리에, PL Tools 구분선이 있으면 그 아래에 0.5pt 검정 테두리, 바탕 없는 상자를 그립니다. 상자 안에는 슬라이드의 번호마다 한 줄씩(같은 번호가 두 번 있으면 한 줄), 번호 순서대로 번호표 사본과 설명 텍스트 상자(11pt, `Apply Font` 글꼴, 모든 텍스트 상자 같은 너비)를 넣습니다. 부품은 그룹으로 묶지 않으므로 설명 칸을 바로 눌러 입력할 수 있습니다. 슬라이드 한 장에서 실행하면 만든 직후 부품이 모두 선택되어 있어 한 번에 끌어 옮길 수 있고, `Notes Box`를 다시 누르면 줄이 테두리 안으로 다시 모입니다(옮긴 상자의 테두리를 지웠으면 테두리는 상자가 있는 자리에 다시 그립니다). `Clear Content Below Divider`는 묶이지 않은 상자도 그룹처럼 상자 윗변을 기준으로 통째로 남기거나 지웁니다. 설명은 텍스트 상자에 입력합니다. 길면 줄이 바뀌고, `Notes Box`를 다시 누르면 줄이 겹치지 않게 다시 정렬합니다. 슬라이드에 새 번호표가 있으면 목록을 보여 주고 줄을 추가할지 묻습니다(`아니요`는 정렬만 다시 함). 줄은 지우지 않습니다(지우는 것은 `Renumber Badges`). 슬라이드에서 번호표가 사라진 줄은 남겨 두고 알려 주며, 텍스트 상자나 번호표 사본이 지워진 줄은 빠진 쪽을 다시 만듭니다. 한 슬라이드에는 새 번호표가 있고 다른 슬라이드에는 아직 상자가 없으면, 새 상자는 어느 답이든 만들어집니다(`취소`는 아무것도 바꾸지 않음). 상자 안의 번호표 사본은 다음 번호를 셀 때 세지 않고, 다른 도형과 그룹으로 묶인 번호표는 셉니다. 묶이지 않은 상자는 그룹으로 묶지 않습니다. 줄 추가와 복구도 그 자리에서 하고, 부품에 걸린 애니메이션은 건드리지 않습니다. 이미 그룹인 상자(1.6.0에서 만들었거나 직접 묶은 상자)는 그룹으로 둡니다. 줄만 다시 정렬할 때는 그룹을 그대로 두므로 애니메이션, 클릭 트리거, 대체 텍스트가 그대로 남고, 줄을 추가하거나 고쳐야 할 때는 그룹을 풀었다가 다시 묶습니다. 이때 애니메이션은 기본 설정(효과, 시작, 길이, 지연, 방향)으로 순서의 같은 자리에 다시 붙이고 대체 텍스트도 남기며, 그렇게 했다는 것과 유지하지 못한 클릭 트리거 효과를 알려 줍니다. 다른 상자에서 복사해 온 부품이 기존 줄과 같은 줄로 표시되어 있으면, 설명은 바로 옆에 있는 번호표와 함께 남습니다. 번호표 사본이 너무 넓어 슬라이드에 설명이 들어갈 자리가 없으면, 설명은 남겨 두고 그 번호표 사본을 줄이라고 알려 줍니다. 설명 상자가 다른 도형과 함께 묶였거나 두 개 있는 슬라이드는 건너뛰고 알려 줍니다.
  - **`Highlight Box`**: 슬라이드 정중앙에 바탕 없는 사각형을 번호표 색 1.5pt 테두리로 만들고 선택해 둡니다. 가리킬 화면 부분 위로 끌어다 놓으면 됩니다.
  - **`Badge Settings`**: 색(진빨강·진회색·검정·More Colors), 크기(0.2/0.25/0.3인치), 스타일(1, 2, 3 / A, B, C / a, b, c, Z 다음은 AA). 번호표는 항상 원이고, 숫자는 어두운 색 위에서 흰색, 밝은 색 위에서 검정입니다. 스타일을 바꾸면 1, A, a부터 다시 시작하고, 번호표를 선택한 채 누르면 그 다음 순서를 새 스타일로 씁니다(C 선택, 스타일 1, 2, 3 → 4). 기본값은 진빨강, 0.2인치, 1, 2, 3입니다. (1.6.0에서 모양, 글자색, 크기 직접 입력을 없앴습니다.)

### 4. 이미지 추출과 설정 관리

- **`Export Images`**: 숨김 슬라이드를 제외한 슬라이드를 실행마다 새 타임스탬프 하위 폴더에 PNG로 저장합니다. 한글 파일명을 안전하게 보존하며, 리본의 `Slides` 입력 범위(`g_sSlideNumbers`)와 너비 설정이 연동됩니다. 저장 위치는 `문서\PPT_ImageExport`이고, 끝나면 그 폴더를 열어 줍니다. 대량 슬라이드 내보내기 시 ESC 키로 언제든 안전 취소가 가능합니다.
- **`Copy Slide`**: 지금 보고 있는 슬라이드를 PNG/JPG 이미지로 클립보드에 복사합니다. 너비(Slide Width, 기본 1000px), 테두리(Draw image outline), 포맷(PNG/JPG)은 모두 `Settings`를 따릅니다. `Send to me`, `Export Images`와 같은 너비를 씁니다. Teams, 메일, 문서에 바로 붙여넣을 수 있습니다.
- **개발자 탭 기본 설정 (`PL Tools Settings`)**: 이메일 도메인, SMTP 서버와 포트를 사용자별로 저장합니다(글꼴과 스탬프 문구는 PL Tools 탭 메뉴에서 정합니다). `Send to me`는 본인(발신자)에게만 보냅니다. 그룹 헤더 레이블에 현재 설치된 버전(예: `Current Version 1.7.1`)이 동적으로 표시됩니다.
- **다국어(영문/폴란드/한국어) 유니코드 지원 (`PL_MsgBox`)**: Win32 `MessageBoxW` 유니코드 엔진을 전역 탑재하여, 영문 및 폴란드어 Windows/Office 환경에서도 한글 제목, 본문, 알림 메시지가 글자 깨짐(Mojibake) 없이 선명하게 표시됩니다. 이메일 발송 전 확인창(`Confirm Send via Notes`)에서도 긴 본문과 줄바꿈을 안전하게 미리 볼 수 있습니다.
- **한글 첨부파일명 지원**: `Send to me`와 `Send via Notes`에서 PowerPoint 원본을 첨부하면 UTF-8 MIME 파일명과 호환용 MIME encoded-word를 함께 기록하여 한글 이름이 공란이나 깨진 문자열로 표시되지 않게 합니다.
- **`Check for Updates`**: 개발자 탭(또는 PL Tools 탭 오른쪽 끝의 `Check Updates`)에서 현재 버전과 [공개 PL Tools 정식 릴리즈](https://github.com/KwangBeomPark/03_vba_PPT_Addin/releases)를 비교합니다. 새 버전이 있으면 사용자 확인 후 `%LOCALAPPDATA%\PLToolsPPTAddin\Updates\v버전`에 `.ppam`을 다운로드하고, GitHub 릴리즈의 파일 크기와 SHA-256 digest를 모두 검증합니다. 실행 중인 애드인은 자동 교체하거나 실행하지 않습니다.
- **새 버전 알림 (`Daily Update Check`)**: 켜져 있으면(기본값) PowerPoint 시작 시 하루(날짜 기준) 한 번 백그라운드에서 최신 릴리즈를 확인합니다. 요청은 비동기로 보내 시작을 지연시키지 않으며, 새 버전이 있으면 PL Tools 탭의 `Check Updates` 버튼이 파란 정보 아이콘 대신 빨간 느낌표와 함께 `New vX.Y.Z`로, 개발자 탭 버튼 라벨이 `Update Available (vX.Y.Z)`로 바뀝니다. 업데이트할 때까지 홈 탭 오른쪽 끝에도 같은 버튼이 나타납니다. 확인 응답이 온 뒤 슬라이드나 도형을 클릭하거나, 창을 바꾸거나, 프레젠테이션을 열거나, PL Tools를 쓰면 바로 바뀝니다. 자동으로 다운로드하거나 설치하지 않으며, 개발자 탭의 `Daily Update Check`로 끌 수 있습니다. 확인 상태는 레지스트리가 아니라 `%LOCALAPPDATA%\PLToolsPPTAddin\update-check.ini`에 저장됩니다.

## 리본 배치

- **PL Tools 탭**(홈 탭 바로 오른쪽), 그룹 여섯 개:
  - **`Adjust`**: 맞춤, 간격 동일하게, `Line -` / `Line +`, `Merge Text` `⌄`, `Split Text`
  - **`Table`**: `Table Lines`, `Highlight Minus`, `Highlight Up`, `Table Settings`
  - **`Manual`**: `Add Badge`, `Renumber Badges`, `Notes Box`, `Highlight Box`, `Badge Settings`
  - **`Format`**: `Apply Font` `⌄`, `Add Title` `⌄`, `Page Numbers` `⌄` (단추는 자주 쓰는 일을 바로 하고, `⌄`에 나머지와 설정)
  - **`Send`**: `Send to me`, `Settings`, `Slides`, `Copy Slide`, `Export Images`, `Send via Notes`
  - **`Update (v1.7.1)`**: `Check Updates`. 그룹 이름에 설치된 버전이 보입니다.
- **홈 탭**: 새 버전이 있을 때만 오른쪽 끝에 빨간 `New vX.Y.Z` 버튼이 나타납니다. (1.6.1까지는 모든 도구가 홈 탭에 있었습니다.)
- **개발자 탭**:
  - **`PL Tools Settings (Current Version 1.7.1)`**: 그룹 헤더에서 현재 버전을 즉시 확인하며, 메일 도메인과 SMTP 서버 정보를 관리합니다.
  - **`PL Tools Update`**: `Check for Updates`로 최신 릴리즈를 확인하고, `Daily Update Check`로 자동 확인을 켜고 끕니다.

### 키보드 단축 키(KeyTip)

`Alt`를 누르면 리본에 KeyTip이 표시됩니다. PL Tools 탭은 `Alt, P L`입니다. (1.6.1까지는 홈 탭의 `Alt, H, Y …`였습니다.)

| 컨트롤 | KeyTip | 메뉴 안 항목 |
| --- | --- | --- |
| 왼쪽 / 가운데 / 오른쪽 맞춤 | `Alt, P L, A L` / `A C` / `A R` | |
| 위 / 중간 / 아래 맞춤 | `Alt, P L, A T` / `A M` / `A B` | |
| 가로 / 세로 간격 동일하게 | `Alt, P L, D H` / `D V` | |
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
| `Send via Notes` | `Alt, P L, V` | Slide 1~3 노트 `1`~`3` |
| `Apply Font` `⌄` | `Alt, P L, A F` | Current `C`, All `A`, Masters `M`, Font Settings `S` (Asian `A`, English `E`, From Selection `U`) |
| `Add Title` `⌄` | `Alt, P L, I` | Title `T`, Clear Below `B`, Title Settings `E` (Size `Z`, Color `C`, Divider Position `P`, Divider Weight `W`), Add Stamp `S`, Clear Stamp `R`, Stamp Settings `M` (Text `T`, Color `C`) |
| `Page Numbers` `⌄` | `Alt, P L, P` | Whole `W`, Section `E`, Clear No. `C`, Skip First `K`, Format `F` |
| `Check Updates` / `New vX.Y.Z` | `Alt, P L, U` (홈 탭: `Alt, H, Y U`) | |
| 개발자 탭 기본 설정 | `Alt, L, Y D/S/P` | Email Domain `YD`, SMTP Server `YS`, SMTP Port `YP` |
| 개발자 탭 업데이트 | `Alt, L, Y U/L` | Check for Updates `YU`, Daily Update Check `YL` |

`⌄`가 있는 단추는 KeyTip이 메뉴를 열고, 첫 항목이 단추와 같은 일을 합니다. 예: `Alt, P L, A F`, Enter = `Apply Font` 한 번 클릭. 마지막 열의 글자는 열린 메뉴 안에서 듣지 않을 수 있으며, 방향키와 Enter는 됩니다.

## 설치 방법

### 배포본 설치

1. [Releases](https://github.com/KwangBeomPark/03_vba_PPT_Addin/releases)에서 `App03_PLToolsPPTAddin_Setup_v<버전>.exe`를 내려받습니다.
2. PowerPoint를 모두 닫고 실행합니다. 관리자 권한은 필요 없고, 이전 PL Tools 버전은 자동으로 정리됩니다.
3. PowerPoint를 열면 홈 탭 바로 오른쪽에 **PL Tools** 탭이 있습니다. 메일을 보내려면 먼저 개발자 탭에서 이메일 도메인과 SMTP 서버를 정합니다.

새 버전이 나오면 빨간 `New vX.Y.Z` 버튼으로 알려 줍니다(위의 `Check for Updates` 참고). 아래 내용은 애드인을 직접 빌드할 때 필요합니다.

### 필요한 환경

- Windows 데스크톱용 Microsoft PowerPoint
- VBA 매크로 실행이 허용된 환경
- RibbonX XML을 삽입할 수 있는 Custom UI Editor 또는 호환 도구(소스에서 손으로 설치할 때만. `Build-Addin.ps1`에는 필요 없음)
- 이메일 기능을 사용할 경우, 조직 정책에 맞게 설정된 SMTP 환경

이 저장소에는 전체 VBA 소스와 RibbonX XML이 있습니다. 서명한 애드인과 설치 파일은 소스 폴더가 아니라 GitHub Releases에 있습니다.

### 원클릭 자동 빌드 및 설치

저장소를 클론한 후 PowerShell에서 다음 명령을 실행하면 모든 VBA 모듈과 RibbonX가 자동 컴파일되어 애드인으로 즉시 등록됩니다:

```powershell
powershell -ExecutionPolicy Bypass -File scripts\Build-Addin.ps1
```

### 소스에서 설치

1. PowerPoint를 엽니다.
2. `Alt + F11`을 눌러 VBA 편집기를 엽니다.
3. 아래 모듈을 VBA 프로젝트로 가져옵니다.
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
4. `src/ribbon/ribbonManu.xml`을 Custom UI Editor 또는 Office RibbonX 호환 도구로 적용합니다.
5. PowerPoint에서 매크로 실행을 허용합니다.
6. VBA 편집기에서 `Debug > Compile VBAProject`를 실행합니다.
7. 저장소 루트에서 `powershell -ExecutionPolicy Bypass -File scripts\Test-StaticChecks.ps1`를 실행해 정적 소스 검사를 수행합니다.
8. 서명 전 `python scripts\test_unicode_attachment_live.py --source-pptm release\PLToolsPPTAddin_v1_7_1.pptm`을 실행해 한글 첨부파일명 MIME 헤더를 확인하고, `python scripts\test_update_button_live.py`로 업데이트 버튼(PL Tools 탭과 홈 탭의 빨간 아이콘과 `New vX.Y.Z`, 최신이면 홈 탭에서 사라짐, 슬라이드 클릭으로 반영, 네트워크 필요)을 확인합니다. 1.7.1에 디지털 서명을 적용하고 직접 설치한 뒤 `python scripts\test_page_numbers_live.py`를 실행합니다. `python scripts\run_full_addin_live_test.py`는 샘플 자료로 메일을 뺀 기능을 한 번에 확인하는 시험이며, 저장소에 없는 `release\샘플.pptx`를 직접 준비해야 합니다.

### Excel VBA를 이용한 내부 배포

사내 사용자의 첫 설치는 별도의 Excel 애드인 설치기가 맡습니다. 설치기는 `.ppam`을 등록하고 SMTP·도메인·폰트 값을 아래 `PL_Suite` 레지스트리에 씁니다. 키 목록은 [Excel VBA 배포 가이드](docs/excel-vba-installer.md)에 있습니다. 공개 저장소에는 실제 회사 서버와 도메인을 넣지 않습니다.

서명된 정식 버전을 업데이트 채널에 게시할 때는 [릴리즈 절차](docs/release-process.md)의 버전·파일명·검증 규칙을 따릅니다.

## 설정과 보안

설정값은 VBA의 `SaveSetting` / `GetSetting`을 통해 Windows 사용자별 Registry의 `HKCU\Software\VB and VBA Program Settings\PL_Suite\App_PPT`(PowerPoint 전용 구역)에만 저장됩니다. Excel 애드인 같은 다른 PL Suite 앱은 같은 글꼴·SMTP라도 자기 값을 따로 씁니다. 값은 PL Tools 탭 메뉴와 개발자 탭에서 정하거나 Excel 설치기가 씁니다. 1.5.3를 처음 켤 때, 이 PC의 공용 구역 `PL_Suite\Common`에 있던 값을 `App_PPT`로 한 번 복사합니다(`App_PPT`에 이미 있는 값이 우선, `Common`은 그대로 둠). 예전 버전의 `PLToolsPPTAddin\Settings` 값은 `App_PPT`로 옮긴 뒤 그 옛 키를 지웁니다. 최초 기본값은 한글 `Malgun Gothic`, 영문 `Arial Narrow`, SMTP 포트 `25`이며, 이메일 도메인과 SMTP 서버는 비어 있습니다.

> **발신자 주소 생성 원칙**: 발신자 이메일 주소를 직접 입력하지 않습니다. 현재 Windows 사용자명을 소문자로 변환한 뒤, 개발자 탭에서 설정한 이메일 도메인을 결합해 생성합니다. 예를 들어 Windows 사용자명이 `honggildong`이고 이메일 도메인이 `@company.com`이면 발신자 주소는 `honggildong@company.com`입니다. 이메일 도메인이나 SMTP 서버가 비어 있으면 발송하지 않습니다.

현재 이메일 전송은 사용자가 직접 설정한 인증 없는 non-SSL SMTP 서버를 기준으로 동작합니다. 따라서 실제 조직 환경에 적용하기 전에는 IT·보안 정책과 SMTP 전송 방식을 반드시 확인해야 합니다. 저장소에는 내부 SMTP 주소, 회사 도메인, 인증 정보, 토큰, API 키, 개인 경로, 고객명, 실제 업무 문서를 넣지 않습니다.

## 프로젝트 구조

- `src/ribbon/ribbonManu.xml`: PowerPoint의 PL Tools 탭, 홈 탭, 개발자 탭의 RibbonX UI 정의
- `src/vba/Mod00_Common.bas`: 제목·본문 기본값, HTML 인코딩, 입력 파싱, Win32 유니코드 MessageBoxW(PL_MsgBox) 등 공용 함수
- `src/vba/Mod01_sendingEmail.bas`: 슬라이드 이미지 변환, 용량 확인, CID 메일 전송
- `src/vba/Mod02_Font.bas`: 텍스트·표·다중 중첩 그룹·SmartArt 내부 폰트 일괄 적용
- `src/vba/Mod03_ImgSave.bas`: 보이는 슬라이드 PNG 저장, 현재 슬라이드 PNG 클립보드 복사
- `src/vba/Mod04_Template.bas`: 제목선, 보안 문구, 쪽번호, 하단 번호 정리 도구
- `src/vba/Mod05_Settings.bas`: 사용자 설정 저장·검증(`PL_Suite` 레지스트리)과 옛 `PLToolsPPTAddin\Settings` 값의 1회 이전
- `src/vba/Mod06_AutoConfig.bas`: 민감하지 않은 최초 기본값 초기화
- `src/vba/Mod07_NotesEmail.bas`: 슬라이드 노트의 `[PL_TOOLS_EMAIL]` 파싱과 전송
- `src/vba/Mod08_Update.bas`: 공개 릴리즈 버전 확인, Semantic Version 비교, 검증된 업데이트 다운로드, 하루 1회 백그라운드 확인과 `New vX.Y.Z` 버튼
- `src/vba/Mod_RibbonState.bas`: RibbonX 콜백과 실제 기능 연결
- `src/vba/Mod09_Adjust.bas`: `Line -` / `Line +`
- `src/vba/Mod10_Table.bas`: `Table Lines`
- `src/vba/Mod11_TextBoxes.bas`: `Merge Text`, `Split Text`
- `src/vba/Cls_AppEvents.cls`: PL Tools를 누르지 않아도 백그라운드 업데이트 확인 결과를 업데이트 버튼에 반영하는 PowerPoint 이벤트
- `assets/manual.ko/en/pl.png`: README의 전체 버튼 안내 그림
- `assets/pltools-demo.ko/en/pl.gif`: 자막이 있는 시연 영상
- `docs/manual/`: 3개 국어 2장짜리 PowerPoint 매뉴얼과 README에 넣는 1쪽 그림
- `release/`: 로컬 빌드·서명·패키징 산출물 폴더 (저장소에 넣지 않음. 서명한 설치 파일은 GitHub Releases에 게시)
- `docs/excel-vba-installer.md`: Excel 설치기가 써야 하는 `PL_Suite` 레지스트리 키 목록
- `docs/release-process.md`: 공개 업데이트 채널의 버전, 서명, 파일명, 릴리즈 검증 절차

## 공개 전 검토 항목

- 실제 업무 PPT, 숨김 슬라이드, 메모, 문서 속성, 첨부 개체가 저장소와 릴리즈 파일에 없는지 확인합니다.
- PowerPoint 안에서 RibbonX 삽입, `Debug > Compile VBAProject`, 버튼별 동작을 확인합니다.
- 이메일 도메인과 SMTP 서버가 비어 있을 때 발송이 차단되는지 확인합니다.
- 잘못된 SMTP 포트, 이메일 주소, 슬라이드 범위가 저장·발송 전에 거부되는지 확인합니다.
- 숨김 슬라이드 제외, 첨부 파일 저장 확인, 10MB 경고와 20MB 차단을 확인합니다.
- `Export Images`가 활성 프레젠테이션을 저장하지 않고, 기존 내보내기 폴더를 보존하며, 새 실행 폴더를 표시하는지 확인합니다.
- `Clear Content Below Divider`가 PL Tools 구분선 없는 슬라이드를 건너뛰고, 백업 복사본을 만든 뒤 확인된 직접 슬라이드 도형만 삭제하는지 확인합니다.
- `scripts\Test-StaticChecks.ps1`, `scripts\test_unicode_attachment_live.py`, `scripts\test_page_numbers_live.py`를 실행한 뒤 위의 PowerPoint 내부 컴파일·버튼 검사를 수행합니다.
- `python scripts\test_badge_ribbon_live.py`(필요하면 `--ppam <서명한 ppam>`)를 실행합니다. 마우스를 슬라이드 위에 둔 채 실제 리본(Alt, P, L, B)으로 `Add Badge`를 눌러 번호표 1, 2가 마우스 자리에 생기는지 확인합니다. 매크로를 직접 부르는 시험은 리본 콜백을 거치지 않아, 1.5.4는 버튼이 동작하지 않는데도 통과했습니다. `--mixed-scale`을 붙여 한 번 더 실행합니다. Windows 화면 배율을 잠깐 바꿔 배율이 다른 모니터 두 대(100%와 150%)를 재현하고 되돌립니다. 키 입력을 보내므로 다른 사람이 PC를 쓰지 않을 때만 실행합니다.
- `python scripts\test_adjust_tools_live.py`(필요하면 `--ppam <서명한 ppam>`)를 실행합니다. PL Tools 탭에 Office가 실제로 할당한 KeyTip을 읽고, 새 버튼을 실제 리본에서 눌러 줄간격, `Renumber Badges`, 번호표 끼워 넣기를 확인합니다. PowerPoint를 앞으로 가져오지만 키 입력은 보내지 않습니다.
- `python scripts\test_table_text_live.py`(필요하면 `--ppam <서명한 ppam>`)를 실행합니다. 실제 리본에서 `Table Lines`, `Merge Text`, `Split Text`를 눌러 선·배경·머리글, 합친 순서와 서식, 나눈 뒤 글자 위치, 한 번의 실행 취소, 거절 조건을 확인합니다. 키 입력은 보내지 않습니다.
- `python scripts\test_manual_tools_live.py`(필요하면 `--ppam <서명한 ppam>`)를 실행합니다. 실제 리본으로 `Notes Box`와 `Highlight Box`를 눌러 설명 상자(위치, 테두리, 번호 순서의 줄, `Apply Font` 글꼴의 11pt 글자, 줄 추가 전 질문, 남겨 둔 줄, 한 번의 실행 취소)와 강조 상자를 확인합니다. PowerPoint는 설치되지 않은 아시아 글꼴 이름을 버리므로, 시험 동안 한글 글꼴 설정을 맑은 고딕으로 바꿨다가 되돌립니다. 키 입력을 보내므로 다른 사람이 PC를 쓰지 않을 때만 실행합니다.
- 리본 아이콘과 KeyTip은 `scripts\Test-Icons.ps1`(모든 `imageMso`가 실제 Office 아이콘인지)과 `python scripts\test_adjust_tools_live.py`(Office가 실제로 할당한 KeyTip)으로 확인합니다. 작업 결과 표시, 실행 취소, 슬라이드 복사, 업데이트 버튼 라벨은 `python scripts\test_ux_features_live.py`로 확인합니다. 키 입력까지 검사하는 `--keys` 옵션은 PowerPoint를 앞으로 가져와 키를 보내므로 다른 작업을 하지 않는 PC에서만 사용합니다.

## 알려진 제한사항

- 숨김 슬라이드는 이메일 전송과 이미지 저장에서 제외됩니다.
- SMTP 메일 발송은 인증이나 SSL이 필요 없는 서버 환경을 기준으로 합니다.
- 실제 배포 전에는 반드시 PowerPoint 내부에서 컴파일과 버튼 클릭 테스트를 해야 합니다.
- RibbonX XML은 Office RibbonX를 지원하는 도구로 별도 삽입해야 합니다.
