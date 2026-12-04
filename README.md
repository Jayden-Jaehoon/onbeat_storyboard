# OnBeat — Dance Performance Storyboard Studio

댄스 퍼포먼스 촬영 스토리보드를 **다국어 Markdown 텍스트(한국어·영어·일본어) + 로컬 캡처 이미지(1세트 공용)**로 관리하고, 인쇄 및 현장 확인에 최적화된 **16:9 라이트 모드 PowerPoint(`.pptx`) 3개 언어 버전**으로 자동 생성하는 워크스페이스입니다.

Antigravity AI 스킬(`.agents/skills/dance-storyboard/SKILL.md`)이 포함되어 있어, 저장소를 클론하면 AI가 동일한 규칙으로 다국어 스토리보드 작성·이미지 매칭·PPTX 빌드를 수행합니다.

> **담당자(비개발자)용 빠른 안내:** 코드나 터미널 명령어를 몰라도 AI에게 녹음 파일·메모를 전달하고 캡처 이미지만 폴더에 넣으면 **한국어 · 영어 · 일본어** 스토리보드 PPT를 한 번에 만들 수 있습니다.
> * 🇰🇷 **[사용자 가이드 — 한국어 (`USER_GUIDE.md`)](./USER_GUIDE.md)**
> * 🇯🇵 **[ユーザーガイド — 日本語 (`USER_GUIDE.ja.md`)](./USER_GUIDE.ja.md)**

---

## 폴더 구조 및 GitHub 용량 관리 정책

실제 촬영 프로젝트의 캡처 이미지와 최종 `.pptx` 파일은 용량이 커질 수 있으므로, **GitHub에는 가벼운 규칙·스크립트·예시·다국어 텍스트 기획서만 올리고, 실제 이미지와 결과물 PPTX는 로컬에서만 관리**합니다.

```text
onbeat/
├── README.md
├── USER_GUIDE.md                             # 담당자용 AI 스토리보드 가이드 (한국어)
├── USER_GUIDE.ja.md                          # 担当者向け AI ストーリーボードガイド (日本語)
├── requirements.txt
├── .gitignore                                # projects/*/images/* 및 projects/*/output/* 제외
├── .agents/
│   └── skills/
│       └── dance-storyboard/
│           ├── SKILL.md                      # AI 작업 지시 스킬 (한·영·일 3개 언어 지원)
│           ├── references/
│           │   ├── spec.md                   # 스토리보드 작업 요구서 (규격/규칙)
│           │   └── camera-glossary.md        # 샷 사이즈 및 카메라 워크 용어집
│           └── scripts/
│               └── build_pptx.py             # storyboard.{ko,en,ja}.md + images/ -> .pptx 생성기
├── examples/
│   └── sample-performance/                   # GitHub에 포함되는 경량 예시 (3개 언어 데모)
│       ├── storyboard.ko.md
│       ├── storyboard.en.md
│       ├── storyboard.ja.md
│       ├── images/                           # 경량 데모 이미지 (01.png, 02-1.png, 02-2.png)
│       └── output/
│           ├── storyboard_ko.pptx
│           ├── storyboard_en.pptx
│           └── storyboard_ja.pptx
└── projects/                                 # 실제 로컬 작업 공간
    └── 2026-3-iconicbymistake/
        ├── storyboard.ko.md                  # Git 추적 (한국어 텍스트 기획서)
        ├── storyboard.en.md                  # Git 추적 (영어 텍스트 기획서)
        ├── storyboard.ja.md                  # Git 추적 (일본어 텍스트 기획서)
        ├── images/                           # 로컬 전용, 3개 언어 공용 (.gitignore 제외)
        └── output/                           # 로컬 전용 (.gitignore 제외)
            ├── storyboard_ko.pptx
            ├── storyboard_en.pptx
            └── storyboard_ja.pptx
```

> **참고:** 프로젝트 텍스트 기획서(`projects/<프로젝트명>/storyboard.*.md`)까지 GitHub에 올리고 싶지 않다면 `.gitignore`에 `projects/`를 추가하면 됩니다.

---

## 빠른 시작 (최초 1회 환경 설정)

```powershell
python -m venv .venv
.venv\Scripts\pip.exe install -r requirements.txt
```

---

## 새 스토리보드 프로젝트 만드는 법

> AI에게 녹음 파일이나 메모를 넘겨서 진행하는 전체 단계와 상황별 명령어 모음은 **[USER_GUIDE.md](./USER_GUIDE.md)** / **[USER_GUIDE.ja.md](./USER_GUIDE.ja.md)** 에 정리되어 있습니다.

### 1. 프로젝트 생성 및 다국어 스토리보드 작성 (`storyboard.{ko,en,ja}.md`)
녹음 파일이나 대화 메모를 AI에게 전달하며 *"이 내용으로 `2026-3-iconicbymistake` 새 스토리보드 프로젝트 만들어줘"*라고 요청합니다.  
AI가 규격(`.agents/skills/dance-storyboard/references/spec.md`)에 맞춰 `projects/<프로젝트명>/` 폴더를 생성하고 **한국어(`storyboard.ko.md`) · 영어(`storyboard.en.md`) · 일본어(`storyboard.ja.md`)** 3개 버전을 동일한 컷 번호(`#01`, `#02`, ...)로 작성합니다.

### 2. 캡처 이미지 넣기 (`images/`)
컷 번호가 확정되면 원하는 프레임을 직접 캡처해서 `projects/<프로젝트명>/images/` 폴더에 **컷 번호 규칙**에 맞춰 저장합니다. **(1세트만 넣으면 3개 언어 PPTX가 모두 공유합니다.)**

| 케이스 | 허용되는 파일명 예시 (확장자: `.png`, `.jpg`, `.jpeg`, `.webp`) | 슬라이드 배치 |
| --- | --- | --- |
| **1컷에 이미지 1장** | `01.png` 또는 `1.png` | 대형 16:9 단일 프레임 |
| **1컷에 이미지 2장 (동작 전/후)** | `01-1.png`, `01-2.png` (또는 `1-1.png`, `1-2.png`) | 좌·우 2분할 연속 프레임 (`Frame 1 → Frame 2`) |
| **1컷에 이미지 3~4장** | `01-1.png`, `01-2.png`, `01-3.png`, `01-4.png` | 2x2 그리드 자동 배치 |
| **이미지 아직 없음** | 파일 없음 | 언어별 `[이미지 대기]` 플레이스홀더 표시 |

* 하이픈(`-`)이나 언더스코어(`_`) 모두 지원합니다. (예: `1-1.png`, `01-1.png`, `01_1.png`, `1-2_end.jpg`)
* **권장 표기:** 정렬이 깔끔한 `01.png`, `01-1.png`, `01-2.png` (또는 `1-1.png`, `1-2.png`)

### 3. PowerPoint(`.pptx`) 빌드 (한·영·일 3개 버전 동시 생성)
AI에게 *"이미지 다 넣었어, PPT 만들어줘"*라고 요청하거나, 직접 아래 명령어를 실행합니다.
```powershell
# 3개 언어(ko, en, ja) 모두 한 번에 생성
.venv\Scripts\python.exe .agents\skills\dance-storyboard\scripts\build_pptx.py projects\2026-3-iconicbymistake

# 특정 언어만 생성할 때 (--lang ko | en | ja)
.venv\Scripts\python.exe .agents\skills\dance-storyboard\scripts\build_pptx.py projects\2026-3-iconicbymistake --lang ja
```

실행하면 `projects/2026-3-iconicbymistake/output/` 아래에 `storyboard_ko.pptx`, `storyboard_en.pptx`, `storyboard_ja.pptx`가 생성되며, 콘솔에 **언어별 총 컷 수 / 이미지 매칭 현황 / 누락된 컷 목록**이 출력됩니다.

---

## 예시 확인

`examples/sample-performance/` 폴더에서 **한국어(`storyboard_ko.pptx`) · 영어(`storyboard_en.pptx`) · 일본어(`storyboard_ja.pptx`)** 3개 언어 버전과 **1장짜리 컷(`01.png`)**, **2장 연속 컷(`02-1.png`, `02-2.png`)**, **미첨부 컷(플레이스홀더)**이 실제 PowerPoint에 어떻게 배치되는지 바로 확인할 수 있습니다.
