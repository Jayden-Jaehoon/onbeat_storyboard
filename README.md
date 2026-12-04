# OnBeat — Dance Performance Storyboard Studio

댄스 퍼포먼스 촬영 스토리보드를 **Markdown 텍스트 + 로컬 캡처 이미지**로 관리하고, 인쇄 및 현장 확인에 최적화된 **16:9 라이트 모드 PowerPoint(`.pptx`)**로 자동 생성하는 워크스페이스입니다.

Antigravity AI 스킬(`.agents/skills/dance-storyboard/SKILL.md`)이 포함되어 있어, 저장소를 클론하면 AI가 동일한 규칙으로 스토리보드 작성·이미지 매칭·PPTX 빌드를 수행합니다.

---

## 폴더 구조 및 GitHub 용량 관리 정책

실제 촬영 프로젝트의 캡처 이미지와 최종 `.pptx` 파일은 용량이 커질 수 있으므로, **GitHub에는 가벼운 규칙·스크립트·예시·텍스트 기획서만 올리고, 실제 이미지와 결과물 PPTX는 로컬에서만 관리**합니다.

```text
onbeat/
├── README.md
├── requirements.txt
├── .gitignore                                # projects/*/images/* 및 projects/*/output/* 제외
├── .agents/
│   └── skills/
│       └── dance-storyboard/
│           ├── SKILL.md                      # AI 작업 지시 스킬
│           ├── references/
│           │   ├── spec.md                   # 스토리보드 작업 요구서 (규격/규칙)
│           │   └── camera-glossary.md        # 샷 사이즈 및 카메라 워크 용어집
│           └── scripts/
│               └── build_pptx.py             # storyboard.md + images/ -> .pptx 생성기
├── templates/
│   └── project-template/                     # 새 프로젝트 시작 시 복사하는 기본 틀
│       ├── storyboard.md
│       ├── images/.gitkeep
│       └── output/.gitkeep
├── examples/
│   └── sample-performance/                   # GitHub에 포함되는 경량 예시 (단일/복수 이미지 데모)
│       ├── storyboard.md
│       ├── images/                           # 경량 데모 이미지 (01.png, 02-1.png, 02-2.png)
│       └── output/storyboard.pptx            # 예시 결과물
└── projects/                                 # 실제 로컬 작업 공간
    └── 2026-3-iconicbymistake/
        ├── storyboard.md                     # Git 추적 (텍스트 기획서 백업)
        ├── images/                           # 로컬 전용 (.gitignore 제외)
        └── output/                           # 로컬 전용 (.gitignore 제외)
```

> **참고:** 프로젝트 텍스트 기획서(`projects/<프로젝트명>/storyboard.md`)까지 GitHub에 올리고 싶지 않다면 `.gitignore`에 `projects/`를 추가하면 됩니다.

---

## 빠른 시작 (최초 1회 환경 설정)

```powershell
python -m venv .venv
.venv\Scripts\pip.exe install -r requirements.txt
```

---

## 새 스토리보드 프로젝트 만드는 법

### 1. 프로젝트 폴더 생성
`templates/project-template/` 폴더를 `projects/<프로젝트명>/`으로 복사합니다. (예: `projects/2026-3-iconicbymistake/`)

### 2. 스토리보드 작성 (`storyboard.md`)
`projects/<프로젝트명>/storyboard.md`에 메타데이터, 컷별 타임코드·샷 사이즈·카메라 워크·연출 디렉션, 촬영 체크리스트를 작성합니다. (대화 메모를 AI에게 주고 *"이 내용으로 새 스토리보드 프로젝트 만들어줘"*라고 요청해도 됩니다.)

### 3. 캡처 이미지 넣기 (`images/`)
원하는 프레임을 직접 캡처해서 `projects/<프로젝트명>/images/` 폴더에 **컷 번호 규칙**에 맞춰 저장합니다.

| 케이스 | 허용되는 파일명 예시 (확장자: `.png`, `.jpg`, `.jpeg`, `.webp`) | 슬라이드 배치 |
| --- | --- | --- |
| **1컷에 이미지 1장** | `01.png` 또는 `1.png` | 대형 16:9 단일 프레임 |
| **1컷에 이미지 2장 (동작 전/후)** | `01-1.png`, `01-2.png` (또는 `1-1.png`, `1-2.png`) | 좌·우 2분할 연속 프레임 (`Frame 1 → Frame 2`) |
| **1컷에 이미지 3~4장** | `01-1.png`, `01-2.png`, `01-3.png`, `01-4.png` | 2x2 그리드 자동 배치 |
| **이미지 아직 없음** | 파일 없음 | `[이미지 대기: images/01.png]` 플레이스홀더 표시 |

* 하이픈(`-`)이나 언더스코어(`_`) 모두 지원합니다. (예: `1-1.png`, `01-1.png`, `01_1.png`, `1-2_end.jpg`)
* **권장 표기:** 정렬이 깔끔한 `01.png`, `01-1.png`, `01-2.png` (또는 `1-1.png`, `1-2.png`)

### 4. PowerPoint(`.pptx`) 빌드
```powershell
.venv\Scripts\python.exe .agents\skills\dance-storyboard\scripts\build_pptx.py projects\2026-3-iconicbymistake
```

실행하면 `projects/2026-3-iconicbymistake/output/storyboard.pptx`가 생성되며, 콘솔에 **총 컷 수 / 이미지 매칭 현황 / 누락된 컷 목록**이 출력됩니다.

---

## 예시 확인

`examples/sample-performance/` 폴더에서 **1장짜리 컷(`01.png`)**, **2장 연속 컷(`02-1.png`, `02-2.png`)**, **미첨부 컷(플레이스홀더)**이 실제 PowerPoint에 어떻게 배치되는지 바로 확인할 수 있습니다.
