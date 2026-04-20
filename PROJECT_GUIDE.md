# 교실 자리배치 플래너 (Seat Planner) - 프로젝트 현황

> **GitHub**: https://github.com/sukminpark/seat-planner (Private)  
> **프로젝트 경로**: `d:\AI_club\자리배치`  
> **최종 커밋**: `feat: robust excel student list upload, print optimization, and UI polish`  
> **마지막 작업일**: 2026-04-20

---

## 기술 스택

| 항목 | 기술 |
|------|------|
| 프레임워크 | React + Vite |
| 스타일링 | Vanilla CSS (CSS Variables 기반 테마) |
| PDF/Excel 생성 | html2canvas + jsPDF + ExcelJS |
| 엑셀 전처리 | JSZip |
| 배포 | Vercel (프로덕션 배포 완료) |

## 실행 방법

```bash
cd d:\AI_club\자리배치
npm install
npm run dev
# 브라우저에서 http://localhost:5173/ 접속
```

## 배포 방법

```bash
npx vercel --prod
```

---

## 주요 기능

### 1. 초기 설정 모달
- 행/열 수 입력 (기본 5×5)
- 사진 폴더 선택 (가져온 사진 수 표시)
- 파일명 전체(확장자 제외)를 이름으로 인식 (예: `31101(홍길동).png` → `31101(홍길동)`)

### 2. 좌석 배치
- **드래그앤드롭**: 대기 학생 → 좌석, 좌석 → 좌석, 좌석 → 대기 영역
- **좌석 제외**: 클릭으로 좌석 사용/미사용 토글 (X 표시)
- **좌석 번호**: 왼쪽 교탁쪽(아래)부터 1번 시작, 위로 증가 후 다음 열로 이동

### 3. 랜덤 배치
- 학생 리스트와 좌석 리스트 모두 셔플 (완전 무작위)
- **랜덤 제외 기능**: 개별 체크박스 + `[전체 제외/해제]` 버튼
- 제외된 학생은 랜덤 배치 대상에서 빠짐
- **셔플 애니메이션**: 약 1.25초간 시각적 셔플 효과 후 최종 배치 (팝 효과)
- **랜덤 배치 비활성화**: 대기 학생이 없거나 빈자리가 없으면 버튼 자동 비활성화
- **재배치 기능**: 랜덤 배치 후 `🔄 재배치` 버튼 활성화 (인디고 그래디언트), 직전 상태에서 재셔플 가능
  - 수동 드래그/배치 초기화 시 재배치 버튼 자동 숨김

### 4. 내보내기
- **PDF 저장**: A4 용지, 자리배치+교탁 영역만 캡처, 다크/라이트 배경색 반영
- **엑셀 내보내기**: 사진 포함 여부 선택 모달
  - 📸 사진 포함 (.xlsx): 사진+이름+테두리+교탁, 한 페이지 자동 맞춤, 가운데 정렬, 이름 shrinkToFit
  - 📄 사진 미포함 (.csv): 기존 CSV 방식

### 5. 학생 추가
- **메인 화면 학생 추가**: 사이드바의 `➕ 학생 추가` 버튼으로 이미지 파일 다중 선택 추가
- 파일명에서 확장자 제거 → 이름으로 사용 (기존 폴더 선택과 동일 로직)

### 6. UI/UX
- **라이트/다크 모드 토글**: CSS Variables 기반 부드러운 전환
- **사이드바 크기 조절**: 드래그로 대기 영역과 배치 영역 비율 변경 (기본 320px)
- **Ctrl+스크롤 확대/축소**: 자리배치 영역만 CSS zoom 적용, `safe center`로 상단 잘림 방지
- **마우스 오버 시 X 버튼**: 배치된 학생 제거 버튼은 hover 시에만 표시
- **파비콘**: 교실 배치도 컨셉 SVG

### 7. 사진 명렬표(XLS) 업로드
- **순서 기반 매칭(Sort & Pair)**: 엑셀 내 사진과 텍스트(3학년 11반...)를 각각 추출하여 물리적 배치 순서(Top-to-Bottom, Left-to-Right)대로 일대일 매칭
- **JSZip 전처리**: ExcelJS의 병합 셀 로딩 버그를 방지하기 위해 파일 로드 전 XML에서 `mergeCells` 메타데이터를 제거
- **유연한 파싱**: 엑셀 형식이나 병합 상태에 관계없이 시각적인 순서만 맞으면 23명 학생 정보를 정확히 추출 가능

### 8. 인쇄(Print) 기능
- **전용 인쇄 버튼**: 상단 액션 바에 `🖨️ 인쇄` 버튼 배치 (window.print() 호출)
- **인쇄 최적화 (CSS)**: `@media print`를 통해 다크 모드와 무관하게 항상 흰색 배경으로 출력, 불필요한 UI 숨김, A4 용지 너비에 맞춰 자동 확장
- **PDF 저장**: 인쇄 버튼과 별도로 `PDF 저장` 기능 유지 (html2canvas 기반)

---

## 파일 구조

```
d:\AI_club\자리배치\
├── index.html              # HTML 진입점 (파비콘, 타이틀)
├── package.json            # 의존성 (html2canvas, jspdf, exceljs)
├── vite.config.js          # Vite 설정
├── public/
│   ├── favicon.svg         # 커스텀 파비콘
│   └── icons.svg           # 아이콘 스프라이트
└── src/
    ├── main.jsx            # React 진입점
    ├── App.jsx             # 메인 컴포넌트 (전체 로직)
    ├── App.css             # 컴포넌트 스타일 (테마 매핑, 레이아웃)
    └── index.css           # 글로벌 CSS 변수 (라이트/다크 색상 토큰)
```

### 핵심 파일 역할

| 파일 | 역할 | 주요 내용 |
|------|------|----------|
| [App.jsx](file:///d:/AI_club/자리배치/src/App.jsx) | 메인 로직 | 상태 관리, 폴더 선택, 드래그앤드롭, PDF/엑셀 내보내기, 줌, 사이드바 리사이즈 |
| [App.css](file:///d:/AI_club/자리배치/src/App.css) | 스타일 | 테마 매핑, 글래스모피즘, 레이아웃, 좌석/카드 스타일 |
| [index.css](file:///d:/AI_club/자리배치/src/index.css) | CSS 변수 | `--bg-dark/light`, `--text-dark/light`, `--btn-secondary-*` 등 색상 토큰 |

---

## 핵심 디자인 결정

### 1. CSS Variables 기반 테마
- `index.css`에 `--변수명-dark` / `--변수명-light` 쌍으로 정의
- `App.css`의 `.theme-dark` / `.theme-light` 클래스에서 `--변수명`으로 매핑
- 컴포넌트에서는 `var(--변수명)`만 사용 → 테마 무관 코드

### 2. 좌석 번호 계산
```javascript
// 열(col) 기준 아래→위, 왼쪽→오른쪽
seatNumber = (seat.id % cols) * rows + (rows - Math.floor(seat.id / cols))
```

### 3. 엑셀 이미지 레이아웃
- ExcelJS `tl` + `ext` 방식 (픽셀 직접 지정)
- `colWidthChars = 11.5` (ExcelJS→Excel 변환 차이 보정)
- `imgWidthPx = 90`, `imgHeightPt = 85`
- 학생 셀: 가는 테두리(thin) + 얇은 안쪽 테두리(thin)
- 용지 설정: A4, 세로방향(Portrait)
- 학생 간 간격: 행간(height: 16), 열간(width: 3.0) - 기존 대비 2배 확대

### 4. PDF 캡처 대상
- `seat-map-container` 전체가 아닌 `grid-wrapper` (`#grid-wrapper-capture`)만 캡처
- 줌 상태 무관하게 원본 비율로 출력 (캡처 전 `mapScale=1` 설정 후 복원)

### 5. 사진 명렬표 매칭 로직 (Sort & Pair)
- 엑셀 내 학생 정보(`match(/(\d+)학년 (\d+)반 (\d+)번 (.+)/)`)와 이미지 리스트를 각각 수집
- `posSort`: `row` 우선, 같으면 `col` 순으로 정렬 (약간의 행 오차 무시 로직 포함 가능)
- 정렬된 두 리스트를 인덱스 순서대로 1:1 매칭하여 `newStudents` 생성

---

## 알려진 제한사항

1. **상태 비유지**: 새로고침 시 배치 초기화 (localStorage 미사용)
2. **사진 가로형 이미지**: `object-fit: cover`로 인해 가로형 사진이 확대 잘림 (이도적 유지)

---

## 향후 작업 제안

- [ ] `localStorage`로 현재 배치 상태 저장/복원
- [ ] 이미지 파일 필터링 (비이미지 파일 제외 로직 강화)
- [ ] 좌석 번호 커스텀 편집 기능
- [ ] 반별 설정 저장/불러오기
