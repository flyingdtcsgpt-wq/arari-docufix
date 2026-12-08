# Arari DocuFix — 한글·워드·엑셀·파워포인트·PDF 보면서 고치기

문서를 열면 **왼쪽은 원래 모양 미리보기, 오른쪽은 고치는 곳**입니다.
고친 곳만 바꾸고 **글꼴·표 모양·그림·결재란은 원본 그대로** 저장합니다.

| 형식 | 미리보기 | 고칠 수 있는 것 |
|---|---|---|
| **HWP·HWPX** | 원래 모양 (누르면 그 문단으로 이동) | 문단·제목, 표 칸, 문단 넣기·지우기(같은 서식), 표 행 넣기, 그림 바꾸기 |
| **DOCX** (워드) | 내용 | 문단·제목, 표 칸(병합 유지), 문단 넣기·지우기, 표 행 넣기 — 문단 안 부분 굵게·색 유지 |
| **XLSX** (엑셀) | 내용 | 칸 값·수식 (차트·그림·서식·조건부 서식 그대로) |
| **PPTX** (파워포인트) | 내용 | 슬라이드 글상자·표·발표자 노트 |
| **PDF** | 원래 모양 | PDF 편집기: 글 넣기·고치기, 그림·도장, 지우기, 형광펜, 쪽 정리, 글자 인식 |

- **찾기·바꾸기** (Ctrl+F, 모두 바꾸기)
- **변환**: 워드(DOCX)·PDF·한글(HWPX)·텍스트·HTML·마크다운, **여러 문서 한꺼번에 변환**
  - 한/글 또는 MS 오피스가 설치돼 있으면 그 프로그램으로 바꿔 **모양이 그대로**
  - 없으면 내장 변환 (한글 → 워드는 내용 중심: 글·제목·표(병합 포함)·그림)
- **문서 비교** (신구대조표): 형식이 달라도 됨 (HWP ↔ HWPX ↔ DOCX …)
- 저장 전 원본은 자동 백업 (파일 → 백업 폴더 열기)
- 탐색기 우클릭 "Arari DocuFix로 열기"

## 설치
GitHub **Actions → 최근 실행 → Artifacts → ArariDocuFix-Windows** 의 `ArariDocuFix-Setup.exe`.
문서 엔진(kordoc·Node.js)이 함께 들어 있어 따로 설치할 것이 없습니다.

## 직접 빌드
Node.js 22 와 Python 3.11+ 설치 후:
```
cd engine && npm ci --omit=optional && cd ..
pip install -r requirements.txt pyinstaller
pyinstaller arari_docufix.spec --noconfirm
```
(설치 파일에 Node 를 넣으려면 `engine\node\node.exe` 로 복사 — CI 가 자동으로 함)

## 원리
- 한글 문서는 [kordoc](https://github.com/chrisryugj/kordoc)(MIT)의 서식 보존 편집(patch)·렌더를 씁니다.
- 워드·파워포인트는 글 조각(run) 단위로 바뀐 글자만 바꿔 부분 서식을 지킵니다.
- 엑셀은 셀 XML 만 직접 고쳐 나머지(차트·그림·서식)는 건드리지 않습니다.

## 라이선스
AGPLv3 (PyMuPDF). 목록: `THIRD_PARTY_NOTICES.txt`
