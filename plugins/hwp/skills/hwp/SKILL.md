---
name: hwp
description: 한글(HWP/HWPX/HML) 문서를 설치된 진짜 한글 프로그램(COM)으로 다룬다. 쪽 그림(실제 모양 확인), 채우기 전·후 비교판, 형식 변환(HWP↔HWPX↔HML), PDF 저장, 누름틀 목록·이름으로 채우기, 자리표시 치환·그림 삽입, 폴더 일괄 처리. "hwp 모양 확인", "양식 채워줘", "hwp를 hwpx로", "한글 PDF로", "누름틀", "폴더째 변환" 같은 요청이나 .hwp/.hwpx 파일이 나오면 사용. Render, compare, convert and fill Hangul documents with real Hangul.
allowed-tools: PowerShell, Bash, Read, Write
---

## 먼저 고르기: kordoc과 역할 나누기
- **내용 읽기·표 구조 뽑기·마크다운 변환** → kordoc(MCP 도구 또는 `npx -y kordoc <파일>`)을 먼저 쓴다. 표·병합 칸을 마크다운으로 살려 준다. kordoc이 없거나 실패하면 이 스킬의 `text`를 쓴다.
- **실제 모양 확인·전후 비교·형식 변환·PDF·.hwp에 바로 채우기·누름틀** → 이 스킬(`hwp.ps1`). 진짜 한글이 그리므로 모양이 실제와 같다.
- 다른 도구로 HWPX를 고쳤다면 마지막에 이 스킬의 `compare`로 원본과 비교해 깨짐·쪽 넘침을 확인한다.

## 실행
원본은 영문 임시 폴더에 복사해서 처리하므로 바뀌지 않는다. 결과는 원본 옆에 저장되고, 같은 이름이 있으면 멈춘다(새 이름을 줄 것).

```powershell
powershell -NoProfile -ExecutionPolicy Bypass -File "<이 스킬 폴더>\hwp.ps1" -Action <동작> -In "<파일 또는 폴더>" [-Out "<결과>"] [-Map "<map.json>"] [-With "<비교할 결과 파일>"] [-Compare] [-Dpi 100]
```

| 동작 | 결과 |
|---|---|
| `text` | 본문 텍스트 `.txt` |
| `png` | 쪽마다 `p01.png…` (`<이름>_pages` 폴더). 모양 확인은 이걸 Read |
| `pdf` | `.pdf` (사용자가 PDF를 요청할 때만) |
| `hml` | HWPML(XML). 구조·서식까지 고칠 때 |
| `hwpx` / `hwp` | 형식 변환 |
| `fields` | 누름틀 이름과 현재 값 → `<이름>_fields.json` (그대로 fill용 map으로 쓸 수 있음) |
| `fill` | map.json으로 채우기 → `<이름>_filled.hwp`. **`-Compare`를 붙이면 `_filled_compare.png` 비교판도 만든다(양식 채울 땐 늘 붙일 것)** |
| `compare` | `-In 원본 -With 결과` → `<결과>_compare.png` 비교판 |

- **폴더 일괄:** `-In`에 폴더를 주면 안의 .hwp/.hwpx/.hml을 한글 한 번 켜서 모두 처리한다(하위 폴더 제외). 결과가 이미 있는 파일은 건너뛰고, 실패한 파일은 `FAILED:`로 적고 계속한다. `compare`는 폴더로 못 한다.
- **비교판 읽는 법:** 맨 위 띠가 초록이면 쪽수 같음, 빨강이면 쪽수 바뀜. 주황 테두리 = 내용이 바뀐 쪽. 출력 줄 `changed pages:`에도 적힌다. 채우기 후 바뀐 쪽만 Read로 확인하면 된다.

## fill용 map.json (UTF-8)
```json
{ "fields": { "기업명": "예시랩" },
  "text":   { "@@DATE@@": "2026-12-06" },
  "images": { "@@FIG1@@": { "path": "C:\\...\\fig1.png", "width": 120 } } }
```
- `fields`: 누름틀 이름으로 채운다. 이름은 `fields` 동작으로 먼저 뽑는다.
- `text`: 문서 전체에서 바꾼다. 없는 글자는 `NOT FOUND`로 알려 준다.
- `images`: 처음 나온 자리표시 하나를 지우고 그림을 넣는다(width는 mm, 높이는 비율대로).
- 누름틀도 자리표시도 없으면: `hml`로 뽑아 XML을 고친 뒤 `-Action hwp -In x.hml`로 되돌린다.

## 주의
- 한글 창이 잠깐 보였다가 닫힌다(숨기면 저장할 때 멈춤). 사용자가 켜 둔 한글 창은 닫지 않는다.
- 출력 첫 줄 `security module: False`면 접근 확인 팝업이 뜰 수 있으니 사용자에게 알린다(setup.ps1).
- 120초 넘게 응답이 없으면 `Get-Process Hwp`로 새로 생긴 프로세스만 종료하고 사용자에게 알린다.
