# ZMR007 입고내역 집계표 자동화 (`zmr007_pv`)

SAP GUI(`ZMR007`)에서 입고내역을 추출하고, SAP가 자동으로 여는 Excel을 안전하게 닫은 뒤 숨김 Excel에서 `raw` / `pv` / `pv_XX` 피벗테이블을 자동 생성하는 도구입니다.

## 주요 기능

- **동일 파일 재사용**: 저장 폴더에 같은 이름의 파일(`입고내역집계표(YYYYMM YYYYMM).xlsx`)이 이미 있으면 SAP 조회를 생략하고 기존 파일 기준으로 피벗 작업만 수행합니다.
- **SAP 충돌 방지 재시작**: 기존 SAP 세션을 정리·종료한 뒤 새로 로그인해 조회합니다.
- **SAP 자동 실행 Excel 자동 종료**: Windows ROT 전체 탐색으로 다중 Excel 인스턴스·OneDrive URL 환경에서도 SAP가 자동으로 연 통합문서를 팝업 없이 닫고 파일 잠금 해제를 확인합니다.
- **배치파일(`.bat`) 없이 GUI 실행**: Python 내장 `tkinter` 기반 `zmr007_gui.pyw` 더블클릭 또는 바탕화면 바로가기(`.lnk`)로 바로 실행할 수 있습니다.
- **PC 환경 자동 탐색**: 32/64비트 `saplogon.exe`와 현재 계정의 OneDrive 경로를 자동 탐색하고, 마지막 입력값을 `zmr007_config.json`에 저장합니다.

## 구성 파일

| 파일 | 설명 |
|---|---|
| `zmr007_gui.pyw` | 더블클릭으로 실행하는 GUI 런처 (추천) |
| `zmr007_pivot.py` | SAP 조회·Excel 종료·피벗 생성 핵심 모듈 (CLI 실행도 가능) |
| `requirements.txt` | 필수 패키지 목록 (`pywin32` 1개) |

## 다른 PC에서 처음 사용할 때

1. **Python 3.10+** 설치 후 필수 패키지 설치:
   ```bash
   pip install -r requirements.txt
   ```
2. **SAP GUI 스크립팅 옵션 확인** (최초 1회):
   - SAP Logon → 옵션 → 접근성 및 스크립팅 → 스크립팅
   - `스크립팅 사용` 체크
   - `스크립트가 SAP GUI에 연결할 때 알림` / `세션을 열 때 알림` 체크 해제
   - SAP 로그인 언어는 **한국어(KO)** 기준입니다.
3. **실행 (`.bat` 불필요)**:
   - `zmr007_gui.pyw` 파일을 더블클릭해 실행합니다.
   - GUI 우측의 **`바탕화면 바로가기 생성`** 버튼을 누르면 `cmd`/`.bat`을 거치지 않고 `pythonw.exe`로 바로 뜨는 바탕화면 아이콘(`.lnk`)이 만들어집니다.
   - 터미널에서 바로 실행할 수도 있습니다:
     ```bash
     python zmr007_pivot.py
     ```
