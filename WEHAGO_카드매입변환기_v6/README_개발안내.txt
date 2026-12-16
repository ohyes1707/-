WEHAGO 카드매입 변환기 v6 개발 안내

- Python 3.11 / Tkinter GUI
- pandas, xlrd, openpyxl: XLS/XLSX 읽기 및 WEHAGO 서식 기반 출력
- keyring: Windows 자격 증명 관리자에 비밀번호 저장
- Playwright 등 웹 자동화 의존성 제거
- 설정: %APPDATA%\\WEHAGO_카드매입자동수집기\\settings.json
- 비밀번호: Windows Credential Manager, 서비스 WEHAGO_CARDSALES_V4
- 단위 테스트: python -m pytest -q test_v6.py
- Windows EXE: build_windows.bat

기존 v4와 동일한 사용자 설정 위치와 keyring 서비스 이름을 사용해 업체 등록 및 비밀번호를 이어받습니다.