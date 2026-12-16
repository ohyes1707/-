WEHAGO 카드매입 자동수집기 v4 - 개발 소스

주요 파일
- WEHAGO_카드매입변환기.py : 원본 GUI/수집/변환 코드
- WEHAGO_카드매입자동수집기_v4.spec : Windows GUI EXE 빌드 설정
- requirements.txt : Python 의존성 버전 고정
- test_v4.py : 날짜 자동 분할 테스트
- install.bat : 개발 의존성 설치
- run.bat : Python GUI 실행 (검은 콘솔창 없음)
- build_windows.bat : 테스트 및 Windows EXE 빌드
- README_사용방법.txt : 사용자 안내

빌드
- Windows 10/11 x64, Python 3.11 x64, Google Chrome 필요
- install.bat 실행 후 build_windows.bat 실행
- 실행파일은 배포/WEHAGO_카드매입자동수집기_v4.exe

보안
- 비밀번호는 Windows Credential Manager를 통해 관리하며 settings.json이나 GitHub에 저장하지 않습니다.
- GitHub에는 소스와 빌드 설정만 저장합니다.
- CAPTCHA, OTP, 공동/금융인증 등은 자동 우회하지 않습니다.

자동 수집 제한
- 사용자가 Chrome에서 로그인/추가인증을 완료하고 기간별 매입내역 조회 화면을 열어야 합니다.
- 날짜/조회/상세조회/엑셀 버튼은 현재 사이트 DOM에 맞춰 자동 탐색합니다. 사이트 UI 변경 시 코드 보완이 필요할 수 있습니다.
- 1,000건 이상은 조회기간을 반복 분할하고, 하루 단위에도 1,000건을 초과하면 대용량 이메일 요청 절차로 전환 안내합니다.