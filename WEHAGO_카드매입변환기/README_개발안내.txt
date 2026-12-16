WEHAGO 카드매입 변환기 v3 - 개발 및 빌드 안내

[프로그램 실행]
- 배포된 WEHAGO_카드매입변환기_v3.exe를 실행합니다.
- Windows GUI 모드로 빌드되어 검은 명령 프롬프트 창이 별도로 뜨지 않습니다.
- 최초 실행 시 WEHAGO 업로드 서식을 한 번 등록합니다.
- 설정은 %APPDATA%\WEHAGO_카드매입변환기\settings.json 에 저장됩니다.

[소스 구성]
- WEHAGO_카드매입변환기.py : 원본 코드
- WEHAGO_카드매입변환기.spec : PyInstaller 빌드 설정 (console=False)
- requirements.txt : 고정된 Python 패키지 버전
- install.bat : 필수 패키지 설치
- run.bat : Python GUI 모드로 소스 실행
- build_windows.bat : Windows EXE 빌드

[Windows에서 재빌드]
1. Python 3.11 x64 설치
2. install.bat 실행
3. build_windows.bat 실행
4. 배포\WEHAGO_카드매입변환기_v3.exe 확인

[변환 규칙]
- 여신금융 '수수료합계(B)' 값을 WEHAGO '수수료' 열에 반영합니다.
- 승인번호가 중복되어도 임의로 삭제하지 않습니다.
