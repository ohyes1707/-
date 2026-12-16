WEHAGO 카드매입 변환기 v3 - 개발 소스

구성
- WEHAGO_카드매입변환기.py : 프로그램 원본
- WEHAGO_카드매입변환기.spec : Windows EXE 빌드 설정 (console=False)
- requirements.txt : Python 패키지
- install.bat : 최초 설치
- run.bat : 콘솔창 없이 GUI 실행(pythonw)
- build_windows.bat : Windows에서 EXE 빌드
- .github/workflows/build-windows.yml : GitHub Actions Windows 빌드 설정

Windows에서 직접 빌드하려면
1. Python 3.12 설치
2. install.bat 실행
3. build_windows.bat 실행
4. 배포 폴더의 WEHAGO_카드매입변환기_v3.exe 사용

주의: EXE는 Windows 환경에서 빌드해야 합니다. Linux 환경에서 Windows용 EXE를 직접 생성할 수 없어 이 소스 패키지에는 EXE가 포함되어 있지 않습니다.
설정 파일은 %APPDATA%\\WEHAGO_카드매입변환기\\settings.json 에 저장됩니다.