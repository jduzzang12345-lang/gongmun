@echo off
cd /d "%~dp0"
if not exist "app.py" (
  echo [오류] app.py 파일이 없습니다.
  echo zip 파일을 먼저 압축 풀기 한 뒤, 풀린 폴더 안의 build.bat 을 실행하세요.
  pause & exit /b 1
)
set PY=
where py >nul 2>nul && set PY=py
if not defined PY ( where python >nul 2>nul && set PY=python )
if not defined PY (
  echo [오류] 파이썬이 설치되어 있지 않습니다.
  echo python.org 에서 설치할 때 첫 화면 아래 "Add python.exe to PATH" 를 꼭 체크하세요.
  pause & exit /b 1
)
echo 사용하는 파이썬:
%PY% --version
echo.
echo [1/2] 필요한 부품 설치 중... (몇 분 걸립니다)
%PY% -m pip install --upgrade pywin32 pyinstaller
if errorlevel 1 (
  echo [오류] 부품 설치 실패. 인터넷이 막힌 PC일 수 있습니다. 집 PC에서 해 보세요.
  pause & exit /b 1
)
echo.
echo [2/2] 실행 파일 만드는 중...
%PY% -m PyInstaller --noconfirm --onefile --noconsole --name GongmunHwp --icon icon.ico --add-data "icon.ico;." app.py
if errorlevel 1 (
  echo [오류] 만들기 실패. 위 메시지 화면을 캡처해서 보내 주세요.
  pause & exit /b 1
)
copy /y dist\GongmunHwp.exe . >nul
echo.
echo ==========================================
echo  완료! 이 폴더에 GongmunHwp.exe 가 생겼습니다.
echo  한글 문서를 먼저 열고 GongmunHwp.exe 를 실행하세요.
echo ==========================================
pause
