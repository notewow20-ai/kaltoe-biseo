@echo off
chcp 65001 >nul
rem 코드를 고친 뒤 이 파일을 두 번 누르면 exe 파일 하나짜리 칼퇴비서를 다시 만들어요. (결과: ..\배포\칼퇴비서.exe)
rem 만드는 설정은 칼퇴비서.spec 에 있어요 (쓰지 않는 라이브러리를 빼서 빨리 켜져요).
cd /d "%~dp0"
set KALTOE_BUILD=onefile
python -m PyInstaller --noconfirm --distpath "%~dp0..\배포" --workpath "%TEMP%\kaltoe_build" "%~dp0칼퇴비서.spec"
echo.
echo 완료: %~dp0..\배포\칼퇴비서.exe
pause
