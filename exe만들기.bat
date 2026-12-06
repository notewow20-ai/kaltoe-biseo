@echo off
chcp 65001 >nul
rem 코드를 고친 뒤 이 파일을 두 번 누르면 칼퇴비서.exe 를 다시 만들어요. (결과: kaltoe\배포\칼퇴비서.exe)
cd /d "%~dp0"
python -m PyInstaller --noconfirm --onefile --windowed --name 칼퇴비서 --collect-all customtkinter --collect-all tkinterdnd2 --hidden-import pypdf --icon "%~dp0assets\icon.ico" --add-data "%~dp0assets;assets" --paths "%~dp0." --distpath "%~dp0..\배포" --workpath "%TEMP%\kaltoe_build" --specpath "%TEMP%\kaltoe_build" "%~dp0gui.py"
echo.
echo 완료: %~dp0..\배포\칼퇴비서.exe
pause
