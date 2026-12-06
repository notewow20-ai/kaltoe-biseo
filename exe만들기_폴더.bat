@echo off
chcp 65001 >nul
rem 빨리 켜지는 '폴더형' 칼퇴비서를 다시 만들어요. (결과: 배포_폴더\칼퇴비서\칼퇴비서.exe)
rem 나눠 줄 때는 '배포_폴더\칼퇴비서' 폴더를 통째로 (exe 와 _internal 폴더를 함께) 건네 주세요.
cd /d "%~dp0"
python -m PyInstaller --noconfirm --onedir --windowed --name 칼퇴비서 --collect-all customtkinter --collect-all tkinterdnd2 --hidden-import pypdf --icon "%~dp0assets\icon.ico" --add-data "%~dp0assets;assets" --paths "%~dp0." --distpath "%~dp0..\배포_폴더" --workpath "%TEMP%\kaltoe_build_dir" --specpath "%TEMP%\kaltoe_build_dir" "%~dp0gui.py"
echo.
echo 완료: %~dp0..\배포_폴더\칼퇴비서\칼퇴비서.exe
pause
