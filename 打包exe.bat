@echo off
chcp 65001 >nul
echo ==========================================
echo   顺丰网点抓取工具 - 重新打包 EXE
echo ==========================================
echo.

set PY=C:\Users\10170\AppData\Local\Programs\Python\Python38\python.exe

if not exist "%PY%" (
    echo 找不到 Python 3.8：%PY%
    echo 请先安装 Python 3.8（需带 tkinter），再修改本文件里的 PY 路径。
    pause
    exit /b 1
)

echo 正在打包，请稍候（可能需要 1-3 分钟）...
echo.

if exist "%~dp0dist\顺丰网点抓取.exe" del /f /q "%~dp0dist\顺丰网点抓取.exe"

"%PY%" -m PyInstaller --noconfirm --clean --onefile --windowed ^
  --name "顺丰网点抓取" ^
  --hidden-import pypdf ^
  --hidden-import openpyxl ^
  --collect-submodules pypdf ^
  --distpath "%~dp0dist" ^
  --workpath "%~dp0build" ^
  --specpath "%~dp0" ^
  "%~dp0sf_hk_gui.py"

echo.
if exist "%~dp0dist\顺丰网点抓取.exe" (
    echo 打包完成！EXE 位置：
    echo   %~dp0dist\顺丰网点抓取.exe
) else (
    echo 打包失败，请查看上面的错误信息。
)
echo.
pause
