@echo off
chcp 65001 >nul
setlocal
cd /d "%~dp0\.."

echo ========================================================
echo   日报工作台 · Windows 独立软件一键打包脚本
echo ========================================================
echo.

where python >nul 2>nul
if errorlevel 1 (
    echo [错误] 未检测到 Python，请先在 Windows 安装 Python 3.11 或 3.12（安装时勾选 Add Python to PATH）。
    pause
    exit /b 1
)

if not exist ".build_venv\Scripts\python.exe" (
    echo [1/4] 创建干净的打包虚拟环境...
    python -m venv .build_venv
    if errorlevel 1 exit /b 1
)

echo [2/4] 安装运行依赖与 PyInstaller...
".build_venv\Scripts\python.exe" -m pip install --upgrade pip
".build_venv\Scripts\python.exe" -m pip install -r requirements.txt pyinstaller
if errorlevel 1 (
    echo [错误] 依赖安装失败，请检查网络。
    pause
    exit /b 1
)

echo [3/4] 使用 PyInstaller 封装 Windows 独立可执行程序...
if exist "dist\日报工作台" rmdir /s /q "dist\日报工作台"
if exist "build" rmdir /s /q "build"
".build_venv\Scripts\pyinstaller.exe" --noconfirm "windows-packaging\日报工作台.spec"
if errorlevel 1 (
    echo [错误] PyInstaller 打包失败。
    pause
    exit /b 1
)

echo [4/4] 生成免安装绿色压缩包 + Windows 安装程序 Setup.exe...
if not exist "Output" mkdir "Output"
powershell -NoProfile -Command "Compress-Archive -Path 'dist\日报工作台\*' -DestinationPath 'Output\日报工作台-Windows绿色免安装版.zip' -Force"

set "ISCC="
if exist "%ProgramFiles(x86)%\Inno Setup 6\ISCC.exe" set "ISCC=%ProgramFiles(x86)%\Inno Setup 6\ISCC.exe"
if exist "%ProgramFiles%\Inno Setup 6\ISCC.exe" set "ISCC=%ProgramFiles%\Inno Setup 6\ISCC.exe"
if exist "%LOCALAPPDATA%\Programs\Inno Setup 6\ISCC.exe" set "ISCC=%LOCALAPPDATA%\Programs\Inno Setup 6\ISCC.exe"

if defined ISCC (
    "%ISCC%" "/OOutput" "windows-packaging\installer.iss"
    echo.
    echo [完成] 已生成 Windows 安装包：Output\日报工作台-Setup.exe
    echo [完成] 已生成免安装绿色版：Output\日报工作台-Windows绿色免安装版.zip
) else (
    echo.
    echo [完成] 已生成免安装绿色版：Output\日报工作台-Windows绿色免安装版.zip（可直接发给同事解压双击 日报工作台.exe）
    echo [提示] 如需标准向导式 Setup.exe 安装包，请安装免费工具 Inno Setup 6（https://jrsoftware.org/isdl.php）后重新双击本脚本。
)

echo.
pause
