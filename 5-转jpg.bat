@echo off
chcp 65001 >nul
cd /d "%~dp0"
echo ========================================
echo   webp 转 jpg
echo ========================================
echo.
set "TARGET=%~1"
if "%TARGET%"=="" (
    echo 把要转换的文件夹拖到这个 bat 上，
    echo 或者直接回车转换当前目录：%CD%
    echo.
    set /p TARGET=文件夹路径（直接回车=当前目录）:
)
if "%TARGET%"=="" set "TARGET=."
echo.
py webp2jpg.py "%TARGET%"
echo.
pause
