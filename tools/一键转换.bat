@echo off
chcp 65001 >nul 2>&1
setlocal

echo ============================================
echo   参数单 PDF - Markdown 转换
echo ============================================
echo.

if "%~1"=="" (
    echo 用法：把 PDF 文件或文件夹 直接拖到本 bat 图标上
    echo.
    echo 或者命令行：
    echo   convert.bat "D:\参数单\某个文件.pdf"
    echo   convert.bat "D:\参数单\整个文件夹"
    echo.
    pause
    exit /b
)

rem ---------- 找 Python ----------
set PY=
for %%C in (python py python3) do (
  if not defined PY (
    %%C -c "import sys" >nul 2>&1
    if not errorlevel 1 set PY=%%C
  )
)

if not defined PY (
    echo [错误] 没找到 Python。
    echo.
    echo   如果是刚装完，多半是没勾 "Add Python to PATH"。
    echo   重新跑安装包 -^> Modify -^> 勾上 Add Python to PATH。
    echo   或者到 设置 -^> 应用 -^> 应用执行别名 里关掉 python.exe 的开关。
    echo.
    pause
    exit /b
)

rem ---------- 检查 PyMuPDF ----------
%PY% -c "import fitz" >nul 2>&1
if not errorlevel 1 goto convert

echo [提示] 缺少 PyMuPDF，正在自动安装...
echo.
%PY% "%~dp0install_deps.py"
if errorlevel 1 (
    echo.
    echo 安装没成功。可以看同目录的「手动安装说明.txt」
    pause
    exit /b
)
echo.

:convert
echo 开始转换：%~1
echo.
%PY% "%~dp0pdf2md.py" "%~1" --jobs 4

echo.
echo 转换结束。按任意键关闭。
pause
