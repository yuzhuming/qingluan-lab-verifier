@echo off
cd /d "%~dp0"
title 药学实验分析助手

if not exist "app.py" goto NOFILES
if not exist "requirements.txt" goto NOFILES

if not exist ".venv\Scripts\python.exe" goto MAKE
".venv\Scripts\python.exe" -m pip --version >nul 2>&1
if errorlevel 1 goto MAKE
goto RUN

:MAKE
if exist ".venv" (
    echo 清理损坏的旧环境...
    rmdir /s /q ".venv"
)
echo [1/3] 正在定位 Python...
set "PYCMD=python"
python -c "import sys" >nul 2>&1
if not errorlevel 1 goto MKVENV
set "PYCMD=py"
py -3.13 -c "import sys" >nul 2>&1
if not errorlevel 1 goto MKVENV
"%LOCALAPPDATA%\Programs\Python\Python313\python.exe" -c "import sys" >nul 2>&1
if errorlevel 1 goto NOPYTHON
set "PYCMD=%LOCALAPPDATA%\Programs\Python\Python313\python.exe"

:MKVENV
echo [1/3] 创建运行环境...
%PYCMD% -m venv .venv
if errorlevel 1 goto VENVFAIL
echo [2/3] 安装依赖，约需 2-5 分钟，请勿关闭本窗口...
".venv\Scripts\python.exe" -m pip install --upgrade pip -q
".venv\Scripts\python.exe" -m pip install -r requirements.txt
if not errorlevel 1 goto RUN
echo 默认源失败，改用清华镜像重试...
".venv\Scripts\python.exe" -m pip install -r requirements.txt -i https://pypi.tuna.tsinghua.edu.cn/simple
if errorlevel 1 goto PIPFAIL

:RUN
echo [3/3] 启动中... 浏览器会自动打开 http://127.0.0.1:8501
".venv\Scripts\python.exe" -m streamlit run app.py --server.address 127.0.0.1 --server.port 8501 --browser.gatherUsageStats false
echo.
echo 程序已退出，可以关闭本窗口。
pause
exit /b 0

:NOFILES
echo.
echo [错误] 没有找到 app.py 或 requirements.txt。
echo 请把本文件与 app.py、requirements.txt 放在同一个文件夹里。
pause
exit /b 1

:NOPYTHON
echo.
echo [错误] 找不到可用的 Python。
echo 请安装 Python 3.13 并勾选 Add python.exe to PATH，装完重启电脑再试。
pause
exit /b 1

:VENVFAIL
echo.
echo [错误] 创建运行环境失败，请截图本窗口。
pause
exit /b 1

:PIPFAIL
echo.
echo [错误] 依赖安装失败，请截图本窗口。
echo 如果刚装的是 Python 3.15，请改装 3.13。
pause
exit /b 1
