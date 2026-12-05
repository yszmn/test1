@echo off
chcp 65001 >nul
cd /d "%~dp0"
title 机要文件管理工具(试用版)

rem ---- 1. 找 Python ----
set PY=
where py >nul 2>nul && set PY=py -3
if not defined PY ( where python >nul 2>nul && set PY=python )
if not defined PY goto nopy
%PY% -c "import sys;sys.exit(0 if sys.version_info>=(3,9) else 1)" 2>nul
if errorlevel 1 goto nopy

rem ---- 2. 虚拟环境与依赖(以 .venv\ok 标记安装成功) ----
if not exist ".venv\Scripts\python.exe" (
  echo 正在创建运行环境...
  %PY% -m venv .venv
  if errorlevel 1 goto fail
)
if not exist ".venv\ok" (
  echo 正在安装依赖,首次需要联网,请稍候...
  ".venv\Scripts\python.exe" -m pip install -r requirements.txt -i https://pypi.tuna.tsinghua.edu.cn/simple
  if errorlevel 1 (
    echo 清华镜像失败,改用官方源重试...
    ".venv\Scripts\python.exe" -m pip install -r requirements.txt
    if errorlevel 1 goto fail
  )
  echo ok> ".venv\ok"
)

rem ---- 3. 启动服务,2 秒后再打开浏览器 ----
echo 服务启动中,浏览器将自动打开 http://127.0.0.1:8765 (关闭本窗口即停止服务)
start "" /b cmd /c "timeout /t 2 >nul & start http://127.0.0.1:8765"
".venv\Scripts\python.exe" server.py
echo.
echo 服务已退出,请查看上方的错误信息。
pause
exit /b

:nopy
echo 未找到 Python 3.9 及以上版本。请先安装: https://www.python.org/downloads/
echo 安装时务必勾选 "Add python.exe to PATH"。
pause
exit /b 1

:fail
echo.
echo 安装失败,请把上面的错误信息截图发给我。
echo 如需重装环境,请删除本目录下的 .venv 文件夹后重试。
pause
exit /b 1
