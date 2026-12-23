@echo off
setlocal
cd /d "%~dp0"
rem 模拟支付页需要手机从局域网访问。本机 Windows 防火墙对
rem C:\python314\python.exe 已有 Python 入站规则；优先用它启动，避免
rem Python 3.12 虚拟环境解释器被防火墙拦截。没有该解释器时回退到项目 venv。
if exist "C:\python314\python.exe" (
  "C:\python314\python.exe" adapter.py
) else (
  "..\xiaoli_desktop\.venv\Scripts\python.exe" adapter.py
)
endlocal
