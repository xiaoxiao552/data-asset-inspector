@echo off
chcp 65001 >nul
title 企业数据资产目录与质量巡检助手
cd /d "%~dp0"
echo.
echo  正在启动本地服务，稍后将自动打开浏览器 ...
echo  演示账号：admin / Dy2026#demo    教师账号：teacher / Dy2026#demo
echo  停止服务：在本窗口按 Ctrl+C
echo.
python run.py serve
if errorlevel 1 (
  echo.
  echo 未找到 python，请先安装 Python 3.9+ 并勾选 "Add python.exe to PATH"。
  pause
)
