@echo off
chcp 65001 >nul
title Excel 文件热重载自动同步服务
echo ======================================================================
echo    Excel 文件热重载自动同步服务 (File Watcher Daemon)
echo ======================================================================
echo.
echo 正在监听: 通用原始输入数据与指标配置.xlsx ...
echo 只要在本地 WPS/Excel 中修改按 Ctrl+S，立即自动重新计算并更新图表！
echo.
cd /d "%~dp0"
python watch_sync.py
pause
