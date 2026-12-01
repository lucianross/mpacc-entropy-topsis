@echo off
chcp 65001 >nul
title 通用熵权-TOPSIS数据调试与多维可视化工作台
echo ======================================================================
echo    通用熵权-TOPSIS数据调试与多维可视化工作台
echo    Universal Interactive Entropy-TOPSIS Workbench
echo ======================================================================
echo.
echo 正在启动 Web 交互式大屏工作台服务...
echo 浏览器即将自动弹出 (若未弹出请手动访问: http://localhost:8501)
echo.
cd /d "%~dp0"
python -m streamlit run app.py --server.headless false
pause
