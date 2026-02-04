﻿﻿﻿@echo off
cd /d "%~dp0"
echo 正在启动网页版报价系统...
echo 请勿关闭此窗口
echo 如果浏览器没有自动打开，请手动访问: http://127.0.0.1:5000
"E:\venv\Scripts\python.exe" app.py
pause