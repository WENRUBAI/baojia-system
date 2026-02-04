@echo off
cd /d "%~dp0"
echo 正在启动图文店报价系统...
echo.
echo 系统信息：
echo - 服务器地址: http://127.0.0.1:5000
echo - 如果浏览器没有自动打开，请手动访问上述地址
echo - 管理员默认密码: admin
echo.
echo 正在启动 Flask 服务器...
python app.py
pause