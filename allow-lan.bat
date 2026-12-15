@echo off
chcp 65001 >nul
title 抖店罗盘 - 允许局域网访问

net session >nul 2>&1
if errorlevel 1 (
  echo.
  echo   [!] 需要管理员权限。
  echo       请右键本文件 -^> 以管理员身份运行
  echo.
  pause
  exit /b 1
)

echo.
echo   正在放行 5178 端口（TCP 入站，专用/域网络）...
netsh advfirewall firewall delete rule name="抖店罗盘 5178" >nul 2>&1
netsh advfirewall firewall add rule name="抖店罗盘 5178" dir=in action=allow protocol=TCP localport=5178 profile=private,domain

if errorlevel 1 (
  echo   [x] 添加失败
) else (
  echo   [ok] 已放行 5178
)
echo.
echo   下一步：重启 启动.bat，然后用局域网地址访问
echo   本机局域网地址可看启动窗口里打印的「局域网访问」那一行
echo.
pause
