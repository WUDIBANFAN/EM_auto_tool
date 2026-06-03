@echo off
title 启动Edge调试模式
taskkill /f /im msedge.exe >nul 2>nul
"C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe" --remote-debugging-port=9222