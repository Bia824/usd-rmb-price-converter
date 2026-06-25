@echo off
cd /d "%~dp0"
echo Starting USD / RMB Price Converter...
echo.
echo Open this address in your browser:
echo http://127.0.0.1:5188/
echo.
echo Keep this window open while using the tool.
echo Press Ctrl+C to stop.
echo.
"D:\node.js\node.exe" local-server.cjs 5188
pause
