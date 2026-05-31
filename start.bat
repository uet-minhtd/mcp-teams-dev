@echo off
echo Teams MCP Server
echo ================
echo.
echo [1] HTTP mode (port 3000)
echo [2] HTTP mode (custom port)
echo [3] HTTP + OAuth 2.1 (port 3000)
echo [4] stdio mode (default)
echo.
set /p MODE="Chon mode (1/2/3/4): "

if "%MODE%"=="1" (
    call npm run build && node dist\index.js
) else if "%MODE%"=="2" (
    set /p PORT="Port: "
    set TEAMS_MCP_TRANSPORT=http
    set TEAMS_MCP_PORT=%PORT%
    call npm run build && node dist\index.js
) else if "%MODE%"=="3" (
    set TEAMS_MCP_TRANSPORT=http
    set TEAMS_MCP_OAUTH=true
    call npm run build && node dist\index.js
) else if "%MODE%"=="4" (
    call npm run build && node dist\index.js
) else (
    echo Invalid choice
    pause
)
