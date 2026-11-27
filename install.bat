@echo off
setlocal
cd /d "%~dp0"
echo === Installation du serveur MCP SolidWorks dans %CD% ===

py -3.12 -m venv .venv || (echo ECHEC creation venv & pause & exit /b 1)
".venv\Scripts\python.exe" -m pip install --upgrade pip
".venv\Scripts\python.exe" -m pip install "mcp>=2,<3" pywin32 pillow || (echo ECHEC pip install & pause & exit /b 1)

".venv\Scripts\python.exe" build_mcpb.py || (echo ECHEC generation du .mcpb & pause & exit /b 1)

echo.
echo === Termine. Installe solidworks.mcpb dans Claude Desktop (voir README.md). ===
pause
