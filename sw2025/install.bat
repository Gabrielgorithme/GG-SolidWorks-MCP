@echo off
setlocal
cd /d "%~dp0"
echo === Installation du serveur MCP SolidWorks 2025+ dans %CD% ===

py -3.12 -m venv .venv || (echo ECHEC creation venv & pause & exit /b 1)
".venv\Scripts\python.exe" -m pip install --upgrade pip
".venv\Scripts\python.exe" -m pip install "mcp>=2,<3" pywin32 pillow numpy || (echo ECHEC pip install & pause & exit /b 1)

rem Pre-genere les enveloppes Python de sldworks.tlb / swconst.tlb (liaison anticipee)
".venv\Scripts\python.exe" server.py --prepare || (echo ECHEC generation des enveloppes COM : SolidWorks 2025+ est-il installe ? & pause & exit /b 1)

".venv\Scripts\python.exe" build_mcpb.py || (echo ECHEC generation du .mcpb & pause & exit /b 1)

echo.
echo === Termine. Installe solidworks-2025.mcpb dans Claude Desktop (voir README.md). ===
pause
