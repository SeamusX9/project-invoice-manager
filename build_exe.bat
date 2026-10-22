@echo off
chcp 65001 >nul
cd /d "%~dp0"

if not exist ".venv_build\Scripts\python.exe" (
  echo [1/3] Creating build venv...
  python -m venv .venv_build
  ".venv_build\Scripts\python.exe" -m pip install -U pip
  ".venv_build\Scripts\python.exe" -m pip install -r requirements.txt
) else (
  echo [1/3] Using existing .venv_build
)

echo [2/3] Cleaning old build...
if exist build rmdir /s /q build
if exist dist rmdir /s /q dist

echo [3/3] Building onefile exe...
".venv_build\Scripts\python.exe" -m PyInstaller --noconfirm --clean build_exe.spec
if errorlevel 1 (
  echo BUILD FAILED
  exit /b 1
)
echo.
echo OK: dist\电子发票管理助手.exe
dir "dist\电子发票管理助手.exe"
