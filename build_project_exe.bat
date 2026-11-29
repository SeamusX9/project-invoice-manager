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
  ".venv_build\Scripts\python.exe" -m pip install -r requirements.txt
)

echo [2/3] Cleaning project build artifacts...
if exist build\项目进销项发票管理 rmdir /s /q "build\项目进销项发票管理"
if exist "dist\项目进销项发票管理.exe" del /f /q "dist\项目进销项发票管理.exe"

echo [3/3] Building onefile exe with sea.ico...
".venv_build\Scripts\python.exe" -m PyInstaller --noconfirm --clean build_project_exe.spec
if errorlevel 1 (
  echo BUILD FAILED
  exit /b 1
)
echo.
echo OK: dist\项目进销项发票管理.exe
dir "dist\项目进销项发票管理.exe"
