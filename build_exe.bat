@echo off
setlocal
chcp 65001 >nul
cd /d "%~dp0"

echo ========================================
echo   Pixel Studio V1.0 EXE Builder
echo ========================================

where uv >nul 2>nul
if errorlevel 1 goto NO_UV

echo [1/4] Checking the managed Python environment...
uv run --with "Pillow>=10,<13" --with "opencv-python-headless>=4.8,<5" --with "pyinstaller>=6,<7" python -c "import PIL,cv2,PyInstaller; print('Dependencies OK')"
if errorlevel 1 goto ERROR

echo [2/4] Building ImageConverter.exe...
uv run --with "Pillow>=10,<13" --with "opencv-python-headless>=4.8,<5" --with "pyinstaller>=6,<7" python -m PyInstaller --noconfirm --clean --onefile --console --name ImageConverter --paths scripts --distpath bin --workpath build\image --specpath build scripts\image_converter.py
if errorlevel 1 goto ERROR

echo [3/4] Building VideoConverter.exe...
uv run --with "Pillow>=10,<13" --with "opencv-python-headless>=4.8,<5" --with "pyinstaller>=6,<7" python -m PyInstaller --noconfirm --clean --onefile --console --name VideoConverter --paths scripts --distpath bin --workpath build\video --specpath build scripts\video_converter.py
if errorlevel 1 goto ERROR

echo [4/4] Verifying output...
if not exist "bin\ImageConverter.exe" goto ERROR
if not exist "bin\VideoConverter.exe" goto ERROR
echo BUILD SUCCESSFUL
exit /b 0

:NO_UV
echo uv was not found. Install Python 3.11+ and PyInstaller, or install uv.
exit /b 2

:ERROR
echo BUILD FAILED
exit /b 1
