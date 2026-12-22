Pixel Studio - Excel Pixel Animation V1.0

1. Overview
Pixel Studio converts JPG, PNG, BMP, WEBP, GIF, and common video files into Excel cell pixel art and animation.

2. Requirements
- Windows 10 or Windows 11 (64-bit)
- Microsoft Excel desktop with VBA support
- The release package does not require a separate Python installation

3. Use
1) Extract the complete ZIP package.
2) Open Excel Pixel Animation V1.0.xlsm.
3) Enable macros only after confirming that the package is trusted.
4) Open Settings and choose the resolution, frame rate, color mode, speed, and duration.
5) Click Apply Settings.
6) Click Import Image or Import Video and select a file.
7) Use Play, Pause, Stop, and Loop to control an animation.

4. Recommended settings
- General use: 64 x 36, 10 FPS, RGB, speed 1, OPTIMIZED
- Faster playback: 32 x 18, 10 FPS, OPTIMIZED
- Higher detail: 128 x 72, 5 FPS, OPTIMIZED

5. Limits
- Maximum resolution: 256 x 144
- Maximum requested duration: 30 seconds
- A conversion safety limit may shorten high-resolution videos
- Audio playback is not supported
- Excel for the web and macOS are not supported
- Keep the workbook, bin, assets, and output folders together

6. Development mode
If the EXE files are absent, the workbook attempts to call Python scripts from the scripts folder. Enter a full python.exe path in Config!C20 only when the python command is unavailable.

Version: 1.0
Architecture: Excel VBA, Python, Pillow, OpenCV, PyInstaller
