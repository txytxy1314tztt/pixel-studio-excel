# Pixel Studio

Pixel Studio converts images, GIF animations, and videos into Excel cell pixel art and animation.

## Features

- JPG, PNG, BMP, and WEBP image conversion
- GIF and common video conversion
- 32×18 to 256×144 pixel resolutions
- RGB, grayscale, and monochrome modes
- Play, pause, stop, and loop controls
- Excel VBA renderer with row-level differential updates
- Standalone Windows converters built with PyInstaller

## Download

Download the latest Windows package from the repository's **Releases** page. Extract the complete ZIP file before opening the workbook.

## Requirements

- Windows 10 or Windows 11, 64-bit
- Microsoft Excel desktop with VBA support
- The packaged release does not require a separate Python installation

## Development

The project uses Excel VBA, Python, Pillow, OpenCV, and PyInstaller.

Build the macro workbook:

```powershell
powershell -NoProfile -ExecutionPolicy Bypass -File .\build_workbook.ps1
```

Build the converter executables:

```powershell
.\build_exe.bat
```

Build the release ZIP:

```powershell
.\build_release.bat
```

## Safety

Enable macros only after reviewing the source and confirming that the downloaded package is trusted. The release executables are currently unsigned and may trigger a Windows security warning.

## Current limitations

- Windows and desktop Excel only
- No audio playback
- Maximum requested duration: 30 seconds
- High-resolution conversions may be shortened by the frame-data safety limit
