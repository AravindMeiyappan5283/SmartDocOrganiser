@echo off
echo =============================================
echo  SmartDoc Organizer - Build Script
echo =============================================
echo.

where dotnet >nul 2>nul
if %ERRORLEVEL% NEQ 0 (
    echo ERROR: .NET 6 SDK not found.
    echo Please install from: https://dotnet.microsoft.com/download/dotnet/6.0
    echo Or .NET 8 SDK also works.
    pause
    exit /b 1
)

echo Building self-contained EXE for Windows x64...
dotnet publish SmartDocOrganizer.csproj ^
  -c Release ^
  -r win-x64 ^
  --self-contained true ^
  -p:PublishSingleFile=true ^
  -p:IncludeNativeLibrariesForSelfExtract=true ^
  -o publish

echo.
if %ERRORLEVEL% EQU 0 (
    echo SUCCESS! EXE is in the "publish" folder.
    echo File: publish\SmartDocOrganizer.exe
    start "" "publish"
) else (
    echo BUILD FAILED - check errors above.
)
pause
