@echo off
setlocal EnableExtensions
chcp 65001 >nul
set "PYTHONUTF8=1"

set "SCRIPT_DIR=%~dp0"
set "CONVERTER=%SCRIPT_DIR%xteink_docx_converter.py"
set "OUTPUT_DIR=%SCRIPT_DIR%Converted"
set "BUNDLED_PY=C:\Users\phamt\.cache\codex-runtimes\codex-primary-runtime\dependencies\python\python.exe"

if not exist "%CONVERTER%" (
    echo Error: converter script not found: "%CONVERTER%"
    exit /b 1
)

if exist "%BUNDLED_PY%" (
    set "PYTHON_EXE=%BUNDLED_PY%"
) else (
    set "PYTHON_EXE=python"
)

if not exist "%OUTPUT_DIR%" (
    mkdir "%OUTPUT_DIR%"
    if errorlevel 1 (
        echo Error: could not create output folder: "%OUTPUT_DIR%"
        exit /b 1
    )
)

set "FOUND_DOCX=0"

for %%F in ("%SCRIPT_DIR%*.docx") do (
    if exist "%%~fF" (
        set "FOUND_DOCX=1"
        echo Converting "%%~nxF" to EPUB...
        "%PYTHON_EXE%" "%CONVERTER%" "%%~fF" --export-epub -o "%OUTPUT_DIR%\%%~nF.epub"
        if errorlevel 1 (
            echo Error: conversion failed for "%%~nxF"
            exit /b 1
        )
    )
)

if "%FOUND_DOCX%"=="0" (
    echo No .docx files found in "%SCRIPT_DIR%"
    exit /b 1
)

echo Done. EPUB files were written to "%OUTPUT_DIR%"
exit /b 0
