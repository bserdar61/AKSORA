@echo off
title AKSORA Kurulum
if not exist "%~dp0KURULUM\KUR.ps1" (
  echo.
  echo   ZIP dosyasini once cikarin: ZIP'e sag tik - Tumunu ayikla.
  echo   Sonra cikan AKSORA klasorundeki KUR dosyasina cift tiklayin.
  echo.
  pause
  exit /b 1
)
powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0KURULUM\KUR.ps1"
