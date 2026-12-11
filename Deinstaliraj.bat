@echo off
title Deinstalacija: Latinica - Cirilica za Word
echo.
set "F=%APPDATA%\Microsoft\Word\STARTUP\Cirilica.dotm"

:provjera
tasklist /FI "IMAGENAME eq WINWORD.EXE" 2>nul | find /I "WINWORD.EXE" >nul
if not errorlevel 1 (
    echo  Word je otvoren. Zatvorite SVE Word prozore,
    echo  pa pritisnite bilo koje dugme za nastavak...
    pause >nul
    goto provjera
)

if exist "%F%" (
    del /F "%F%"
    echo  Dodatak je uklonjen iz Worda.
) else (
    echo  Dodatak nije bio instaliran.
)
echo.
pause
