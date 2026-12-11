@echo off
title Instalacija: Latinica - Cirilica za Word
echo.
echo  ==============================================================
echo   Word dodatak: Latinica ^<-^> Cirilica  (srpski, ijekavica, BiH)
echo  ==============================================================
echo.

set "SRC=%~dp0Cirilica.dotm"
set "DST=%APPDATA%\Microsoft\Word\STARTUP"

if not exist "%SRC%" (
    echo  GRESKA: u ovom folderu nema fajla Cirilica.dotm.
    echo  Raspakujte cijeli ZIP pa pokrenite Instaliraj.bat iz tog foldera.
    goto kraj
)

:provjera
tasklist /FI "IMAGENAME eq WINWORD.EXE" 2>nul | find /I "WINWORD.EXE" >nul
if not errorlevel 1 (
    echo  Word je otvoren. Snimite dokumente i zatvorite SVE Word prozore,
    echo  pa pritisnite bilo koje dugme za nastavak...
    pause >nul
    goto provjera
)

if not exist "%DST%" mkdir "%DST%"
copy /Y "%SRC%" "%DST%\Cirilica.dotm" >nul
if errorlevel 1 (
    echo  GRESKA: kopiranje nije uspjelo.
    goto kraj
)

rem Skini oznaku "preuzeto sa interneta" da Word ne blokira makroe
powershell -NoProfile -ExecutionPolicy Bypass -Command "Unblock-File -LiteralPath (Join-Path $env:APPDATA 'Microsoft\Word\STARTUP\Cirilica.dotm')" >nul 2>&1

echo  USPJESNO INSTALIRANO!
echo.
echo  Otvorite Word -^> kartica "View" (Prikaz) -^> grupa "Pismo":
echo     [Latinica -^> Cirilica]   precica Ctrl+Alt+Shift+C
echo     [Cirilica -^> Latinica]   precica Ctrl+Alt+Shift+L
echo.
echo  Ako je tekst oznacen - pretvara se samo oznaceno,
echo  inace cijeli dokument. Ponistavanje: Ctrl+Z.

:kraj
echo.
pause
