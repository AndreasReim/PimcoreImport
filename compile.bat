@echo off
cd /d "%~dp0"
rem rmdir /s/q build
rem rmdir /s/q dist
del /f/q Konvertierung.zip 2>nul

pyinstaller --noconfirm Konvertierung.spec
pyinstaller --noconfirm Konvertierung_gui.spec

rem Konvertierung-Bundle neben die GUI (eigenes _internal im Unterordner)
if exist "dist\Konvertierung_gui\Konvertierung" rmdir /s/q "dist\Konvertierung_gui\Konvertierung"
move "dist\Konvertierung" "dist\Konvertierung_gui\Konvertierung"

copy /Y Konvertierungsregeln*.xlsx "dist\Konvertierung_gui\"
copy /Y Lexikon.xlsx "dist\Konvertierung_gui\"
if not exist "dist\Konvertierung_gui\in" mkdir "dist\Konvertierung_gui\in"
if not exist "dist\Konvertierung_gui\in\Kurse" mkdir "dist\Konvertierung_gui\in\Kurse"
if not exist "dist\Konvertierung_gui\in\Touren" mkdir "dist\Konvertierung_gui\in\Touren"
if not exist "dist\Konvertierung_gui\in\Veranstaltungen" mkdir "dist\Konvertierung_gui\in\Veranstaltungen"

"C:\Program Files\7-Zip\7z.exe" a Konvertierung.zip ".\dist\Konvertierung_gui"
