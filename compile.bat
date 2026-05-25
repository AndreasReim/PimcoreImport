@echo off
rem rmdir /s/q build
rmdir /s/q dist
del /f/q Konvertierung.zip
pyinstaller Konvertierung.py
copy Konvertierungsregeln*.xlsx dist\Konvertierung
copy Verzeichnis.xlsx dist\Konvertierung
"C:\Program Files\7-Zip\7z.exe" a Konvertierung.zip .\dist\Konvertierung
