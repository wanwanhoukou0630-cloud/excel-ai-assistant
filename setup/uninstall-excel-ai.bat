@echo off
chcp 65001 >nul
reg delete "HKCU\Software\Microsoft\Office\16.0\WEF\Developer" /v ExcelAI /f >nul 2>&1
del "%USERPROFILE%\Documents\ExcelAddins\manifest.xml" >nul 2>&1
echo Excel AIアシスタント を削除しました。Excelを開き直してください。
pause
