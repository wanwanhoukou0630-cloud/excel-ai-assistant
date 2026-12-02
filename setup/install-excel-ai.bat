@echo off
chcp 65001 >nul
echo Excel AIアシスタント をインストールします...
set "DIR=%USERPROFILE%\Documents\ExcelAddins"
if not exist "%DIR%" mkdir "%DIR%"
curl -fsSL -o "%DIR%\manifest.xml" "https://wanwanhoukou0630-cloud.github.io/excel-ai-assistant/manifest.xml"
if errorlevel 1 (
  if exist "%~dp0manifest.xml" (
    copy /Y "%~dp0manifest.xml" "%DIR%\manifest.xml" >nul
  ) else (
    echo [エラー] manifest.xml をダウンロードできませんでした。ネット接続を確認してください。
    pause
    exit /b 1
  )
)
reg add "HKCU\Software\Microsoft\Office\16.0\WEF\Developer" /v ExcelAI /t REG_SZ /d "%DIR%\manifest.xml" /f >nul
if errorlevel 1 (
  echo [エラー] 設定の書き込みに失敗しました。
  pause
  exit /b 1
)
echo.
echo 完了しました。Excelをすべて閉じてから開き直すと、
echo ホームタブの右端に「AIアシスタント」ボタンが出ます。
echo.
pause
