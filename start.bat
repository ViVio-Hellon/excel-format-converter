@echo off
rem  --- keep this file in CP932 (Shift-JIS) with CRLF line endings ---
chcp 932 >nul 2>&1
rem  作業標準書 書式変換  診断起動(ブラウザ版・コンソールに経過を表示)
rem      start.bat            そのまま起動
rem      start.bat --check    環境の確認だけして終わる
setlocal
pushd "%~dp0" || (echo [エラー] フォルダに移動できません: %~dp0 & pause & exit /b 1)
title 作業標準書 書式変換 - 診断起動 (この窓は閉じないでください)
set "EXE="
if exist "ExcelFormatConverter.exe" set "EXE=ExcelFormatConverter.exe"
if not defined EXE (
    echo [エラー] ExcelFormatConverter.exe が見つかりません。start.bat と同じフォルダに置いてください。
    pause
    exit /b 1
)
"%EXE%" --browser %*
echo.
echo 終了コード %errorlevel%
pause
popd
