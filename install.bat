@echo off
chcp 65001 >nul
setlocal
title CMF Tool 安裝
set "SRC=%~dp0CMFTool"
if not defined CMF_EXT set "CMF_EXT=%APPDATA%\Adobe\CEP\extensions"
set "DEST=%CMF_EXT%\CMFTool"

if not exist "%SRC%\index.html" (
  echo 找不到 CMFTool 資料夾。請先把 zip 整個解壓縮，再執行裡面的 install.bat。
  goto fail
)

echo 正在安裝到 %DEST%
robocopy "%SRC%" "%DEST%" /E /NFL /NDL /NJH /NJS /NP >nul
if errorlevel 8 (
  echo 複製檔案失敗。請關掉 Illustrator 再試一次。
  goto fail
)

rem 這個外掛沒有簽署，要開啟 CEP 的除錯模式 Illustrator 才會載入（只影響目前的使用者）
for %%V in (9 10 11 12 13) do reg add "HKCU\Software\Adobe\CSXS.%%V" /v PlayerDebugMode /t REG_SZ /d 1 /f >nul

if exist "%CMF_EXT%\com.cmf.callout" echo 提醒：舊版外掛 com.cmf.callout 還在，可以從 %CMF_EXT% 刪掉。
if exist "%CMF_EXT%\ExcelSync" echo 提醒：舊版外掛 ExcelSync 還在，可以從 %CMF_EXT% 刪掉。

echo.
echo 安裝完成。重開 Illustrator，從「視窗 - 擴充功能 - CMF Tool」開啟。
echo 以後有新版本時，按面板上的「更新」就好，不用再下載。
echo.
if not defined CMF_QUIET pause
exit /b 0

:fail
echo.
if not defined CMF_QUIET pause
exit /b 1
