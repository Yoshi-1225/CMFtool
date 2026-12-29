# CMFtool

Illustrator 的 CEP 面板，外掛本體在 `CMFTool/`，功能和檔案結構見 `CMFTool/README.md`。

## 發布

- 改完並測試過後，直接 commit 並推上 `main`，不用再問使用者。
- 推上 `main` 就等於發布：已安裝的面板會跟 `main` 比對，出現「更新」按鈕（`CMFTool/js/update.js`）。
  所以沒做完、沒測過的修改不要推上 `main`。
- 改到 `CMFTool/CSXS/manifest.xml` 時，使用者更新後要重開 Illustrator 才會完全生效。
- 在 GitHub 上刪掉的檔案，更新時不會從使用者的電腦刪除。

## 寫程式時注意

- `jsx/` 是 ExtendScript：連著寫的 `?:` 一定要加括號（原因見 README 的「除錯」）。
- `js/` 要能在 CEP 9 的舊版 Chromium 執行，照現有的 ES5 寫法。

## 安裝檔

- `install.bat` 給新電腦第一次安裝用（複製到 extensions、開啟 CEP 除錯模式），跟 `CMFTool/` 一起打包成 zip。
- 打包：`git -c core.autocrlf=false archive --prefix=CMFTool-install/ -o CMFTool-install.zip HEAD install.bat CMFTool`
