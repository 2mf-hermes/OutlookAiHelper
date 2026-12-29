# Outlook AI 助手（OutlookAiHelper）

在 Windows 上瀏覽本機 Outlook 郵件、整理同主題的往來信件，並將需要追蹤的郵件加入待辦。程式使用 WPF 和 .NET Framework 4.x，提供單一執行檔與內建更新功能。

- 只讀取郵件：不移動、不刪除、不標記、不寄送。
- 掃描預設排除「刪除的郵件」（含子資料夾）。
- AI 預設關閉。分析前請核對服務端點與信件清單。整理對話串時，最多可一次送出 20 封信。
- 設定、API key 和待辦存放在本機 `%LOCALAPPDATA%\OutlookAiHelper`，請勿公開設定檔。

## 主要功能

| 頁面 | 內容 |
| --- | --- |
| 郵件清單 | 按主題彙整郵件，查看內文預覽或在 Outlook 開啟原信 |
| 待辦 | 從郵件加入待辦、完成或刪除，資料存在本機 JSON |
| 搜尋 | 輸入主旨、內文預覽、寄件者或收件者等關鍵字後按「查詢」。清空後再按「查詢」顯示全部 |
| 設定 | 掃描天數、外觀（跟隨系統／淺色／深色）、語言、AI 供應商與模型、軟體更新 |

## 隱私邊界

1. 掃描不會移動、刪除或標記郵件。確認使用回覆草稿後，程式會開啟 Outlook 編輯器，由你核對收件者與內容後自行寄出。
2. 掃描與搜尋不會呼叫 AI。按下分析並確認後，程式會向指定端點傳送主旨、正文與補充要求，不含附件。正文可能包含先前的引文，過長時會截斷。
3. 更新功能只對 GitHub 發出 GET，不捎帶任何本機資料。
4. `.gitignore` 排除 `dist/`、`obj/`、log、`settings.json` / `todos.json` / `overrides.json`、金鑰與憑證。

## 建置

```powershell
powershell -NoProfile -ExecutionPolicy Bypass -File build.ps1
```

需求：Windows 10/11、.NET Framework 4.x（用系統內建的 `csc.exe`）、桌面版 Outlook。

輸出：

- `dist\OutlookAiHelper.exe`：應用程式

## 版本與發布

版本寫在 `VERSION`（例如 `1.0.0`）：

1. `build.ps1` 把版本蓋進組件的 `AssemblyInformationalVersion`，App 以 `AppInfo` 回報。
2. App 內「設定 → 軟體更新 → 檢查更新」會比對 GitHub Release 的最新標籤。
3. `release.ps1` 負責發布：建置 → 建立 `v<版本>` 標籤 → `gh release create` 並附上 `OutlookAiHelper.exe`。

產品名稱固定為 `OutlookAiHelper.exe`，這是更新機制的白名單條件之一。

## 更新機制的設計

- 只用 HTTPS，且只信任 GitHub 網域（`github.com`、`api.github.com`、`objects.githubusercontent.com`）；重新導向後的最終網址要再通過同一檢查。
- 只接受檔名 `OutlookAiHelper.exe`、大小上限 200 MiB，並比對 Release 公告的大小與 Windows 執行檔（MZ）檔頭。
- 只有按下確認框的「下載並更新」才會下載；下載到 `%TEMP%`，由批次腳本在程式結束後替換執行檔並重新啟動。
- 程式所在資料夾不可寫時不嘗試安裝，改為導向 Release 頁面。
- 「啟動時自動檢查更新」預設關閉；檢查失敗只寫入 log，不彈錯。

## 檔案結構

```text
build.ps1                    建置應用程式並寫入版本資訊
release.ps1                  發布：標籤 + GitHub Release 產物
VERSION                      版本單一來源
assets/app-icon.png          圖示來源
tools/make_icon.py           產生 src/OutlookAiHelper/app.ico
src/OutlookAiHelper/
  Program.cs                 進入點
  Core/                      Models / Security / Abstractions
  Application/               使用案例（掃描、排序、隱私、待辦）
  Adapters/                  Outlook COM、Storage(JSON)、Ai(HTTP)、Update(GitHub)、Logging
  UI/                        MainWindow、UiKit、Theme、UpdateSheet
  Localization/Strings.cs    繁中／簡中／英文
```

## 授權

MIT License，詳見 [LICENSE](LICENSE)。