# Toolmen Office Agent

用聊天的方式，讓 AI 直接編輯你電腦上開著的 **Word、PowerPoint、Excel**，也能讀取 PDF（含掃描檔 OCR）。

程式在自己的電腦上執行，AI 模型透過 LiteLLM（或任何相容 OpenAI API 的服務）連線。

## 需要準備

- Windows 10 / 11，以及桌面版 Office（2019 以上或 Microsoft 365）。Mac 請看[最下面](#macos)
- LiteLLM 的網址、API Key 和模型名稱

## 安裝與啟動

1. 下載 **[ToolmenOfficeAgent-win.exe](https://github.com/ching677/toolmen-offic-agent/releases/latest/download/ToolmenOfficeAgent-win.exe)**，雙擊執行，不需要安裝。
   Windows 跳出安全警告時，選 **其他資訊 → 仍要執行**（程式沒有數位簽章）。
2. 啟動後會開啟網頁，右下角系統匣也會出現圖示。
3. 到網頁的 **Settings** 填入 LiteLLM 網址、API Key、模型名稱，按「測試 LiteLLM 連線」，成功後儲存。

**更新**：從系統匣結束程式，下載新的 exe 取代舊的即可。設定和對話存在 `%LOCALAPPDATA%\ToolmenOfficeAgent`，不會遺失。

右鍵點系統匣圖示可以開啟網頁、複製 MCP 設定、切換 HTTPS / HTTP、設定開機自動啟動或結束程式。

## 使用方式

三種方式可以同時使用，**程式都必須保持執行**。

| 方式 | 適合 |
| --- | --- |
| [1. 網頁](#1-網頁) | 最簡單，不需要其他設定 |
| [2. Office 側邊欄](#2-office-側邊欄) | 直接在 Word、PowerPoint、Excel 裡聊天 |
| [3. MCP](#3-mcp) | 從 Claude Code、Cursor 等 AI 工具操作 Office |

### 1. 網頁

1. 打開要編輯的 Office 檔案。
2. 在網頁輸入指令，例如「把這份 Word 的標題改成標楷體 16 級」。
3. 要讓 AI 讀 PDF 或圖片時，把檔案拖進網頁即可上傳。

同時開著多個檔案時，請在指令裡寫出檔名。

### 2. Office 側邊欄

每台電腦只要設定一次：

1. 安裝 [Node.js](https://nodejs.org/)，在 PowerShell 執行以下指令，安裝 HTTPS 憑證：

   ```powershell
   npx office-addin-dev-certs install
   ```

2. 右鍵點系統匣圖示，選 **安裝 Office 側邊欄**。
3. 重新開啟 Word、PowerPoint 或 Excel，到 **插入 → 我的增益集** 選擇 **Toolmen Office Agent**。

之後按 **常用 → Open Agent** 就能開啟側邊欄。

每個檔案有自己的對話，側邊欄只會修改所屬的軟體，其他軟體的檔案只能讀取。

### 3. MCP

右鍵點系統匣圖示 → **複製 MCP JSON 設定**，貼到 AI 工具的 MCP 設定。

Claude Code 可以直接執行（網址請以「複製 MCP 網址」的結果為準）：

```powershell
claude mcp add --scope user --transport http toolmen-offic-agent https://localhost:8765/mcp
```

出現憑證錯誤時，請在系統匣選單切換成 **HTTP 模式**，再重新複製設定。側邊欄需要 HTTPS，切換後會無法使用。

## 常見問題

| 狀況 | 處理方式 |
| --- | --- |
| 無法啟動，顯示 port 被使用 | 程式可能已經在執行，先看系統匣有沒有圖示 |
| 側邊欄空白或打不開 | 確認程式開著且為 HTTPS 模式。憑證約 30 天到期，重新執行 `npx office-addin-dev-certs install` 後重啟程式 |
| 增益集清單找不到側邊欄 | 再選一次 **安裝 Office 側邊欄**，然後關閉所有 Office 視窗再重開 |
| AI 抓不到開著的檔案 | 關閉 Office 裡的對話框、離開儲存格編輯狀態；程式和 Office 不要一個用系統管理員身分、一個不用 |
| 想復原 AI 的修改 | 在 Office 按 `Ctrl+Z`。AI 修改後不會自動存檔 |

服務沒有登入機制，請勿把 `HOST` 改成對外開放的位址。

## macOS

> 尚未在實機測試。

Mac 上的 Office 功能都透過側邊欄執行，需要 Microsoft 365，並先在該軟體中開啟側邊欄。

1. 下載本專案，安裝 [uv](https://docs.astral.sh/uv/) 和 [Node.js](https://nodejs.org/)，執行 `npx office-addin-dev-certs install`。
2. 在專案資料夾執行 `uv run python tray.py`，或用 `bash build_mac.sh` 打包成 App。
3. 登記側邊欄，再重新開啟 Office，從 **插入 → 我的增益集** 選擇：

   ```bash
   for app in Word:word Powerpoint:powerpoint Excel:excel; do
     dir=~/Library/Containers/com.microsoft.${app%%:*}/Data/Documents/wef
     mkdir -p "$dir" && cp "manifests/${app##*:}.xml" "$dir/"
   done
   ```

## 開發

需要 [uv](https://docs.astral.sh/uv/)（`winget install astral-sh.uv`）。

```powershell
uv run python tray.py                                  # 從原始碼執行
uv sync --extra dev
uv run pytest tests/test_unit.py tests/test_scope.py   # 不需要 Office
uv run pytest tests/test_office_com_live.py            # 會開啟真正的 Office
powershell -ExecutionPolicy Bypass -File .\build_exe.ps1   # 在本機打包 exe 到 dist\
```

發布新版：推送版本標籤，GitHub 會自動測試、打包並放到 Releases。

```powershell
git tag v0.2.0
git push origin v0.2.0
```

自訂的 AI 規則放在 `skills/*.md`，也可以在網頁的 Settings 編輯。
