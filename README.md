# Toolmen Office Agent

用聊天的方式，讓 AI 直接編輯你電腦上開著的 **Word、PowerPoint、Excel**，也能讀取 PDF（含掃描檔 OCR）。

程式在自己的電腦上執行，可以搭配**自己架設的開源模型**，不需要 Claude 或 ChatGPT 帳號。

## 適合誰用

Claude 和 ChatGPT 已經有官方的 Office 增益集，有帳號和額度時，直接用官方的就好。這個專案是給以下情況使用：

| 你的情況 | 建議用法 |
| --- | --- |
| Claude、ChatGPT 的額度用完了，或沒有訂閱 | **側邊欄**：接上自己伺服器的開源模型，繼續在 Office 裡聊天編輯 |
| 實驗室或公司已經用 LiteLLM、vLLM、Ollama 等架設模型 | **側邊欄**：填入網址和模型名稱即可，文件內容會送到你指定的伺服器 |
| 已經在用 opencode 等開源 agent 框架 | **MCP**：讓自己的 agent 直接操作 Word、PowerPoint、Excel |

模型服務必須相容 OpenAI API，而且模型要支援**工具呼叫（tool calling）**，否則 AI 只能聊天，無法修改檔案。模型支援圖片輸入時，AI 還能看截圖檢查排版。

## 功能

| 項目 | 可以做什麼 | 指令範例 |
| --- | --- | --- |
| **Word** | 寫作與改寫、中英文分開設定字型、樣式、表格、圖片、頁首頁尾、頁面框線、目錄、尋找取代、逐條處理註解與修訂、註腳、書籤、圖表編號與交互參照、分頁與分節（例如只有一頁橫式）、數學公式、填表單欄位、比較兩個版本、依名單一次做出多份文件、檢查編號和格式 | 「照每一條註解修改，改完回覆說明」 |
| **PowerPoint** | 照範本的版面和配色新增投影片、同時製作多張、流程圖與組織圖、圖示、圖形、表格、圖片、圖表、母片、備忘稿、從別份簡報帶入投影片、切換效果與動畫，檢查文字超出或重疊 | 「把這份 Word 的重點做成 5 頁投影片」 |
| **Excel** | 讀寫資料與公式、排序、篩選、移除重複、追蹤公式來源、找出錯誤原因、圖表、樞紐分析表、條件式格式、色階與資料橫條、儲存格小圖表、列印設定、下拉選單、匯入 CSV | 「總計為什麼是 #REF!？找出原因並修正」 |
| **存檔與連結** | 存檔、另存一份、匯出 PDF，加入或修改超連結；不會自動存檔，也不會蓋掉別的檔案 | 「另存成履歷_v2，再匯出 PDF」 |
| **PDF** | 讀取文字，掃描檔或亂碼自動改用 OCR | 「讀這份 PDF，整理成摘要寫進 Word」 |
| **其他** | 網路搜尋、讀取網頁、連接 Notion 等服務、語音輸入、自訂 AI 規則（Skills）、截圖檢查排版 | 「查一下最新資料，補進第三段」 |

### 側邊欄怎麼用

- **修改前詢問**：輸入框下方可以切換「修改前詢問」或「自動修改」。刪除投影片或工作表、大量覆蓋儲存格、處理修訂等危險操作，兩種模式都會先問你。
- **跳到位置**：AI 提到「第 13 段」、「B5」時，點一下就會跳過去。
- **修訂清單**（Word）：列出所有追蹤修訂，可以逐一或全部接受、拒絕。
- **改寫選取的文字**（Word、PowerPoint）：在檔案裡選一段文字，輸入框上方會出現「潤稿、翻譯、縮短、改正式」，按一下就會改寫，並保留原本的格式。
- **範本**（Word、PowerPoint）：在 📁 加入學校或公司的範本後，可以套用到目前的檔案，或用它開新檔。寫「照公司範本做一份報告」也可以。
- **指定範圍**：輸入 `@` 選擇工作表、投影片、標題或上傳的檔案，AI 只處理那個部分。
- **附加圖片**：直接在輸入框貼上截圖，或按 📎 選圖片，AI 會看圖回答（模型要支援圖片輸入）。
- **技能**：輸入 `/` 選擇技能。內建 11 個，例如全文校對、一致性檢查、合約審閱、檢查活頁簿、情境分析、簡報檢查；AI 遇到適合的工作也會自動使用。對 AI 說「把這個做法存成技能」就能新增自己的。
- **記憶**：對 AI 說「記住我的報告都用標楷體」，之後所有對話都會參考。可以在 Settings 查看、刪除或關閉。
- **依名單製作文件**（Word）：在文件裡寫 `{{姓名}}` 這類欄位，說「用名單.xlsx 每個人做一份 PDF」，就會存到新的資料夾，不會蓋掉舊檔案。
- **修改紀錄表**（Excel）：在 Settings 開啟後，AI 每次修改都會記在「AI 修改紀錄」工作表。預設關閉。
- **匯出對話**：在左上角的對話選單，把整段對話存成 Markdown 檔。
- **固定指示**：在 Settings 分別寫給 Word、PowerPoint、Excel 的規則，每次對話都會照做。
- **自動開啟**：在 Settings 勾選後，打開這個檔案時會自動開啟側邊欄。
- **跨程式編輯**：預設關閉，側邊欄只會修改所屬的檔案。在 Settings 開啟後，可以在 Word 對話裡修改 Excel、PowerPoint 的檔案，第一次改到別的檔案時會先問你。
- **語音輸入**：填入語音模型（相容 OpenAI `/audio/transcriptions`）後按 🎤；沒有模型時，可以按 `Win+H` 用 Windows 內建的語音輸入。

### 對話記憶

- 對話會自動儲存。在側邊欄重新開啟**同一個檔案**，會接續上次的對話，AI 也看得到之前的內容。
- 每個檔案的對話各自獨立，不會互相參考。想讓所有對話都知道的事，請存成**記憶**，或寫在 Settings 的 **Skills**。
- 檔案改名或搬到別的資料夾後再開啟，會視為新檔案；還沒存檔的文件每次都是新對話。
- 左上角選單的 **其他檔案的對話** 可以查看所有舊對話。檔案改名或搬家後，在這裡按 **搬到目前檔案繼續聊**，就能接回原本的對話（限同一種軟體）。
- 對話太長時，會自動把較早的內容整理成摘要給 AI，畫面上仍看得到完整對話。請到 **Settings → 模型上下文長度** 填入模型實際的大小（預設 32000）。

### 中斷與復原

- **繼續**：回覆因為斷線、出錯、按停止或步驟太多而沒做完時，已完成的步驟會保留，按 **▶ 繼續** 就會接著做。
- **復原這次修改**：AI 每次修改檔案前會先備份（包含你還沒存檔的內容）。按回覆下方的 **↩ 復原這次修改**，檔案會回到修改前並存檔，之後的修改也會一起取消；按錯時可以 **取消復原**。
  - 檔案會關閉再重新打開，需要再按一次 **Open Agent**。
  - 還沒存檔、放在雲端或唯讀的檔案，會改用新視窗打開修改前的版本，原檔不變。
  - 每個對話保留最近 10 份備份，清空或刪除對話時會一併刪除。只有 Windows 側邊欄有這個功能，透過 MCP 的修改不會備份。

### 會連到哪些外部服務

- **你設定的模型服務**：對話、文件內容和記憶。
- **GitHub**：每天檢查一次有沒有新版，可以在系統匣選單關閉。
- **Iconify**：只有 AI 在投影片加入圖示時，會送出英文關鍵字。圖示預設來自微軟的 Fluent 圖示集（MIT 授權），指定其他圖示集時請自行確認授權。
- **網路搜尋、連接器**：只有 AI 用到時才會連線。

## 需要準備

- Windows 10 / 11，以及桌面版 Office（2019 以上或 Microsoft 365）。Mac 請看[最下面](#macos)
- 用側邊欄：模型服務的網址、API Key 和模型名稱（以下以 LiteLLM 為例）
- 用 MCP：任何支援 HTTP MCP 的 agent，例如 opencode

## 安裝與啟動

1. 下載 **[ToolmenOfficeAgent-win.exe](https://github.com/ching677/toolmen-offic-agent/releases/latest/download/ToolmenOfficeAgent-win.exe)**，雙擊執行，不需要安裝。
   Windows 跳出安全警告時，選 **其他資訊 → 仍要執行**（程式沒有數位簽章）。
2. 程式會在背景執行，右下角系統匣會出現圖示。
3. 依照需要設定 [Office 側邊欄](#1-office-側邊欄)或 [MCP](#2-mcp)。

**更新**：有新版時，系統匣會跳出通知（每天檢查一次 GitHub，可以在選單關閉）。從系統匣結束程式，下載新的 exe 取代舊的即可。設定和對話存在 `%LOCALAPPDATA%\ToolmenOfficeAgent`，不會遺失。

右鍵點系統匣圖示可以安裝側邊欄、複製 MCP 設定、設定 OCR 模型、檢查新版、設定開機自動啟動或結束程式。

## 使用方式

兩種方式可以同時使用，**程式都必須保持執行**。

| 方式 | 適合 |
| --- | --- |
| [1. Office 側邊欄](#1-office-側邊欄) | 直接在 Word、PowerPoint、Excel 裡聊天，使用自己伺服器的模型 |
| [2. MCP](#2-mcp) | 從 opencode 等 agent 操作 Office，使用該 agent 的模型 |

### 1. Office 側邊欄

每台電腦只要設定一次：

1. 安裝 [Node.js](https://nodejs.org/)，在 PowerShell 執行以下指令，安裝 HTTPS 憑證：

   ```powershell
   npx office-addin-dev-certs install
   ```

2. 右鍵點系統匣圖示，選 **安裝 Office 側邊欄**。
3. 重新開啟 Word、PowerPoint 或 Excel，到 **插入 → 我的增益集** 選擇 **Toolmen Office Agent**。
4. 按 **常用 → Open Agent** 開啟側邊欄，在 **Settings（⚙）** 填入 LiteLLM 網址、API Key、模型名稱，按「測試 LiteLLM 連線」，成功後儲存。三個軟體共用設定，只要填一次。

要讓 AI 讀 PDF 或圖片時，把檔案拖進側邊欄，或按 📎 上傳。

#### 連接 Notion、Google Drive 等服務

在 **Settings → 連接器** 貼上服務的 MCP 網址或設定 JSON，需要登入時會打開瀏覽器。AI 每次使用前都會先問你。

- **Notion**：貼上 `https://mcp.notion.com/mcp`。
- **Google Drive**：要先在 Google Cloud [建立 OAuth 用戶端](https://developers.google.com/workspace/drive/api/guides/configure-mcp-server?hl=zh-tw)，再貼上：

  ```json
  {"mcpServers": {"Google Drive": {"url": "https://drivemcp.googleapis.com/mcp/v1", "oauth": {"clientId": "你的 ID", "clientSecret": "你的密鑰"}}}}
  ```

### 2. MCP

以下指令擇一執行，網址請以系統匣選單「複製 MCP 網址」的結果為準。側邊欄和 MCP 可以同時使用，不需要切換模式。

**opencode**（v2）：

```powershell
opencode mcp add toolmen-offic-agent --url http://127.0.0.1:8766/mcp --global
```

**Claude Code**：

```powershell
claude mcp add --scope user --transport http toolmen-offic-agent http://127.0.0.1:8766/mcp
```

**其他工具**：右鍵點系統匣圖示 → **複製 MCP JSON 設定**，貼到該工具的 MCP 設定。

加入後重新開啟 agent，就能直接說「把我開著的 Word 標題改成標楷體」。

以前設定的 `https://localhost:8765/mcp` 仍然可以用；出現憑證錯誤時，改用上面的網址。

**做整份簡報**：agent 會用 `ppt_create_deck`，把整份內容寫成一個 JSON 檔，一次產生可編輯的 .pptx，不需要開 PowerPoint，也可以好幾個 agent 同時做。要修改時改 JSON 再跑一次。產生後會自動檢查版面，並附上全部投影片的縮圖。

- 可以直接說「在這個專案資料夾做一份 12 頁的簡報」，檔案會存在你指定的位置。
- 可以用 PowerPoint 的全部圖形、自由曲線、SVG、圖示、連接線、16 種圖表、漸層與特效，也能自訂版型重複使用。
- 如果你在 PowerPoint 改過那份檔案，重跑時不會直接蓋掉，要你同意才會取代。
- 請 agent 不要自己寫腳本開關 PowerPoint：腳本的 `Quit()` 會把其他人正在用的簡報一起關掉。

**agent 有裝 pptx 技能時**：它可能會改用技能裡的 pptxgenjs 寫腳本，不用這個工具。把下面這段貼到 agent 的規則檔，就會優先使用 `ppt_create_deck`。規則檔的位置：opencode 是 `~/.config/opencode/AGENTS.md`，Claude Code 是 `~/.claude/CLAUDE.md`。

```markdown
## 製作 PowerPoint 簡報

- 要做一份新的簡報（.pptx）時，優先使用 toolmen-offic-agent 的 `ppt_create_deck`。即使有 pptx 技能，也不要改用 pptxgenjs、python-pptx 或自己寫的腳本。
- 投影片較多時，把內容寫成一個 .json 檔，用 `spec_path` 傳入；要修改就改 .json 再呼叫一次。
- 修改現有的簡報，或要從公司範本開始做，用其他 `ppt_` 開頭的工具。
- 只有在找不到這個工具、工具做不到，或使用者指定別的做法時，才用其他方式，並告訴使用者原因。
- 不要用腳本開關 PowerPoint，`Quit()` 會關掉使用者正在用的簡報。
```

**可以用哪些檔案**：透過 MCP 可以讀寫這台電腦上的資料夾，Windows、Program Files、AppData 和網路位置除外；含巨集的檔案不能開。側邊欄的範圍比較小，只有目前檔案的資料夾、文件、桌面、下載和下面兩個資料夾。

**讀掃描檔（OCR）**：MCP 不需要設定聊天模型，但 OCR 要有自己的模型。右鍵點系統匣圖示 → **OCR 設定…**，填入伺服器網址、API Key 和模型名稱，按「測試」成功後儲存。已經在側邊欄設定過就不用再填。

### 檔案放在哪裡

系統匣選單可以開啟這兩個資料夾：

- **uploads**：你上傳給 AI 讀的檔案。
- **workspace**：AI 產生的檔案，例如 PDF 轉出的文字和圖片、匯出的 CSV。

## 常見問題

| 狀況 | 處理方式 |
| --- | --- |
| 無法啟動，顯示 port 被使用 | 程式可能已經在執行，先看系統匣有沒有圖示 |
| 側邊欄空白或打不開 | 確認程式開著，並在系統匣選單再選一次 **安裝 Office 側邊欄**。憑證約 30 天到期，重新執行 `npx office-addin-dev-certs install` 後重啟程式 |
| 勾選「自動開啟側邊欄」沒有作用 | 從 v0.6.0 之前的版本更新時，要再選一次 **安裝 Office 側邊欄**；勾選後檔案要存檔 |
| 增益集清單找不到側邊欄 | 再選一次 **安裝 Office 側邊欄**，然後關閉所有 Office 視窗再重開 |
| AI 抓不到開著的檔案 | 關閉 Office 裡的對話框、離開儲存格編輯狀態；程式和 Office 不要一個用系統管理員身分、一個不用 |
| AI 說 raw COM execution 沒有開啟 | 到 **Settings → Web Search 與進階安全** 勾選 `office_exec_com`，下一則訊息就會生效。開啟後 AI 可以在電腦上執行任意程式碼，請只在信任模型時使用，用完關閉 |
| 想復原 AI 的修改 | 按回覆下方的 **↩ 復原這次修改**。Word、PowerPoint 也可以按 `Ctrl+Z`，**Excel 不行**。AI 修改後不會自動存檔 |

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
uv run pytest --ignore-glob "tests/test_office_com_*"   # 不需要 Office
uv run pytest tests -k office_com                      # 會開啟真正的 Office
powershell -ExecutionPolicy Bypass -File .\build_exe.ps1   # 在本機打包 exe 到 dist\
```
