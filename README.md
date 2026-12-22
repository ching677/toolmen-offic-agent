# toolmen-offic-agent

Windows 本機 Office AI Agent，直接透過 **Windows Office COM (`pywin32`)** 操作正在開啟的 **Word / PowerPoint / Excel**（相容 Office 2010–2024 買斷版與 Microsoft 365 桌面版），搭配 **PyMuPDF + Chandra OCR（走 LiteLLM）** 與零建置單檔 Web 聊天介面。

## 一鍵啟動（ToolmenOfficeAgent.exe，免裝 Python）

雙擊 `dist\ToolmenOfficeAgent\ToolmenOfficeAgent.exe`，程式會常駐在右下角系統匣並開啟網頁。已經在執行時再次雙擊，只會開啟網頁，不會重複啟動。

右鍵點系統匣圖示可以：開啟網頁、複製 MCP 網址或 JSON 設定、切換 HTTPS / HTTP、開啟 `uploads` / `workspace`、查看記錄檔、設定開機自動啟動、結束程式。

**打包**（改過程式碼後要重跑）：

```powershell
powershell -ExecutionPolicy Bypass -File .\build_exe.ps1                  # 打包
powershell -ExecutionPolicy Bypass -File .\build_exe.ps1 -CreateShortcut  # 打包並建立桌面捷徑
```

| 產出 | 用途 |
| --- | --- |
| `dist\ToolmenOfficeAgent\` | 自己使用。設定、`uploads`、`workspace`、`skills` 都存在這裡，重新打包不會清掉 |
| `dist\ToolmenOfficeAgent-win.zip` | 發給同事。解壓縮後雙擊 exe 即可 |

- **給同事請用 zip，不要直接壓縮 `dist\ToolmenOfficeAgent\`**：用過之後，裡面的 `data\config.json` 會有你的 API Key。
- 請解壓縮到一般資料夾（例如桌面或文件），不要放 `C:\Program Files`，否則無法寫入設定。
- 只用網頁版和 MCP 不需要憑證；要用 Office 側邊欄的電腦，須各自安裝一次 HTTPS 憑證（見方式三）。

**macOS**：Windows 的 exe 不能在 Mac 執行，PyInstaller 也不能跨平台打包。請在 Mac 上執行 `bash build_mac.sh` 產生 `dist/ToolmenOfficeAgent.app`，或直接執行 `uv run python tray.py`。App 的設定與檔案存放在 `~/Library/Application Support/ToolmenOfficeAgent/`。

## 快速啟動（從原始碼執行）

1. 安裝依賴（需 Python 3.11+ 與 `uv`）：
   ```powershell
   uv sync --extra dev
   ```
2. 複製 `.env.example` 為 `.env`，填入你的 LiteLLM URL、API Key、主模型與 Chandra OCR 模型名稱（也可啟動後在網頁 **Settings** 頁面填寫並儲存到 `data/config.json`）：
   ```powershell
   Copy-Item .env.example .env
   ```
3. 啟動服務（自動偵測 `~/.office-addin-dev-certs` 決定使用 `https://localhost:8765` 或 `http://127.0.0.1:8765`）：
   ```powershell
   uv run python run.py
   ```
   加 `--no-browser` 可不自動開啟瀏覽器；加 `--http` 或 `--https` 可強制指定協定。

## 三種使用方式

| 使用方式 | 入口 / 位址 | 啟動指令 | Windows 支援 | macOS 支援 |
| --- | --- | --- | --- | --- |
| **1. 獨立網頁版（Web UI）** | `http://127.0.0.1:8765/` 或 `https://localhost:8765/` | `uv run python run.py` | 完整（原生 COM） | 僅檔案/OCR/網頁工具（操作 Office 需搭方式 3 側邊欄） |
| **2. MCP Server（Streamable HTTP）** | `http://127.0.0.1:8765/mcp` 或 `https://localhost:8765/mcp` | `uv run python run.py --http`（或 `--https`） | 完整（與 Web UI 共用 `ComWorker`） | 透過已開啟的側邊欄（Office.js）轉發 |
| **3. 嵌入 Office 側邊欄（Add-in）** | Word / PowerPoint / Excel 內 **Open Agent** 按鈕 | `uv run python run.py --https` | 完整（底層仍走原生 COM，支援 Office 2019） | 支援（自動切換 Office.js 雙驅動） |

---

### 方式一：獨立網頁版（Web UI）

適合把瀏覽器視窗並排在 Word / PowerPoint / Excel 旁邊直接對話操作。

1. 啟動服務並自動開啟瀏覽器：
   ```powershell
   uv run python run.py
   ```
   - 若只想用純 HTTP（免憑證警告），可改用：`uv run python run.py --http`
   - 若本機已安裝 `office-addin-dev-certs`，不加參數會自動啟用 HTTPS。
2. 到右上角 **Settings** 頁面填入：
   - **LiteLLM Base URL**、**API Key**、**Chat Model**
   - **OCR Model**（Chandra OCR 模型名稱，與 OCR 併發數 `OCR_CONCURRENCY`）
   - 點擊「**測試 LiteLLM 連線**」確認連通後按「**儲存設定**」（儲存於 `data/config.json`）。
3. 確認頂端狀態列顯示目前開啟中的 Word / PowerPoint / Excel 檔名。
4. 直接拖放 PDF / DOCX / PPTX / XLSX / 圖片進視窗即可上傳到 `uploads/`，輸入指令即可開始編輯文件並即時檢視截圖。

---

### 方式二：MCP Server（Streamable HTTP `/mcp`）

MCP 端點直接掛載在同一個 FastAPI 服務中，與網頁版**共用同一條 `ComWorker` 排隊佇列、設定、Skills 與 `uploads/` 檔案**，可以與網頁版同時開著安全並存，不會互搶 COM 鎖。

用 exe 時：雙擊啟動，右鍵點系統匣圖示 → **複製 MCP JSON 設定**，貼到 MCP 客戶端即可。Claude Code 可直接執行：

```powershell
claude mcp add --scope user --transport http toolmen-offic-agent https://localhost:8765/mcp
```

網址請以「複製 MCP 網址」的結果為準。程式必須保持執行，MCP 才連得上。Claude Code 在 HTTPS 模式也能直接連線，可以和側邊欄同時使用；若其他客戶端回報憑證錯誤，再切換成 HTTP 模式。

macOS 上的 `word_*`、`ppt_*`、`excel_*` 工具要透過側邊欄執行，因此必須先在對應的 Office 軟體中開啟側邊欄；PDF、OCR 與檔案工具則不需要。

從原始碼執行時：

1. 啟動服務：
   - 若你的 MCP 客戶端不信任本機自簽開發憑證，**建議用 `--http`**：
     ```powershell
     uv run python run.py --http --no-browser
     ```
   - 若需要同時使用 Office 側邊欄（方式三），則使用 HTTPS：
     ```powershell
     uv run python run.py --https --no-browser
     ```
2. 在支援 **Streamable HTTP MCP** 的 AI 客戶端設定中加入以下 JSON（也可在網頁 **Settings** 頁的 **MCP Endpoint** 區塊點「**複製 JSON**」直接取得）：
   - **HTTP 模式（推薦給本機 MCP 客戶端）**：
     ```json
     {
       "mcpServers": {
         "toolmen-offic-agent": {
           "type": "http",
           "url": "http://127.0.0.1:8765/mcp"
         }
       }
     }
     ```
   - **HTTPS 模式（與側邊欄共用時）**：
     ```json
     {
       "mcpServers": {
         "toolmen-offic-agent": {
           "type": "http",
           "url": "https://localhost:8765/mcp"
         }
       }
     }
     ```
3. 連線後即可呼叫所有 `word_*`、`ppt_*`、`excel_*`、`read_pdf`、`pdf_to_images`、檔案與網頁工具；截圖類工具會同時回傳文字摘要與 `ImageContent` 圖片。

---

### 方式三：嵌入 Word / PowerPoint / Excel 側邊欄（Add-in Taskpane）

透過超薄 Office Add-in Manifest（未設高版本 API 門檻，相容 Office 2019 桌面版與 Microsoft 365）把網頁介面直接嵌進 Office 右側邊欄。

#### 前置準備（Windows / macOS 皆同）

1. 安裝並信任本機開發 HTTPS 憑證（首次執行一次即可，Office Add-in 強制要求 HTTPS）：
   ```powershell
   npx office-addin-dev-certs install
   ```
   憑證會存放在 `~/.office-addin-dev-certs/localhost.crt` 與 `localhost.key`。
2. 啟動 HTTPS 服務：
   ```powershell
   uv run python run.py --https --no-browser
   ```

#### Windows 掛載步驟（底層仍走原生 COM，Office 2019 完整支援）

**建議做法：登記到登錄檔（免 npm、免共用資料夾、免系統管理員權限，每台電腦做一次）**

自製的側邊欄沒有上架 Microsoft 商店，要先告訴 Office 說明檔（manifest）放在哪裡，選單裡才會出現。

1. 開啟 `ToolmenOfficeAgent.exe`，右鍵點系統匣圖示，確認選的是 **HTTPS 模式**。
2. 關閉所有 Word / PowerPoint / Excel，在 PowerShell 執行（`$m` 請改成你電腦上 `manifests` 資料夾的實際位置）：
   ```powershell
   $m='C:\Users\User\toolmen-offic-agent\dist\ToolmenOfficeAgent\manifests'
   $k='HKCU:\Software\Microsoft\Office\16.0\WEF\Developer'
   if (!(Test-Path $k)) { New-Item $k -Force | Out-Null }
   'word','powerpoint','excel' | % { New-ItemProperty $k -Name ([xml](Get-Content "$m\$_.xml")).OfficeApp.Id -Value "$m\$_.xml" -Force }
   ```
3. 開啟 Word / PowerPoint / Excel，到 **插入 → 我的增益集**（可能要點旁邊的小箭頭），在「開發人員增益集」選 **Toolmen Office Agent**。
4. 之後點 **常用 → Toolmen AI → Open Agent** 即可開啟側邊欄。使用期間 exe 必須保持執行。

- 搬動或刪除該資料夾後路徑會失效，需重新執行第 2 步。
- 側邊欄突然打不開時，先檢查憑證是否過期（開發憑證效期約 30 天）：執行 `npx office-addin-dev-certs install` 更新後，重新啟動 exe。
- 移除登記：
  ```powershell
  $k='HKCU:\Software\Microsoft\Office\16.0\WEF\Developer'
  '8f3c2a1b-4d5e-4f6a-9b7c-1e2d3c4b5a61','9f4d3b2c-5e6f-4a7b-8c9d-2f3e4d5c6b72','af5e4c3d-6f7a-4b8c-9d0e-3a4f5e6d7c83' | % { Remove-ItemProperty $k -Name $_ }
  ```

**其他做法**（上面的方式不適用時）：

- **方法 1：使用 `office-addin-debugging` 快速掛載（需有 Node/npm）**
  ```powershell
  npx office-addin-debugging start "manifests\word.xml" desktop --app word
  npx office-addin-debugging start "manifests\powerpoint.xml" desktop --app powerpoint
  npx office-addin-debugging start "manifests\excel.xml" desktop --app excel
  ```
- **方法 2：免 npm，使用「受信任的增益集目錄」共享資料夾**
  1. 將 `manifests\` 資料夾設為本機網路共用（例如 `\\<你的電腦名稱>\manifests`）。
  2. 在 Word / PowerPoint / Excel 中開啟 **檔案 → 選項 → 信任中心 → 信任中心設定 → 受信任的增益集目錄**。
  3. 加入該共用路徑，勾選「**顯示在功能表中**」後重新啟動 Office。
  4. 點選 **插入 → 我的增益集 → 共用資料夾**，選擇 **Toolmen Office Agent**。
  5. 之後在「**常用**」分頁右側點 **Open Agent** 即可開啟側邊欄。

#### 每個檔案有自己的對話

- 側邊欄的對話綁定「目前的軟體＋檔案」：Word、PowerPoint、Excel 互不共用，同一個軟體的不同檔案也各自獨立。重新開啟同一個檔案會接續原本的對話。
- 側邊欄**只能修改自己所屬的軟體**，且預設只動自己的檔案（輸入框會顯示檔名）；其他軟體的檔案只能讀取，例如在 PowerPoint 說「把 Word 的內容做成投影片」。
- 尚未存檔的檔案每次開啟側邊欄都是新對話，舊的仍可從左上角選單找回；存檔後對話會跟著檔案。
- 瀏覽器開啟的網頁版不綁定檔案，可以操作三種軟體，也能查看所有側邊欄的對話。

#### macOS 掛載步驟（自動切換 Office.js 雙驅動）

1. 在專案目錄執行 `uv sync`（`pywin32` 標記為 `sys_platform == 'win32'`，macOS 會自動略過）。
2. 將三份 manifest 複製到對應的 macOS Office `wef` 目錄：
   ```bash
   mkdir -p ~/Library/Containers/com.microsoft.Word/Data/Documents/wef
   mkdir -p ~/Library/Containers/com.microsoft.Powerpoint/Data/Documents/wef
   mkdir -p ~/Library/Containers/com.microsoft.Excel/Data/Documents/wef
   cp manifests/word.xml ~/Library/Containers/com.microsoft.Word/Data/Documents/wef/
   cp manifests/powerpoint.xml ~/Library/Containers/com.microsoft.Powerpoint/Data/Documents/wef/
   cp manifests/excel.xml ~/Library/Containers/com.microsoft.Excel/Data/Documents/wef/
   ```
3. 重新啟動 Word / PowerPoint / Excel，在「**插入 → 我的增益集**」載入 **Toolmen Office Agent**，點「**常用 → Open Agent**」開啟側邊欄。
4. 保持 `DRIVER_MODE=auto`（預設）：後端在 macOS 會自動切換為 `officejs` 模式，透過 `/ws/officejs` 與側邊欄內的 `static/officejs-driver.js` 溝通（Word 截圖會由 `getFileAsync(Pdf)` 傳回後端以 PyMuPDF 轉 PNG）。

## 功能一覽

- **Word COM**：`word_open_or_new`、`word_get_info`、`word_get_document_text`、`word_get_document_structure`（支援合併儲存格表格）、`word_manage_styles`、`word_write_paragraphs`（`UndoRecord` 一鍵 Ctrl+Z、顯式 `alignment` 與中西文字型分離 `NameFarEast` / `NameAscii`）、`word_write_table`、`word_table_merge`、`word_format_runs`（段落內局部 run 格式）、`word_insert_image`、`word_header_footer`（頁首頁尾與頁碼）、`word_page_setup`（紙張/方向/邊界）、`word_update_toc`（目錄）、`word_search_replace`、`word_get_ooxml`、`word_insert_ooxml`、`word_set_track_changes`、`word_add_comment`、`word_screenshot`。
- **PowerPoint COM**：`ppt_open_or_new`、`ppt_get_info`、`ppt_list_slide_shapes` / `ppt_read_slide`（遞迴讀取 GroupShape）、`ppt_edit_slide_text`（支援 `shape_path` 群組子文字與多段縮排/項目符號）、`ppt_add_element`、`ppt_delete_shape`、`ppt_manage_slides`、`ppt_edit_master`、`ppt_edit_chart`（圖例/資料標籤/色彩）、`ppt_verify_slides`、`ppt_screenshot`（原生 `Slide.Export` PNG，PowerPoint 2019 完全支援）。
- **Excel COM**：`excel_open_or_new`、`excel_get_info`、`excel_get_cell_ranges`、`excel_get_range_as_csv`、`excel_search_data`、`excel_set_cell_range`（支援 `values` 與逐格樣式/備註 `cells`）、`excel_clear_range`、`excel_copy_to`、`excel_modify_sheet_structure`、`excel_modify_workbook_structure`、`excel_manage_objects`（圖表/表格/樞紐分析表 `add_pivot`）、`excel_manage_cells`（合併儲存格/條件式格式/資料驗證）、`excel_import_csv`、`excel_screenshot`（預設含 A/B/C、1/2/3 欄列標頭與多頁輸出）。
- **PDF & 併發 Chandra OCR**：`read_pdf(mode="auto"|"text"|"ocr")`（PyMuPDF 先抽字，偵測到空白/掃描/`\ufffd`/缺 CJK ToUnicode 映射後以 `OCR_CONCURRENCY` 多執行緒併發呼叫 Chandra OCR 並快取於 `data/ocr_cache/`）、`pdf_to_images`。
- **MCP Server（Streamable HTTP）**：與 Web UI 共用同一個 FastAPI 服務與 `ComWorker` 佇列，端點位於 **`/mcp`**（啟動後可在 Settings 頁一鍵複製 JSON 設定）。
- **內嵌 Office 側邊欄（做法 A）與 macOS 雙驅動**：
  - `run.py` 會自動偵測 `~/.office-addin-dev-certs/localhost.{crt,key}` 啟用 **HTTPS**（也可用 `--https` / `--http` 強制切換）。
  - 三份超薄 Add-in Manifest（未設高版本 API 門檻，相容 Office 2019 Desktop 與 M365）：`manifests/word.xml`、`manifests/powerpoint.xml`、`manifests/excel.xml`。
  - **Windows Sideload**：執行 `manifests/sideload-win.ps1` 查看說明（或以 Trusted Add-in Catalog 掛載資料夾）。
  - **macOS Sideload**：執行 `uv sync`（`pywin32` 僅在 Windows 安裝）、將 `manifests/*.xml` 放入 `~/Library/Containers/com.microsoft.{Word|Powerpoint|Excel}/Data/Documents/wef/`，啟動 `uv run python run.py --https`，系統會自動切換 `driver_mode=officejs`，透過 `/ws/officejs` 與側邊欄內的 `static/officejs-driver.js` 溝通。
- **檔案 / 離線轉檔 / 網頁工具**：`list_files`、`read_text_file`、`write_text_file`、`docx_to_text`、`pptx_to_text`、`xlsx_to_csv`、`web_search`（DuckDuckGo / Brave / Serper）、`web_fetch`、`office_exec_com`（預設關閉，需在設定頁開啟）。
- **Web UI**：多對話管理、即時 Office 狀態列與 Word 追蹤修訂按鈕、檔案上傳與工作區瀏覽、拖放上傳、可摺疊 Thinking 與 Tool Call 卡片、內嵌截圖燈箱、亮暗色主題、Skills 管理（`skills/*.md`）。

## 測試

```powershell
# 單元與 API 測試（不啟動 Office）
uv run pytest tests/test_unit.py tests/test_scope.py -v

# 實機 Word / PowerPoint / Excel COM 測試（不關閉你原本開著的視窗）
uv run pytest tests/test_office_com_live.py -v
```

## 注意事項

- 服務沒有登入機制，請維持預設的 `HOST=127.0.0.1`。伺服器會拒絕來自其他網站的瀏覽器請求，避免惡意網頁讀取 API Key 或操作 Office。
- Python 與 Office 須在相同權限層級執行（皆一般使用者權限），否則 `GetActiveObject` 無法附著到開啟中的視窗。
- 建議本機檔案或單人編輯時使用，避免在 OneDrive 多人即時共編時大量寫入 COM。
