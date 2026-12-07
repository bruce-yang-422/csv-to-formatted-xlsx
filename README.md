<div align="center">
  <img src="./CSharpWinUI3/CsvToFormattedXlsx.App/Assets/CxLogo.png" alt="CSV to Formatted XLSX Logo" width="120" />
  <h1 align="center">CSV to Formatted XLSX</h1>
  <p align="center">
    <a href="https://github.com/bruce-yang-422/csv-to-formatted-xlsx/releases/latest"><img src="https://img.shields.io/badge/version-v0.2.0-0969da" alt="Version" /></a>
    <a href="https://github.com/bruce-yang-422/csv-to-formatted-xlsx/releases/latest"><img src="https://img.shields.io/badge/Windows-10%20%7C%2011-0078D4" alt="Platform" /></a>
    <a href="./CSharpWinUI3/README.md"><img src="https://img.shields.io/badge/.NET-10%20WinUI%203-512BD4" alt=".NET" /></a>
    <a href="./pyproject.toml"><img src="https://img.shields.io/badge/Python-3.11%2B-3776AB" alt="Python" /></a>
    <a href="./LICENSE"><img src="https://img.shields.io/badge/license-MIT-yellow.svg" alt="License: MIT" /></a>
  </p>
</div>

將 Looker Studio、Data Studio 或電商平台匯出的 CSV 報表，安全轉換為適合 Microsoft Excel 閱讀、篩選與樞紐分析的格式化工作簿（`.xlsx`）。所有轉換皆在本機離線執行，不會上傳、修改、移動或刪除原始 CSV 檔案。

> [!NOTE]
> **v0.2.0 取代 v0.1.0**：舊版（v0.1.0）需先將檔案放進指定資料夾再執行，較適合熟悉電腦操作的使用者；新版（v0.2.0）改為一般 Windows 視窗程式，只要用滑鼠點選或拖放檔案就能完成轉換，業務同仁和主管都能直接上手。

本專案提供兩種使用方式：

- **Windows 桌面版（v0.2.0 WinUI 3 免安裝視窗程式，建議優先使用）**：直接以滑鼠點選或拖放檔案即可轉換，不需安裝 Microsoft Excel 或 Python，業務同仁與主管都能快速上手。
- **Python 命令列版（CLI／可封裝 EXE）**：保留供熟悉命令列操作的使用者，用於批次作業、腳本整合與自動化排程。

## 為什麼需要這個工具

直接以 Microsoft Excel 開啟 CSV 報表時，常會遇到資料失真與重工問題。本工具針對常見報表痛點提供安全轉換：

- **保護條碼與識別碼不失真**：條碼、貨號、SKU、訂單編號等欄位強制以 Excel 文字型別與 `@` 格式儲存，保留前導零（如 `02131137`）、超過 15 位的長識別碼（不轉為科學記號）與文字備註（如 `5060412219549三包`）。
- **防止公式注入**：所有文字欄位皆以字串型別寫入，像 `=HYPERLINK(...)`、`+SUM(...)` 等公式外觀內容只會原樣顯示，不會被 Excel 當作公式執行。
- **輸出樞紐分析友善型別**：可明確辨識的日期、日期時間、金額、整數與百分比會轉為對應 Excel 型別；年月欄位以當月 1 日儲存並設定 `yyyy-mm` 顯示格式，方便直接進行日期分組。
- **保守降級、絕不猜測資料**：遇到無法安全判讀的值（例如數量欄出現 `12個`、日期欄出現有歧義的 `08/13/2026`）時，保留原始文字並寫入警告紀錄。
- **自動辨識常見編碼與分隔符**：支援 UTF-8 BOM、UTF-8 與 CP950（Big5）嚴格解碼，並自動偵測逗號（`,`）、分號（`;`）或 Tab（`\t`）分隔。
- **安全發布與批次隔離**：先寫入同目錄暫存檔並重新開啟驗證，確認工作簿完整後才發布至正式檔名；單一 CSV 失敗時，其餘檔案仍會繼續轉換。

## 快速開始：Windows 桌面版

適用於 Windows 10（1809 以上）與 Windows 11 的 x64 電腦。單檔免安裝版已內含 .NET 與 Windows App SDK，不需另外安裝執行環境或 Excel。

- **拖進來就能轉**：把 CSV 從資料夾拖進視窗，或點〈選擇 CSV 檔案〉選取，一次可以處理多個檔案。
- **進度一目了然**：每個檔案都會顯示「處理中」、「完成」或「失敗」，完成後點檔名就能直接打開 Excel。

### 操作步驟

1. 前往 [GitHub Releases](https://github.com/bruce-yang-422/csv-to-formatted-xlsx/releases/latest) 下載 `csv-to-formatted-xlsx-v0.2.0-win-x64.exe`，放置於具有寫入權限的資料夾（例如桌面或文件資料夾）後雙擊執行。
2. 加入待轉 CSV 檔案：拖放 `.csv` 進視窗、點〈選擇 CSV 檔案〉一次選取多個檔案，或點〈選擇資料夾〉載入該資料夾第一層的所有 `.csv`（不含子資料夾，自動略過 `~$` 或 `.` 開頭的暫存檔）。
3. 確認 **儲存位置**（預設為 EXE 旁的 `out` 資料夾），需要時可點〈更改位置〉指定其他輸出目錄。
4. 點〈轉成 Excel〉開始轉換；轉換途中可按〈取消〉中止。清單會逐檔顯示編碼、分隔符與「等待中／處理中／完成／失敗」狀態，完成後點清單中的 Excel 檔名即可直接開啟，或點〈開啟儲存位置〉查看全部輸出。

> [!TIP]
> 若在 EXE 旁建立 `in` 資料夾並放入 CSV，程式啟動時會自動載入；後續放入新檔案後點〈重新掃描〉即可更新清單。

桌面版的詳細介面說明、架構與發佈指令，請參閱 [Windows 桌面版說明](./CSharpWinUI3/README.md)。

## 快速開始：Python 命令列版

需要 **Python 3.11 或以上版本**。以下範例於儲存庫根目錄以 PowerShell 執行（示範使用 Python 3.12）：

```powershell
py -3.12 -m venv .venv
.\.venv\Scripts\Activate.ps1
python -m pip install --editable ".[dev]"
```

將待轉 CSV 放入專案根目錄的 `in` 資料夾後執行：

```powershell
python run_converter.py
```

或透過套件模組／指令入口執行，並搭配參數整合至自動化腳本：

```powershell
python -m csv_to_formatted_xlsx --input ".\我的CSV" --output ".\轉換結果" --no-pause
```

### 常用命令列參數

| 參數 | 說明 |
| --- | --- |
| `--input <路徑>` | 指定 CSV 輸入資料夾（預設為程式旁的 `in`） |
| `--output <路徑>` | 指定 XLSX 輸出資料夾（預設為程式旁的 `out`） |
| `--overwrite` / `--no-overwrite` | 是否安全覆蓋同名 XLSX（預設啟用覆蓋） |
| `--no-pause` | 執行結束後不等待按 Enter（適合排程與批次腳本） |
| `--version` | 顯示版本號 |
| `--help` | 查看完整參數說明 |

### 結束碼

| 結束碼 | 意義 |
| --- | --- |
| `0` | 全部轉換成功，或輸入資料夾沒有 CSV 檔案 |
| `1` | 至少一個 CSV 轉換失敗（其餘檔案已照常處理） |
| `2` | 發生無法繼續執行的程式錯誤 |

### 封裝為 Python 命令列 EXE

若需打包成獨立的 Windows 命令列執行檔（`release\CSV報表轉換工具.exe`），可執行專案內的建置腳本 [scripts/build.bat](./scripts/build.bat)：

```powershell
.\scripts\build.bat
```

腳本會自動建立或啟用 `.venv`、安裝相依套件、執行全部測試，並透過 PyInstaller 產出含 `in`、`out`、`logs` 與 `使用說明.txt` 的可攜資料夾至 `release\`。若需清除建置產物，請執行 [scripts/clean_build.bat](./scripts/clean_build.bat)。

## 欄位判斷與輸出格式

兩套版本採用一致的欄位規則，依標題列欄名（不分英文大小寫，識別碼優先級最高）決定每一欄的 Excel 儲存型別：

| 欄位類型 | 欄名規則與範例 | Excel 儲存方式與格式 |
| --- | --- | --- |
| 識別碼（受保護文字） | `條碼`、`貨號`、`商品碼`、`識別碼`、`訂單編號`、`商品代碼`、`供應商代碼`、`平台商品ID`、`SKU`、`EAN`、`UPC`、`GTIN`、`Barcode`、`Product Code`、`Item Code`、`Order ID`、`Order Number`（含關鍵字亦生效，如 `商品條碼（主要）`、`EAN-13`） | 文字（`@`），完整保留原值與前導零 |
| 年月 | `訂單年月`、`訂購年月`、`下單年月`、`年月`、`Year Month`、`YearMonth`、`Order Year Month`（含「訂單／訂購／下單」＋「年月」） | 當月 1 日日期值，格式 `yyyy-mm` |
| 日期時間 | `訂單時間`、`訂購時間`、`下單時間`、`Datetime`、`Timestamp`、`Order Time` 等（含「訂單／訂購／下單」＋「時間」） | 日期時間（`yyyy-mm-dd hh:mm:ss`）或純時間（`hh:mm:ss`） |
| 日期 | `訂單日期`、`訂購日期`、`下單日期`、`Date`、`Order Date`（含「訂單／訂購／下單」＋「日期」） | 日期值，格式 `yyyy-mm-dd`（僅解析 `YYYY-MM-DD`、`YYYY/MM/DD`、`YYYY.MM.DD`、`YYYY年MM月DD日`） |
| 百分比 | 欄名含 `%`，或為 `百分比`、`Percent`、`Percentage`、`Pct` | 百分比數值，格式 `0.00%`（`12.5%` 存為 `0.125`） |
| 正整數文字 | `重量_公克` | 文字（`@`）；移除無意義小數零（`85.00` → `85`），保留純整數前導零（`0500` → `0500`） |
| 整數 | `數量`、`狀態排序順序`、`年`、`月`、`訂單年`、`訂單月`、`Quantity`、`Qty`、`Year`、`Month`、`Order Year`、`Order Month` | 整數，格式 `0` |
| 金額／小數 | `銷售額`、`金額`、`包裝值`、`單價`、`品項小計`、`訂單總額`、`售價`、`建議售價`、`成本`、`Sales`、`Amount` | 數值，格式 `#,##0.00` |
| 一般文字 | `平台`、`品牌`、`系列`、`品名`、`包裝單位`、`規格`、`單位`，以及其他未符合上述規則的欄位 | 文字（`@`），原樣保留 |

### 輸出工作簿規格

- **檔名格式**：`原始檔名_YYYYMMDD_HHMMSS.xlsx`（同批次共用同一時間戳；Windows 桌面版若遇同名衝突會自動加上 `_2`、`_3` 流水號而不覆蓋既有檔案）。
- **工作表排版**：單一工作表名稱為 `報表`，標題列採深藍底（`#1F4E78`）白色粗體置中、凍結首列、套用全表自動篩選，並依前 500 筆資料自動估算欄寬（介於 8 至 45 字元）。
- **資料完整性檢查**：重複欄名（如多個 `% Δ`）依欄位索引各自處理並記錄警告；若某資料列欄位數與標題列不符，該檔案會中止轉換並指出實際出錯列號，避免產出錯位報表。

## 專案結構與開發測試

| 路徑 | 說明 |
| --- | --- |
| [CSharpWinUI3/](./CSharpWinUI3) | Windows 桌面版（.NET 10 WinUI 3 介面、.NET 8 核心轉換庫與 xUnit 測試） |
| [src/csv_to_formatted_xlsx/](./src/csv_to_formatted_xlsx) | Python 命令列版核心模組（CSV 讀取、欄位規則、XLSX 寫入、批次流程與日誌） |
| [tests/](./tests) | Python 版 pytest 自動化測試 |
| [scripts/](./scripts) | Python 版 Windows PyInstaller 封裝與清除腳本 |
| [pyproject.toml](./pyproject.toml) | Python 套件設定、相依套件與 pytest／ruff 組態 |
| [LICENSE](./LICENSE) | MIT 授權條款 |

執行 Python 版測試與程式碼檢查：

```powershell
python -m pytest
python -m ruff check src tests run_converter.py
```

執行 C# / WinUI 3 版測試與開發啟動（需 Windows 與 .NET 10 SDK，於 `CSharpWinUI3` 目錄下執行）：

```powershell
dotnet test .\CsvToFormattedXlsx.Tests\CsvToFormattedXlsx.Tests.csproj -c Release
dotnet run --project .\CsvToFormattedXlsx.App\CsvToFormattedXlsx.App.csproj -c Release -p:Platform=x64
```

## 取得協助與常見問題

- **無法寫入 XLSX**：目標檔案可能正被 Microsoft Excel 開啟鎖定，或輸出資料夾沒有寫入權限；請關閉檔案或改選其他儲存位置後重試。
- **編碼不支援**：程式採嚴格解碼，不會略過無法辨識的字元；請先將 CSV 另存為 UTF-8 BOM、UTF-8 或 CP950。
- **欄位數不一致**：表示 CSV 某列的欄位數與標題列不同，請依錯誤訊息中的列號檢查來源檔是否缺少引號或有多餘分隔符。
- **Windows SmartScreen 提醒**：免安裝 EXE 尚未進行程式碼簽章，執行前請確認檔案來自本專案的官方 GitHub Releases。
- **查看轉換紀錄**：Windows 桌面版可在轉換完成後點〈複製紀錄〉；Python 版會將摘要與警告寫入 `logs\converter.log`（僅記錄檔名、編碼、列數與錯誤摘要，不記錄報表內容）。

若仍遇到問題、轉換結果不符預期，或希望新增欄位規則，請前往 [GitHub Issues](https://github.com/bruce-yang-422/csv-to-formatted-xlsx/issues) 回報，並附上使用版本（桌面版或 Python 版）、操作步驟及轉換紀錄。如需提供 CSV 範例，請先移除個資與機密資訊，只保留可重現問題的最小資料集。

## 維護、貢獻與授權

本專案由 **Bruce Yang** 維護。歡迎透過 [GitHub Issues](https://github.com/bruce-yang-422/csv-to-formatted-xlsx/issues) 提出建議或發送 Pull Request；若修改了欄位分類或轉換規則，請同步更新 Python 版與 C# WinUI 3 版對應程式碼，並確保兩套自動化測試皆通過。

本專案採用 [MIT License](./LICENSE) 授權。
