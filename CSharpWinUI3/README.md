# CSV to Formatted XLSX｜Windows 桌面版

這個工具會把 CSV 轉成排版好的 Excel 工作簿（`.xlsx`）。條碼、貨號、訂單編號這類識別碼一律以文字儲存，前導零和長數字不會被 Excel 改掉。日期、數量、金額、百分比只要能明確判讀，就會轉成 Excel 能排序、篩選和計算的型別。

本版以 C#、.NET 10 和 WinUI 3 撰寫。所有轉換都在本機完成，不會上傳任何資料。

## 下載與執行

在 Windows 10（1809 以上）或 Windows 11 的 x64 電腦上，從 [GitHub Releases](https://github.com/bruce-yang-422/csv-to-formatted-xlsx/releases/latest) 下載 `csv-to-formatted-xlsx-v0.2.0-win-x64.exe`，雙擊即可使用。這是單一檔案的免安裝版，已內含 .NET 執行環境與 Windows App SDK，電腦上不必安裝 Microsoft Excel。

程式預設把結果存到 EXE 旁邊的 `out` 資料夾。請把 EXE 放在有寫入權限的位置（例如桌面或文件資料夾），或在程式裡改用其他儲存位置。

## 使用方式

1. **加入 CSV**：用下列任一種方式把檔案加入「待轉清單」。
   - 點〈選擇 CSV 檔案〉或中間的拖放區，一次選取一個或多個檔案。
   - 從檔案總管把 `.csv` 檔案拖進視窗。不是 `.csv` 的檔案會被略過。
   - 點〈選擇資料夾〉載入整個資料夾的 CSV。只讀取該資料夾的第一層，不含子資料夾，並略過 `~$` 或 `.` 開頭的暫存檔。
2. **確認儲存位置**：「儲存位置」顯示目前的輸出資料夾，可點〈更改位置〉換到別處。
3. **開始轉換**：點〈轉成 Excel〉。清單會逐檔顯示偵測到的編碼、分隔符與狀態（等待中、處理中、完成、失敗）。轉換途中可按〈取消〉。
4. **查看結果**：點清單中的 Excel 檔名可直接開啟該檔，或點〈開啟儲存位置〉開啟整個輸出資料夾。

清單每頁顯示 5 個檔案，檔案較多時可用〈上一頁〉、〈下一頁〉切換。〈清空清單〉會移除所有待轉檔案。

程式啟動時，如果 EXE 旁邊有 `in` 資料夾，會自動載入裡面的 CSV。之後再放入新檔案，點〈重新掃描〉即可更新清單。

## 轉換結果

每個 CSV 會產生一個 Excel 檔，檔名格式為 `原檔名_yyyyMMdd_HHmmss.xlsx`。如果同一批次有同名檔案，或輸出資料夾已有相同檔名，會依序加上 `_2`、`_3` 等編號，不會覆蓋既有檔案。

工作簿只有一個名為「報表」的工作表，並套用以下格式：

- 標題列為深藍底、白色粗體字並置中。
- 凍結首列，並在整個資料範圍加上自動篩選。
- 依前 500 列內容自動調整欄寬，寬度介於 8 到 45 個字元之間。

程式會先寫入暫存檔並重新讀取確認，驗證無誤後才存成正式檔名。即使寫入中途失敗，也不會留下損壞的 Excel 檔。

## 讀取規則

- **編碼**：依序嘗試 UTF-8（含或不含 BOM）與 CP950（Big5）。兩者都無法解讀時，該檔會標示為失敗。
- **分隔符**：依標題列中引號外出現次數最多者，從逗號、分號、Tab 三者中自動判斷。
- **標題列**：檔案第一列視為標題。空白欄名和重複欄名會記錄為警告，但不會中止轉換。
- **欄位數**：任一資料列的欄位數與標題列不同時，該檔會標示為失敗，紀錄中會指出出錯的列號。空白列會略過。

## 欄位判斷規則

程式依欄名（不分大小寫）決定每一欄的儲存方式：

| 欄位類型 | 欄名範例 | 儲存方式 |
| --- | --- | --- |
| 識別碼 | 條碼、貨號、商品碼、識別碼、訂單編號、商品代碼、供應商代碼、平台商品ID、SKU、EAN、UPC、GTIN、Barcode、Product Code、Item Code、Order ID、Order Number | 文字，保留原值 |
| 年月 | 訂單年月、年月、Year Month | 該月 1 日，格式 `yyyy-mm` |
| 日期時間 | 訂單時間、下單時間、Datetime、Timestamp、Order Time | 日期時間，格式 `yyyy-mm-dd hh:mm:ss`；只有時間時為 `hh:mm:ss` |
| 日期 | 訂單日期、下單日期、Date、Order Date | 日期，格式 `yyyy-mm-dd` |
| 百分比 | 欄名含 `%`，或為百分比、Percent、Pct | 百分比，格式 `0.00%`（`12.5%` 存為 0.125） |
| 整數 | 數量、年、月、訂單年、訂單月、Quantity、Qty | 整數 |
| 數值 | 金額、銷售額、單價、售價、建議售價、成本、品項小計、訂單總額、Sales、Amount | 數值，格式 `#,##0.00` |
| 正整數文字 | 重量_公克 | 文字，保留前導零（`0500` 仍為 `0500`） |
| 其他 | 不符合以上規則的欄位 | 文字，保留原值 |

識別碼的判斷優先於其他規則。另外，以「訂單」「訂購」「下單」開頭，並以「年月」「時間」「日期」結尾的中文欄名，也會比照上表處理。

日期可辨識 `2026-12-07`、`2026/12/07`、`2026.12.07`、`2026年12月07日`，日期時間另可加上 `HH:mm` 或 `HH:mm:ss`。數字中的千分位逗號會先移除再判讀。

某個值無法依欄位類型安全判讀時，會保留原始文字，並在轉換紀錄中加入警告。每個檔案最多記錄 100 則警告。所有文字欄位都設定為「文字」格式，因此 `=SUM(1)` 這類看起來像公式的內容會原樣顯示，不會被 Excel 當成公式執行。

## 錯誤處理

單一檔案轉換失敗時，其餘檔案會繼續處理。完成後畫面會顯示成功與失敗數量，有失敗時會跳出提醒。點〈複製紀錄〉可把完整轉換紀錄複製到剪貼簿，方便查看原因或回報問題。

## 開發

需要 Windows 與 .NET 10 SDK。以下指令都在 `CSharpWinUI3` 資料夾中執行。

執行測試：

```powershell
dotnet test .\CsvToFormattedXlsx.Tests\CsvToFormattedXlsx.Tests.csproj -c Release
```

在開發環境啟動程式：

```powershell
dotnet run --project .\CsvToFormattedXlsx.App\CsvToFormattedXlsx.App.csproj -c Release -p:Platform=x64
```

發布 Windows x64 單檔免安裝版，並依 `csv-to-formatted-xlsx-v版本號-平台.exe` 的格式命名後放到 `releases` 資料夾：

```powershell
dotnet publish .\CsvToFormattedXlsx.App\CsvToFormattedXlsx.App.csproj -c Release -r win-x64 --self-contained true -p:Platform=x64 -p:PublishSingleFile=true -p:EnableMsixTooling=true -p:DebugType=None -o .\publish
Move-Item .\publish\CsvToFormattedXlsx.App.exe .\releases\csv-to-formatted-xlsx-v0.2.0-win-x64.exe -Force
```

版本號定義在 `CsvToFormattedXlsx.App.csproj` 的 `<Version>`，會寫入 EXE 的檔案內容。發布新版時，請同步更新這個值和檔名中的版本號。`releases` 中的 EXE 不會提交到 Git，請上傳到 GitHub Releases。

專案也支援 ARM64。若要發布 ARM64 版，請把指令中的 `win-x64` 換成 `win-arm64`，`Platform=x64` 換成 `Platform=ARM64`。

### 專案結構

| 專案 | 內容 |
| --- | --- |
| [CsvToFormattedXlsx.App](./CsvToFormattedXlsx.App) | WinUI 3 桌面介面（.NET 10） |
| [CsvToFormattedXlsx.Core](./CsvToFormattedXlsx.Core) | CSV 讀取（CsvHelper）、欄位判斷與 Excel 輸出（ClosedXML），目標框架為 .NET 8 |
| [CsvToFormattedXlsx.Tests](./CsvToFormattedXlsx.Tests) | xUnit 自動測試 |

## 問題回報與授權

本專案由 Bruce Yang 維護。遇到問題時，請到 [GitHub Issues](https://github.com/bruce-yang-422/csv-to-formatted-xlsx/issues) 說明操作步驟、預期結果，並附上〈複製紀錄〉取得的轉換紀錄。如需附上 CSV，請提供已移除個資與機密資料的最小範例。

本專案採用 [MIT 授權](../LICENSE)。
