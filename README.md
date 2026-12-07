# CSV to Formatted XLSX

把 Looker Studio、Data Studio 等工具匯出的 CSV 轉成適合 Excel 閱讀、篩選與樞紐分析的工作簿。轉換在本機執行，原始 CSV 會保留。

如果只想轉換報表，使用 **WinUI 3 免安裝版**。如需從命令列或腳本執行批次工作，可使用 **Python 版**。

## Windows 桌面版

從 [GitHub Releases](https://github.com/bruce-yang-422/csv-to-formatted-xlsx/releases/latest) 下載 Windows x64 單檔免安裝版 `csv-to-formatted-xlsx-v0.2.0-win-x64.exe`，雙擊執行。程式包含所需的 .NET 和 Windows App SDK，可從有寫入權限的資料夾執行。轉換時無需安裝 Microsoft Excel 或 Python。

1. 點〈選擇 CSV 檔案〉選取一個或多個檔案，或將 CSV 從檔案總管拖進視窗。若要處理整批報表，點〈選擇資料夾〉載入該資料夾第一層的 CSV。
2. 確認待轉清單和儲存位置。預設輸出到 EXE 旁的 `out`，可點〈更改位置〉指定其他資料夾。
3. 點〈轉成 Excel〉。完成後可從清單開啟個別工作簿，或點〈開啟儲存位置〉查看所有輸出。

若將 CSV 放進 EXE 旁自行建立的 `in` 資料夾，可以點〈重新掃描〉載入。建置與發布指令請見 [WinUI 3 版說明](./CSharpWinUI3/README.md)。

## 轉換結果

- **保留識別碼**。條碼、貨號、SKU、訂單編號等欄位以文字儲存，保留前導零和長識別碼。公式外觀的一般文字也以文字儲存。
- **支援 Excel 分析**。能安全解析的日期、日期時間、金額、整數和百分比會儲存為對應型別。年月儲存為當月第一天，畫面只顯示年月，方便日期分組。無法安全解析的值會保留原文並留下紀錄。
- **辨識常見 CSV 格式**。支援 UTF-8、UTF-8 BOM、CP950，以及逗號、分號或 Tab 分隔。
- **輸出可直接使用的工作簿**。加上標題格式、首列凍結、篩選和欄寬。輸出檔名含時間戳記，WinUI 3 版遇到同名輸出時會加上流水號。單一檔案失敗時，其餘檔案會繼續處理。

## Python 命令列版

需要 Python 3.11 或以上版本。以下命令從儲存庫根目錄執行，範例使用 Python 3.12。

```powershell
py -3.12 -m venv .venv
.\.venv\Scripts\Activate.ps1
python -m pip install --editable ".[dev]"
python run_converter.py
```

預設讀取根目錄的 `in`，將工作簿存到 `out`，並寫入 `logs\converter.log`。執行自動化工作時可指定路徑：

```powershell
python -m csv_to_formatted_xlsx --input ".\我的CSV" --output ".\轉換結果" --no-pause
```

用 `python -m csv_to_formatted_xlsx --help` 查看全部參數。結束碼 `0` 代表全部成功或沒有輸入檔，`1` 代表至少一檔失敗，`2` 代表程式遇到無法繼續的錯誤。

開發時可用 `python -m pytest` 跑測試，或用 `python -m ruff check src tests run_converter.py` 檢查程式碼。Python 版 Windows 封裝使用 [build.bat](./scripts/build.bat)。

## 問題回報與授權

專案由 Bruce Yang 維護。若轉換結果不符預期，請到 [GitHub Issues](https://github.com/bruce-yang-422/csv-to-formatted-xlsx/issues) 附上使用版本、操作步驟及錯誤紀錄。WinUI 3 版可用〈複製紀錄〉取得轉換紀錄。若要附 CSV，請使用已移除個資及機密資料的最小範例。

本專案採用 [MIT 授權](./LICENSE)。
