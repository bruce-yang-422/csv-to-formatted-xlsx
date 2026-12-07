using ClosedXML.Excel;
using System.Globalization;

namespace CsvToFormattedXlsx.Core;

public static class XlsxWriter
{
    public static IReadOnlyList<string> Write(CsvDocument document, string outputPath, IEnumerable<string>? aliases = null)
    {
        Directory.CreateDirectory(Path.GetDirectoryName(outputPath)!);
        var warnings = new List<string>(document.Warnings);
        using var workbook = new XLWorkbook();
        var sheet = workbook.AddWorksheet("報表");
        var rules = document.Headers.Select(x => ColumnRules.Classify(x, aliases)).ToArray();
        for (var col = 0; col < document.Headers.Length; col++) sheet.Cell(1, col + 1).SetValue(document.Headers[col]);
        var header = sheet.Range(1, 1, 1, document.Headers.Length);
        header.Style.Fill.BackgroundColor = XLColor.FromHtml("#1F4E78");
        header.Style.Font.FontColor = XLColor.White; header.Style.Font.Bold = true; header.Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
        for (var row = 0; row < document.Rows.Count; row++)
        {
            for (var col = 0; col < document.Headers.Length; col++)
            {
                var cell = sheet.Cell(row + 2, col + 1);
                var (value, warning) = ColumnRules.Convert(document.Rows[row][col], rules[col]);
                if (warning is not null && warnings.Count < 100) warnings.Add($"第 {row + 2} 列「{document.Headers[col]}」：{warning}");
                SetCell(cell, value, rules[col]);
            }
        }
        sheet.SheetView.FreezeRows(1);
        sheet.Range(1, 1, Math.Max(1, document.Rows.Count + 1), document.Headers.Length).SetAutoFilter();
        sheet.Row(1).Height = 24;
        for (var col = 1; col <= document.Headers.Length; col++) { sheet.Column(col).AdjustToContents(1, Math.Min(501, document.Rows.Count + 1)); sheet.Column(col).Width = Math.Clamp(sheet.Column(col).Width + 1, 8, 45); }
        var temp = Path.Combine(Path.GetDirectoryName(outputPath)!, $".{Path.GetFileNameWithoutExtension(outputPath)}-{Guid.NewGuid():N}.tmp.xlsx");
        try { workbook.SaveAs(temp); using (var verify = new XLWorkbook(temp)) { if (verify.Worksheets.Count == 0) throw new InvalidDataException("暫存 XLSX 不含工作表"); } File.Move(temp, outputPath, true); }
        finally { if (File.Exists(temp)) File.Delete(temp); }
        return warnings;
    }

    private static void SetCell(IXLCell cell, object? value, ColumnKind kind)
    {
        if (value is null) return;
        if (value is string text) { cell.SetValue(text); cell.Style.NumberFormat.Format = "@"; return; }
        switch (value)
        {
            case long l: cell.SetValue(l); break;
            case decimal d: cell.SetValue(d); break;
            case DateTime dt: cell.SetValue(dt); break;
            case TimeSpan ts: cell.SetValue(ts); break;
            default: cell.SetValue(Convert.ToString(value, CultureInfo.InvariantCulture)); break;
        }
        cell.Style.NumberFormat.Format = kind switch { ColumnKind.Integer => "0", ColumnKind.Decimal => "#,##0.00", ColumnKind.Percent => "0.00%", ColumnKind.Date => "yyyy-mm-dd", ColumnKind.DateTime when value is TimeSpan => "hh:mm:ss", ColumnKind.DateTime => "yyyy-mm-dd hh:mm:ss", ColumnKind.YearMonth => "yyyy-mm", _ => "General" };
    }
}
