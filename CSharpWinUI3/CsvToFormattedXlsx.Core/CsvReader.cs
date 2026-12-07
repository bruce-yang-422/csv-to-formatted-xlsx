using CsvHelper;
using CsvHelper.Configuration;
using System.Globalization;
using System.Text;

namespace CsvToFormattedXlsx.Core;

public static class CsvReaderService
{
    static CsvReaderService() => Encoding.RegisterProvider(CodePagesEncodingProvider.Instance);

    public static CsvDocument Read(string path)
    {
        var bytes = File.ReadAllBytes(path);
        var (text, encoding) = Decode(bytes);
        var delimiter = DetectDelimiter(text);
        var config = new CsvConfiguration(CultureInfo.InvariantCulture) { Delimiter = delimiter, BadDataFound = null, MissingFieldFound = null, DetectDelimiter = false };
        using var input = new StringReader(text);
        using var csv = new CsvHelper.CsvReader(input, config);
        if (!csv.Read()) throw new InvalidDataException("CSV 是空檔案，缺少標題列");
        var headers = csv.Parser.Record?.Select(x => x.TrimStart('\uFEFF').Trim()).ToArray() ?? [];
        if (headers.Length == 0 || headers.All(string.IsNullOrWhiteSpace)) throw new InvalidDataException("CSV 缺少有效的標題列");
        var warnings = new List<string>();
        var blanks = headers.Select((x, i) => (x, i)).Where(x => string.IsNullOrEmpty(x.x)).Select(x => (x.i + 1).ToString()).ToArray();
        if (blanks.Length > 0) warnings.Add("空白欄名位於第 " + string.Join("、", blanks) + " 欄");
        var duplicates = headers.Where(x => x.Length > 0).GroupBy(x => string.Join(" ", x.Split((char[]?)null, StringSplitOptions.RemoveEmptyEntries)), StringComparer.OrdinalIgnoreCase).Where(g => g.Count() > 1).Select(g => g.Key).ToArray();
        if (duplicates.Length > 0) warnings.Add("重複欄名：" + string.Join("、", duplicates));
        var rows = new List<string[]>();
        while (csv.Read())
        {
            var row = csv.Parser.Record ?? [];
            if (row.Length == 0) continue;
            if (row.Length != headers.Length) throw new InvalidDataException($"第 {csv.Parser.RawRow} 列欄位數不一致：預期 {headers.Length} 欄，實際 {row.Length} 欄");
            rows.Add(row.ToArray());
        }
        return new CsvDocument(headers, rows, encoding, warnings) { Delimiter = delimiter };
    }

    private static (string Text, string Name) Decode(byte[] bytes)
    {
        var strictUtf8 = new UTF8Encoding(false, true);
        try { return (strictUtf8.GetString(bytes).TrimStart('\uFEFF'), bytes.Length >= 3 && bytes[0] == 0xEF && bytes[1] == 0xBB && bytes[2] == 0xBF ? "utf-8-sig" : "utf-8"); }
        catch (DecoderFallbackException) { }
        try { var cp950 = Encoding.GetEncoding(950, EncoderFallback.ExceptionFallback, DecoderFallback.ExceptionFallback); return (cp950.GetString(bytes), "cp950"); }
        catch (DecoderFallbackException ex) { throw new InvalidDataException("不支援的 CSV 編碼（僅支援 UTF-8 BOM、UTF-8、CP950）", ex); }
    }

    private static string DetectDelimiter(string text)
    {
        var line = text.Split(['\r', '\n'], 2)[0];
        var candidates = new[] { ',', ';', '\t' };
        return candidates.OrderByDescending(c => CountOutsideQuotes(line, c)).First().ToString();
    }
    private static int CountOutsideQuotes(string line, char delimiter) { var quoted = false; var count = 0; foreach (var c in line) { if (c == '"') quoted = !quoted; else if (c == delimiter && !quoted) count++; } return count; }
}
