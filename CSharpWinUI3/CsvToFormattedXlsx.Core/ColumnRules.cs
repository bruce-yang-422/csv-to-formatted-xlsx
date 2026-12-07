using System.Globalization;
using System.Text.RegularExpressions;

namespace CsvToFormattedXlsx.Core;

public static partial class ColumnRules
{
    private static readonly HashSet<string> ProtectedHeaders = new(StringComparer.OrdinalIgnoreCase)
    { "條碼", "条码", "貨號", "货号", "sku", "ean", "upc", "gtin", "barcode", "訂單編號", "商品代碼", "供應商代碼", "平台商品id", "order id", "order number" };
    private static readonly string[] ProtectedChinese = ["條碼", "条码", "貨號", "货号", "商品碼", "商品码", "識別碼", "识别码"];
    private static readonly HashSet<string> TextHeaders = new(StringComparer.OrdinalIgnoreCase) { "平台", "品牌", "系列", "品名", "包裝單位", "規格", "單位" };
    private static readonly HashSet<string> IntegerHeaders = new(StringComparer.OrdinalIgnoreCase) { "訂單年", "訂單月", "訂購年", "訂購月", "下單年", "下單月", "年", "月", "order year", "order month", "year", "month", "數量", "狀態排序順序", "quantity", "qty" };
    private static readonly HashSet<string> DecimalHeaders = new(StringComparer.OrdinalIgnoreCase) { "銷售額", "金額", "包裝值", "單價", "品項小計", "訂單總額", "售價", "建議售價", "成本", "sales", "amount" };

    public static ColumnKind Classify(string header, IEnumerable<string>? aliases = null)
    {
        var normalized = Normalize(header);
        var searchable = Regex.Replace(normalized, "[_-]+", " ");
        if (ProtectedHeaders.Contains(normalized) || ProtectedChinese.Any(normalized.Contains) ||
            EnglishProtected().IsMatch(searchable) || (aliases?.Any(x => Normalize(x) == normalized) ?? false)) return ColumnKind.ProtectedText;
        var compact = normalized.Replace(" ", "");
        var chineseOrder = new[] { "訂單", "訂購", "下單" }.Any(compact.StartsWith);
        var words = searchable.Split(' ', StringSplitOptions.RemoveEmptyEntries);
        var englishOrder = words.Contains("order");
        if (new[] { "訂單年月", "訂購年月", "下單年月", "年月", "year month", "yearmonth", "order year month" }.Contains(searchable) || chineseOrder && compact.EndsWith("年月")) return ColumnKind.YearMonth;
        if (new[] { "訂單時間", "訂購時間", "下單時間", "datetime", "timestamp", "order time", "order datetime", "order timestamp" }.Contains(searchable) || chineseOrder && compact.EndsWith("時間") || englishOrder && words.Any(x => x is "time" or "datetime" or "timestamp")) return ColumnKind.DateTime;
        if (new[] { "訂單日期", "訂購日期", "下單日期", "date", "order date" }.Contains(searchable) || chineseOrder && compact.EndsWith("日期") || englishOrder && words.Contains("date")) return ColumnKind.Date;
        if (normalized.Contains('%') || new[] { "百分比", "percent", "percentage", "pct" }.Contains(normalized)) return ColumnKind.Percent;
        if (normalized == "重量_公克") return ColumnKind.PositiveIntegerText;
        if (IntegerHeaders.Contains(normalized) || IntegerHeaders.Contains(searchable)) return ColumnKind.Integer;
        if (DecimalHeaders.Contains(normalized)) return ColumnKind.Decimal;
        return ColumnKind.Text;
    }

    public static (object? Value, string? Warning) Convert(string value, ColumnKind kind)
    {
        if (value.Length == 0) return (null, null);
        if (kind is ColumnKind.ProtectedText or ColumnKind.Text) return (value, null);
        var s = value.Trim();
        var number = s.Replace(",", "");
        if (kind == ColumnKind.PositiveIntegerText && Regex.IsMatch(s, @"^\+?\d+$") && decimal.TryParse(number, NumberStyles.Integer, CultureInfo.InvariantCulture, out var positiveInteger) && positiveInteger > 0) return (s.TrimStart('+'), null);
        if (kind == ColumnKind.PositiveIntegerText && decimal.TryParse(number, NumberStyles.Number, CultureInfo.InvariantCulture, out var positive) && positive > 0 && positive == decimal.Truncate(positive)) return (positive.ToString("0", CultureInfo.InvariantCulture), null);
        if (kind == ColumnKind.Integer && long.TryParse(number, NumberStyles.Integer, CultureInfo.InvariantCulture, out var integer)) return (integer, null);
        if (kind == ColumnKind.Decimal && decimal.TryParse(number, NumberStyles.Number, CultureInfo.InvariantCulture, out var dec)) return (dec, null);
        if (kind == ColumnKind.Percent)
        {
            var hasPercent = s.EndsWith('%');
            var raw = hasPercent ? s[..^1].Trim().Replace(",", "") : number;
            if (decimal.TryParse(raw, NumberStyles.Number, CultureInfo.InvariantCulture, out var percent)) return (hasPercent ? percent / 100m : percent, null);
        }
        string[] dateFormats = ["yyyy-MM-dd", "yyyy/MM/dd", "yyyy.MM.dd", "yyyy年MM月dd日"];
        if (kind == ColumnKind.Date && DateTime.TryParseExact(s, dateFormats, CultureInfo.InvariantCulture, DateTimeStyles.None, out var date)) return (date.Date, null);
        string[] dateTimeFormats = ["yyyy-MM-dd HH:mm:ss", "yyyy-MM-dd HH:mm", "yyyy/MM/dd HH:mm:ss", "yyyy/MM/dd HH:mm", "yyyy-MM-dd'T'HH:mm:ss", "yyyy-MM-dd'T'HH:mm", "yyyy年MM月dd日 HH:mm:ss", "yyyy年MM月dd日 HH:mm"];
        if (kind == ColumnKind.DateTime && DateTime.TryParseExact(s, dateTimeFormats, CultureInfo.InvariantCulture, DateTimeStyles.None, out var dt)) return (dt, null);
        if (kind == ColumnKind.DateTime && TimeSpan.TryParseExact(s, ["hh\\:mm\\:ss", "hh\\:mm"], CultureInfo.InvariantCulture, out var time)) return (time, null);
        string[] ymFormats = ["yyyy-MM", "yyyy/MM", "yyyy.MM", "yyyy年MM月", "yyyyMM"];
        if (kind == ColumnKind.YearMonth && DateTime.TryParseExact(s, ymFormats, CultureInfo.InvariantCulture, DateTimeStyles.None, out var ym)) return (new DateTime(ym.Year, ym.Month, 1), null);
        var label = kind switch { ColumnKind.Integer => "整數", ColumnKind.Decimal => "數值", ColumnKind.Percent => "百分比", ColumnKind.Date => "日期", ColumnKind.DateTime => "日期時間", ColumnKind.YearMonth => "年月", _ => "正整數" };
        return (value, $"無法安全解析為{label}，已保留原始文字");
    }

    private static string Normalize(string value) => Regex.Replace(value.TrimStart('\uFEFF').Trim(), @"\s+", " ").ToLowerInvariant();
    [GeneratedRegex(@"(?:^|[^a-z0-9])(?:barcode|bar\s*code|ean(?:\s*\d+)?|upc(?:\s*[ae])?|gtin(?:\s*\d+)?|sku|product\s+code|item\s+code)(?:$|[^a-z0-9])", RegexOptions.IgnoreCase)]
    private static partial Regex EnglishProtected();
}
