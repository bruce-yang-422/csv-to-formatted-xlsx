namespace CsvToFormattedXlsx.Core;

public enum ColumnKind { ProtectedText, Text, PositiveIntegerText, Integer, Decimal, Percent, Date, DateTime, YearMonth }

public sealed record CsvDocument(string[] Headers, List<string[]> Rows, string EncodingName, List<string> Warnings)
{
    public string? Delimiter { get; init; }
}
public sealed record ConversionResult(string Source, string? Output, bool Success, int RowCount, string? Encoding, IReadOnlyList<string> Warnings, string? Error)
{
    public string? Delimiter { get; init; }
}
public sealed record BatchProgress(int Completed, int Total, string FileName, string Message)
{
    public ConversionResult? Result { get; init; }
    public string? Source { get; init; }
}
public sealed record BatchResult(int SuccessCount, int FailureCount, IReadOnlyList<ConversionResult> Files);
