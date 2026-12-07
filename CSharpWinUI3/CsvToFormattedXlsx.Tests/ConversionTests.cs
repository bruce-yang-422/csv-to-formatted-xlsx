using ClosedXML.Excel;
using CsvToFormattedXlsx.Core;
using Xunit;

namespace CsvToFormattedXlsx.Tests;

public sealed class ConversionTests
{
    [Fact]
    public async Task ExplicitFilesWithSameNameProduceSeparateWorkbooks()
    {
        var root = Directory.CreateTempSubdirectory();
        try
        {
            var first = root.CreateSubdirectory("first");
            var second = root.CreateSubdirectory("second");
            var a = Path.Combine(first.FullName, "report.csv");
            var b = Path.Combine(second.FullName, "report.csv");
            File.WriteAllText(a, "SKU,qty\n001,1");
            File.WriteAllText(b, "SKU,qty\n002,2");
            File.WriteAllText(Path.Combine(first.FullName, "ignore.csv"), "SKU,qty\n003,3");
            var result = await new ConversionService().ConvertFilesAsync([a, b], Path.Combine(root.FullName, "out"));
            Assert.Equal(2, result.SuccessCount);
            Assert.Equal(2, result.Files.Select(file => file.Output).Distinct().Count());
            Assert.All(result.Files, file => Assert.True(File.Exists(file.Output)));
        }
        finally { root.Delete(recursive: true); }
    }

    [Theory]
    [InlineData("條碼", ColumnKind.ProtectedText)] [InlineData("Barcode Number", ColumnKind.ProtectedText)] [InlineData("訂單日期", ColumnKind.Date)] [InlineData("數量", ColumnKind.Integer)] [InlineData("% Δ", ColumnKind.Percent)]
    public void ClassifiesColumns(string header, ColumnKind expected) => Assert.Equal(expected, ColumnRules.Classify(header));

    [Fact]
    public void PositiveIntegerTextPreservesLeadingZeros()
    {
        Assert.Equal("0500", ColumnRules.Convert("0500", ColumnKind.PositiveIntegerText).Value);
        Assert.Equal("500", ColumnRules.Convert("500.00", ColumnKind.PositiveIntegerText).Value);
    }

    [Fact]
    public void ReadsAndWritesProtectedTextAndTypedValues()
    {
        var root = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N")); Directory.CreateDirectory(root);
        try
        {
            var csv = Path.Combine(root, "report.csv"); File.WriteAllText(csv, "條碼,數量,訂單日期,% Δ,備註\r\n02131137,1,2026-12-07,12.5%,=SUM(1)\r\n", new System.Text.UTF8Encoding(true));
            var doc = CsvReaderService.Read(csv); var xlsx = Path.Combine(root, "report.xlsx"); XlsxWriter.Write(doc, xlsx);
            using var book = new XLWorkbook(xlsx); var sheet = book.Worksheet("報表");
            Assert.Equal("02131137", sheet.Cell("A2").GetString()); Assert.Equal(XLDataType.Text, sheet.Cell("A2").DataType);
            Assert.Equal(1d, sheet.Cell("B2").GetDouble()); Assert.Equal(new DateTime(2026, 12, 7), sheet.Cell("C2").GetDateTime());
            Assert.Equal(0.125d, sheet.Cell("D2").GetDouble(), 6); Assert.Equal(XLDataType.Text, sheet.Cell("E2").DataType);
        }
        finally { Directory.Delete(root, true); }
    }

    [Fact]
    public void ReportsMismatchedRows()
    {
        var file = Path.GetTempFileName(); File.WriteAllText(file, "a,b\n1\n");
        try { Assert.Throws<InvalidDataException>(() => CsvReaderService.Read(file)); } finally { File.Delete(file); }
    }
}
