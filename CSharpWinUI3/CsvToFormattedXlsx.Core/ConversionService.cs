namespace CsvToFormattedXlsx.Core;

public sealed class ConversionService
{
    public static string[] DiscoverFiles(string inputFolder) =>
        Directory.EnumerateFiles(inputFolder)
            .Where(x => Path.GetExtension(x).Equals(".csv", StringComparison.OrdinalIgnoreCase)
                && !Path.GetFileName(x).StartsWith("~$") && !Path.GetFileName(x).StartsWith('.'))
            .OrderBy(Path.GetFileName, StringComparer.OrdinalIgnoreCase).ToArray();

    public Task<BatchResult> ConvertFolderAsync(string inputFolder, string outputFolder, IProgress<BatchProgress>? progress = null, CancellationToken cancellationToken = default) =>
        Task.Run(() =>
        {
            Directory.CreateDirectory(inputFolder);
            return ConvertFiles(DiscoverFiles(inputFolder), outputFolder, progress, cancellationToken);
        }, cancellationToken);

    public Task<BatchResult> ConvertFilesAsync(IReadOnlyList<string> files, string outputFolder, IProgress<BatchProgress>? progress = null, CancellationToken cancellationToken = default)
    {
        var sources = files.ToArray();
        return Task.Run(() => ConvertFiles(sources, outputFolder, progress, cancellationToken), cancellationToken);
    }

    private static BatchResult ConvertFiles(string[] files, string outputFolder, IProgress<BatchProgress>? progress, CancellationToken cancellationToken)
    {
            Directory.CreateDirectory(outputFolder);
            var stamp = DateTime.Now.ToString("yyyyMMdd_HHmmss");
            var results = new List<ConversionResult>();
            var usedOutputs = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            for (var index = 0; index < files.Length; index++)
            {
                cancellationToken.ThrowIfCancellationRequested(); var source = files[index];
                progress?.Report(new(index, files.Length, Path.GetFileName(source), "讀取中") { Source = source });
                try
                {
                    var data = CsvReaderService.Read(source);
                    var output = Path.Combine(outputFolder, $"{Path.GetFileNameWithoutExtension(source)}_{stamp}.xlsx");
                    for (var suffix = 2; File.Exists(output) || !usedOutputs.Add(output); suffix++)
                        output = Path.Combine(outputFolder, $"{Path.GetFileNameWithoutExtension(source)}_{stamp}_{suffix}.xlsx");
                    var warnings = XlsxWriter.Write(data, output);
                    results.Add(new(source, output, true, data.Rows.Count, data.EncodingName, warnings, null) { Delimiter = data.Delimiter });
                    progress?.Report(new(index + 1, files.Length, Path.GetFileName(source), $"完成（{data.Rows.Count:N0} 列）") { Result = results[^1] });
                }
                catch (Exception ex) { results.Add(new(source, null, false, 0, null, [], ex.Message)); progress?.Report(new(index + 1, files.Length, Path.GetFileName(source), "失敗：" + ex.Message) { Result = results[^1] }); }
            }
            return new BatchResult(results.Count(x => x.Success), results.Count(x => !x.Success), results);
    }
}
