using CsvToFormattedXlsx.Core;
using Microsoft.UI.Xaml;
using Microsoft.UI.Xaml.Controls;
using System.Diagnostics;
using System.Runtime.InteropServices;
using Microsoft.UI.Windowing;
using Microsoft.UI.Xaml.Media;
using Windows.Storage.Pickers;
using WinRT.Interop;

namespace CsvToFormattedXlsx.App;

public sealed partial class MainWindow : Window
{
    private readonly List<Button> _folderButtons = [];
    private readonly TextBlock _detail = new();
    private readonly TextBlock _destinationPath = new() { FontSize = 13, TextTrimming = TextTrimming.CharacterEllipsis };
    private readonly Button _pickFiles = new() { Content = "選擇 CSV 檔案" };
    private readonly Button _pickFolder = new() { Content = "選擇資料夾" };
    private readonly InfoBar _notice = new() { IsClosable = true };
    private readonly Button _copy = new() { Content = "複製紀錄", Visibility = Visibility.Collapsed };
    private readonly StackPanel _fileRows = new() { Spacing = 3 };
    private readonly TextBlock _pageLabel = new();
    private readonly Button _previous = new() { Content = "上一頁" };
    private readonly Button _next = new() { Content = "下一頁" };
    private readonly List<string> _files = [];
    private readonly Dictionary<string, BatchProgress> _fileStates = new(StringComparer.OrdinalIgnoreCase);
    private readonly Button _refresh = new() { Content = "重新掃描" };
    private readonly StackPanel _resultTable = new() { Spacing = 6 };
    private readonly StackPanel _empty = new() { Spacing = 8, HorizontalAlignment = HorizontalAlignment.Center, VerticalAlignment = VerticalAlignment.Center };
    private StackPanel? _pager;
    private bool _folderMode = true;
    private int _page;
    private const int PageSize = 5;

    [DllImport("user32.dll")]
    private static extern uint GetDpiForWindow(nint hwnd);
    [DllImport("shell32.dll", CharSet = CharSet.Unicode)]
    private static extern nint ExtractIcon(nint instance, string file, uint index);
    private CancellationTokenSource? _cancellation;
    public MainWindow()
    {
        InitializeComponent();
        BuildUi();
        var root = Path.GetDirectoryName(Environment.ProcessPath) ?? AppContext.BaseDirectory;
        InputPathBox.Text = Path.Combine(root, "in");
        SetOutputPath(Path.Combine(root, "out"));
        LoadFiles();
        var scale = Math.Max(96u, GetDpiForWindow(WindowNative.GetWindowHandle(this))) / 96.0;
        AppWindow.Resize(new Windows.Graphics.SizeInt32((int)(940 * scale), (int)(700 * scale)));
        if (AppWindow.Presenter is OverlappedPresenter presenter)
        {
            presenter.IsResizable = false;
            presenter.IsMaximizable = false;
        }
        AppWindow.TitleBar.PreferredTheme = TitleBarTheme.Light;
        if (Environment.ProcessPath is { } executable)
        {
            var icon = ExtractIcon(0, executable, 0);
            if (icon != 0 && icon != 1)
                AppWindow.SetIcon(Microsoft.UI.Win32Interop.GetIconIdFromIcon(icon));
        }
    }

    private void BuildUi()
    {
        Title = "CSV to Formatted XLSX";
        SystemBackdrop = new MicaBackdrop();
        var page = new Grid { RequestedTheme = ElementTheme.Light };
        Content = page;
        page.AllowDrop = true;
        page.DragOver += (_, args) =>
        {
            if (_cancellation is null && args.DataView.Contains(Windows.ApplicationModel.DataTransfer.StandardDataFormats.StorageItems))
                args.AcceptedOperation = Windows.ApplicationModel.DataTransfer.DataPackageOperation.Copy;
        };
        page.Drop += DropFiles;
        page.Children.Add(RootPanel);
        RootPanel.Children.Clear();
        RootPanel.Margin = new Thickness(26, 18, 26, 18);
        RootPanel.Spacing = 10;

        var heading = new StackPanel { Orientation = Orientation.Horizontal, Spacing = 12 };
        var logo = new Image { Width = 44, Height = 44 };
        logo.Loaded += LoadLogo;
        heading.Children.Add(logo);
        var title = Label("CSV 轉 Excel", 27, true);
        title.VerticalAlignment = VerticalAlignment.Center;
        title.Text = "CSV 轉格式化 Excel 工作簿";
        var headingText = new StackPanel { Spacing = 2, VerticalAlignment = VerticalAlignment.Center };
        headingText.Children.Add(title);
        headingText.Children.Add(Label("自動辨識編碼與分隔符，保留條碼與識別碼的前導零。", 13, false));
        heading.Children.Add(headingText);
        RootPanel.Children.Add(heading);

        var workspace = AddCard();
        var top = new Grid { ColumnSpacing = 10 };
        top.ColumnDefinitions.Add(new ColumnDefinition());
        top.ColumnDefinitions.Add(new ColumnDefinition { Width = GridLength.Auto });
        var sources = new StackPanel { Orientation = Orientation.Horizontal, Spacing = 8 };
        _pickFiles.Click += ChooseFiles;
        _pickFolder.Click += ChooseInput_Click;
        _refresh.Click += (_, _) => LoadFiles();
        foreach (var button in new[] { _pickFiles, _pickFolder, _refresh })
        {
            sources.Children.Add(button);
            _folderButtons.Add(button);
        }
        top.Children.Add(sources);
        var clear = new Button { Content = "清空清單" };
        clear.Click += (_, _) =>
        {
            _folderMode = false;
            _files.Clear();
            _fileStates.Clear();
            _page = 0;
            _notice.IsOpen = false;
            _copy.Visibility = Visibility.Collapsed;
            SummaryText.Text = "尚未加入 CSV";
            _detail.Text = "";
            RenderFiles();
        };
        _folderButtons.Add(clear);
        Grid.SetColumn(clear, 1);
        top.Children.Add(clear);
        workspace.Children.Add(top);

        var dropText = new StackPanel { Spacing = 3 };
        dropText.Children.Add(Label("拖放 CSV 檔案到這裡，或點此選取檔案", 15, true));
        dropText.Children.Add(Label("支援 UTF-8、UTF-8 BOM、CP950，以及逗號、分號和 Tab 分隔。", 13, false));
        var drop = new Button
        {
            Content = dropText,
            HorizontalAlignment = HorizontalAlignment.Stretch,
            HorizontalContentAlignment = HorizontalAlignment.Center,
            Padding = new Thickness(12, 10, 12, 10),
            Background = Brush(245, 249, 255),
            BorderBrush = Brush(169, 200, 233)
        };
        drop.Click += ChooseFiles;
        _folderButtons.Add(drop);
        workspace.Children.Add(drop);

        var destination = new Grid { ColumnSpacing = 10 };
        destination.ColumnDefinitions.Add(new ColumnDefinition());
        destination.ColumnDefinitions.Add(new ColumnDefinition { Width = GridLength.Auto });
        var destinationText = new StackPanel { Spacing = 2 };
        destinationText.Children.Add(Label("儲存位置", 14, true));
        destinationText.VerticalAlignment = VerticalAlignment.Center;
        destinationText.Children.Add(_destinationPath);
        destination.Children.Add(destinationText);
        var changeOutput = new Button { Content = "更改位置", VerticalAlignment = VerticalAlignment.Center };
        changeOutput.Click += ChooseOutput_Click;
        _folderButtons.Add(changeOutput);
        var destinationActions = new StackPanel { Orientation = Orientation.Horizontal, Spacing = 8 };
        destinationActions.Children.Add(changeOutput);
        Grid.SetColumn(destinationActions, 1);
        destination.Children.Add(destinationActions);
        AddCard().Children.Add(destination);

        var queue = AddCard();
        queue.Children.Add(Label("待轉清單", 17, true));
        var body = new Grid { MinHeight = 82 };
        queue.Children.Add(body);
        _empty.Children.Add(Label("尚未加入 CSV 檔案", 15, false));
        body.Children.Add(_empty);
        body.Children.Add(_resultTable);
        _resultTable.Children.Add(FileRow(["檔名", "編碼", "分隔符", "狀態", "Excel 檔案"], true));
        _resultTable.Children.Add(_fileRows);
        var pager = new StackPanel { Orientation = Orientation.Horizontal, Spacing = 8 };
        _pager = pager;
        _previous.Click += (_, _) => { _page--; RenderFiles(); };
        _next.Click += (_, _) => { _page++; RenderFiles(); };
        _pageLabel.VerticalAlignment = VerticalAlignment.Center;
        pager.Children.Add(_previous);
        pager.Children.Add(_pageLabel);
        pager.Children.Add(_next);
        _resultTable.Children.Add(pager);

        var footer = new Grid { ColumnSpacing = 12 };
        footer.ColumnDefinitions.Add(new ColumnDefinition());
        footer.ColumnDefinitions.Add(new ColumnDefinition { Width = GridLength.Auto });
        var status = new StackPanel { Spacing = 4, VerticalAlignment = VerticalAlignment.Center };
        SummaryText.FontSize = 16;
        SummaryText.FontWeight = Microsoft.UI.Text.FontWeights.SemiBold;
        Microsoft.UI.Xaml.Automation.AutomationProperties.SetLiveSetting(SummaryText, Microsoft.UI.Xaml.Automation.Peers.AutomationLiveSetting.Polite);
        _detail.FontSize = 13;
        _detail.Foreground = Brush(76, 88, 84);
        _detail.TextTrimming = TextTrimming.CharacterEllipsis;
        ConversionProgress.Visibility = Visibility.Collapsed;
        status.Children.Add(SummaryText);
        status.Children.Add(ConversionProgress);
        status.Children.Add(_detail);
        footer.Children.Add(status);

        var actions = new StackPanel { Orientation = Orientation.Horizontal, Spacing = 8, VerticalAlignment = VerticalAlignment.Center };
        ConvertButton.Content = "轉成 Excel";
        Primary(ConvertButton);
        ConvertButton.Click += Convert_Click;
        OpenOutputButton.Content = "開啟儲存位置";
        OpenOutputButton.Click += OpenOutput_Click;
        CancelButton.Content = "取消";
        CancelButton.Visibility = Visibility.Collapsed;
        CancelButton.Click += Cancel_Click;
        _copy.Click += (_, _) =>
        {
            var data = new Windows.ApplicationModel.DataTransfer.DataPackage();
            data.SetText(LogBox.Text);
            Windows.ApplicationModel.DataTransfer.Clipboard.SetContent(data);
            _detail.Text = "已複製轉換紀錄";
        };
        actions.Children.Add(_copy);
        destinationActions.Children.Add(OpenOutputButton);
        actions.Children.Add(CancelButton);
        actions.Children.Add(ConvertButton);
        Grid.SetColumn(actions, 1);
        footer.Children.Add(actions);
        RootPanel.Children.Add(footer);
        RootPanel.Children.Add(_notice);
        foreach (var button in new[] { _pickFiles, _pickFolder, _refresh, clear, _previous, _next,
            changeOutput, OpenOutputButton, ConvertButton, CancelButton, _copy })
        {
            button.Width = 132;
            button.Height = 40;
            button.FontSize = 14;
            button.Padding = new Thickness(8, 0, 8, 0);
            button.HorizontalContentAlignment = HorizontalAlignment.Center;
            button.VerticalContentAlignment = VerticalAlignment.Center;
        }
    }

    private static void Primary(Button button)
    {
        button.Style = (Style)Application.Current.Resources["AccentButtonStyle"];
        button.Background = Brush(0, 103, 192);
        button.Foreground = Brush(255, 255, 255);
    }

    private static async void LoadLogo(object sender, RoutedEventArgs args)
    {
        var image = (Image)sender;
        image.Loaded -= LoadLogo;
        using var stream = typeof(MainWindow).Assembly.GetManifestResourceStream("CxLogo.png")!;
        var bitmap = new Microsoft.UI.Xaml.Media.Imaging.BitmapImage();
        await bitmap.SetSourceAsync(System.IO.WindowsRuntimeStreamExtensions.AsRandomAccessStream(stream));
        image.Source = bitmap;
    }

    private StackPanel AddCard()
    {
        var content = new StackPanel { Spacing = 8 };
        RootPanel.Children.Add(new Border
        {
            CornerRadius = new CornerRadius(8),
            Padding = new Thickness(16, 12, 16, 12),
            BorderThickness = new Thickness(1),
            BorderBrush = Brush(224, 224, 224),
            Background = Brush(255, 255, 255),
            Child = content
        });
        return content;
    }

    private Grid FileRow(string[] values, bool header = false, string? output = null)
    {
        var row = new Grid { ColumnSpacing = 8, Height = 27, Padding = new Thickness(6, 1, 6, 1) };
        if (header) row.Background = Brush(240, 244, 250);
        double[] widths = [2.2, 1, 0.85, 0.85, 1.7];
        for (var i = 0; i < widths.Length; i++)
        {
            row.ColumnDefinitions.Add(new ColumnDefinition { Width = new GridLength(widths[i], GridUnitType.Star) });
            var label = Label(values[i], 13, header);
            label.TextWrapping = TextWrapping.NoWrap;
            label.TextTrimming = TextTrimming.CharacterEllipsis;
            label.VerticalAlignment = VerticalAlignment.Center;
            if (i == 3 && !header)
                label.Foreground = values[i] switch { "完成" => Brush(0, 112, 70), "失敗" => Brush(171, 34, 45), _ => Brush(36, 87, 150) };
            FrameworkElement cell = label;
            if (i == 4 && output is not null)
            {
                var open = new HyperlinkButton { Content = label, Padding = new Thickness(0), HorizontalContentAlignment = HorizontalAlignment.Stretch };
                open.Click += (_, _) => { try { Process.Start(new ProcessStartInfo(output) { UseShellExecute = true }); } catch (Exception ex) { Append(ex.Message); } };
                cell = open;
            }
            ToolTipService.SetToolTip(cell, values[i]);
            Grid.SetColumn(cell, i);
            row.Children.Add(cell);
        }
        return row;
    }

    private void LoadFiles()
    {
        _folderMode = true;
        _files.Clear();
        _fileStates.Clear();
        _page = 0;
        try
        {
            if (Directory.Exists(InputPathBox.Text))
                _files.AddRange(ConversionService.DiscoverFiles(InputPathBox.Text));
        }
        catch (Exception ex) { Append(ex.Message); }
        SummaryText.Text = _files.Count == 0 ? "尚未加入 CSV" : $"{_files.Count} 個 CSV 可轉換";
        _detail.Text = $"來源：{Path.GetFileName(Path.TrimEndingDirectorySeparator(InputPathBox.Text))}";
        ToolTipService.SetToolTip(_detail, InputPathBox.Text);
        _copy.Visibility = Visibility.Collapsed;
        RenderFiles();
    }

    private void RenderFiles()
    {
        var pages = Math.Max(1, (_files.Count + PageSize - 1) / PageSize);
        _page = Math.Clamp(_page, 0, pages - 1);
        _fileRows.Children.Clear();
        var hasFiles = _files.Count > 0;
        _refresh.Visibility = _folderMode ? Visibility.Visible : Visibility.Collapsed;
        _empty.Visibility = hasFiles ? Visibility.Collapsed : Visibility.Visible;
        _resultTable.Visibility = hasFiles ? Visibility.Visible : Visibility.Collapsed;
        if (_pager is not null) _pager.Visibility = pages > 1 ? Visibility.Visible : Visibility.Collapsed;
        ConvertButton.IsEnabled = hasFiles && _cancellation is null;
        foreach (var name in _files.Skip(_page * PageSize).Take(PageSize))
        {
            _fileStates.TryGetValue(name, out var state);
            var result = state?.Result;
            var status = result is null ? state is null ? "等待中" : _cancellation?.IsCancellationRequested == true ? "已停止" : "處理中" : result.Success ? "完成" : "失敗";
            _fileRows.Children.Add(FileRow([Path.GetFileName(name), result?.Encoding?.ToUpperInvariant() ?? "—",
                result?.Delimiter switch { "," => "逗號", ";" => "分號", "\t" => "Tab", _ => "—" },
                status, Path.GetFileName(result?.Output) ?? "—"], output: result?.Output));
        }
        _pageLabel.Text = $"{_files.Count} 個檔案 · {_page + 1} / {pages}";
        _previous.IsEnabled = _page > 0;
        _next.IsEnabled = _page + 1 < pages;
    }

    private static SolidColorBrush Brush(byte r, byte g, byte b) =>
        new(Windows.UI.Color.FromArgb(255, r, g, b));

    private static TextBlock Label(string text, double size, bool strong) => new()
    {
        Text = text,
        FontSize = size,
        FontWeight = strong ? Microsoft.UI.Text.FontWeights.SemiBold : Microsoft.UI.Text.FontWeights.Normal,
        TextWrapping = TextWrapping.Wrap
    };

    private async void ChooseFiles(object sender, RoutedEventArgs e)
    {
        try
        {
            var picker = new FileOpenPicker();
            picker.FileTypeFilter.Add(".csv");
            InitializeWithWindow.Initialize(picker, WindowNative.GetWindowHandle(this));
            var files = await picker.PickMultipleFilesAsync();
            if (files.Count > 0 && _cancellation is null) SelectFiles(files.Select(file => file.Path));
        }
        catch (Exception ex) { Append(ex.Message); }
    }

    private async void DropFiles(object sender, DragEventArgs e)
    {
        if (_cancellation is not null || !e.DataView.Contains(Windows.ApplicationModel.DataTransfer.StandardDataFormats.StorageItems)) return;
        var deferral = e.GetDeferral();
        try
        {
            var items = await e.DataView.GetStorageItemsAsync();
            if (_cancellation is null) SelectFiles(items.OfType<Windows.Storage.StorageFile>().Select(file => file.Path));
        }
        catch (Exception ex) { Append(ex.Message); }
        finally { deferral.Complete(); }
    }

    private void SelectFiles(IEnumerable<string> paths)
    {
        var files = paths.Where(path => Path.GetExtension(path).Equals(".csv", StringComparison.OrdinalIgnoreCase))
            .Distinct(StringComparer.OrdinalIgnoreCase).ToArray();
        if (files.Length == 0)
        {
            _detail.Text = "請選擇或拖入 .csv 檔案";
            return;
        }

        _folderMode = false;
        _files.Clear();
        _files.AddRange(files);
        _fileStates.Clear();
        _page = 0;
        _copy.Visibility = Visibility.Collapsed;
        _notice.IsOpen = false;
        SummaryText.Text = $"{_files.Count} 個 CSV 可轉換";
        _detail.Text = "已加入選取的 CSV 檔案";
        ToolTipService.SetToolTip(_detail, null);
        RenderFiles();
    }

    private async void ChooseInput_Click(object sender, RoutedEventArgs e) { var path = await PickFolderAsync(); if (path is not null) { InputPathBox.Text = path; LoadFiles(); } }
    private async void ChooseOutput_Click(object sender, RoutedEventArgs e)
    {
        var path = await PickFolderAsync();
        if (path is not null) SetOutputPath(path);
    }

    private void SetOutputPath(string path)
    {
        OutputPathBox.Text = path;
        _destinationPath.Text = path;
        ToolTipService.SetToolTip(_destinationPath, path);
    }
    private async Task<string?> PickFolderAsync() { var picker = new FolderPicker(); picker.FileTypeFilter.Add("*"); InitializeWithWindow.Initialize(picker, WindowNative.GetWindowHandle(this)); return (await picker.PickSingleFolderAsync())?.Path; }

    private async void Convert_Click(object sender, RoutedEventArgs e)
    {
        if (_folderMode) LoadFiles();
        if (_files.Count == 0) return;
        _fileStates.Clear();
        _notice.IsOpen = false;
        _cancellation = new(); SetRunning(true); ConversionProgress.Value = 0; LogBox.Text = ""; _copy.Visibility = Visibility.Collapsed; _detail.Text = "正在讀取 CSV"; SummaryText.Text = "準備中";
        var progress = new Progress<BatchProgress>(p => { ConversionProgress.Maximum = Math.Max(1, p.Total); ConversionProgress.Value = p.Completed; var source = p.Result?.Source ?? p.Source; if (source is not null) _fileStates[source] = p;
            var success = _fileStates.Values.Count(x => x.Result?.Success == true);
            var failed = _fileStates.Values.Count(x => x.Result?.Success == false);
            SummaryText.Text = $"已處理 {p.Completed} / {p.Total}   ·   成功 {success}   ·   失敗 {failed}"; RenderFiles(); Append($"[{DateTime.Now:HH:mm:ss}] {p.FileName}：{p.Message}"); });
        try
        {
            var result = await new ConversionService().ConvertFilesAsync(_files, OutputPathBox.Text, progress, _cancellation.Token);
            SummaryText.Text = $"成功 {result.SuccessCount}，失敗 {result.FailureCount}";
            if (result.FailureCount > 0)
                ShowNotice("部分檔案未能轉換", "可查看清單中的失敗項目，或複製轉換紀錄。", InfoBarSeverity.Warning);
            if (result.Files.Count == 0) Append("找不到 CSV，請將檔案放入輸入資料夾。");
            foreach (var file in result.Files.Where(x => x.Warnings.Count > 0)) Append($"{Path.GetFileName(file.Source)}：{file.Warnings.Count} 則警告");
        }
        catch (OperationCanceledException) { Append("已取消轉換。"); SummaryText.Text = "已取消"; }
        catch (Exception ex)
        {
            Append("無法執行：" + ex.Message);
            SummaryText.Text = "發生錯誤";
            ShowNotice("無法開始轉換", "請確認儲存位置可寫入，或複製轉換紀錄查看原因。", InfoBarSeverity.Error);
        }
        finally { _cancellation.Dispose(); _cancellation = null; SetRunning(false); }
    }
    private void Cancel_Click(object sender, RoutedEventArgs e) => _cancellation?.Cancel();

    private void ShowNotice(string title, string message, InfoBarSeverity severity)
    {
        _notice.Title = title;
        _notice.Message = message;
        _notice.Severity = severity;
        _notice.IsOpen = true;
    }
    private void OpenOutput_Click(object sender, RoutedEventArgs e) { try { Directory.CreateDirectory(OutputPathBox.Text); Process.Start(new ProcessStartInfo(OutputPathBox.Text) { UseShellExecute = true }); } catch (Exception ex) { Append(ex.Message); } }
    private void SetRunning(bool running) { ConvertButton.IsEnabled = !running && _files.Count > 0; CancelButton.Visibility = running ? Visibility.Visible : Visibility.Collapsed; ConversionProgress.Visibility = running ? Visibility.Visible : Visibility.Collapsed; foreach (var button in _folderButtons) button.IsEnabled = !running; InputPathBox.IsEnabled = !running; OutputPathBox.IsEnabled = !running; }
    private void Append(string text)
    {
        _detail.Text = text;
        ToolTipService.SetToolTip(_detail, text);
        LogBox.Text += (LogBox.Text.Length == 0 ? "" : Environment.NewLine) + text;
        _copy.Visibility = Visibility.Visible;
    }
}
