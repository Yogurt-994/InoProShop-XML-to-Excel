using System.Collections.ObjectModel;
using System.Diagnostics;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using Microsoft.Win32;
using InoXmlExcel.Models;
using InoXmlExcel.Services;

namespace InoXmlExcel;

public partial class MainWindow : Window
{
    private readonly InoSymbolParser _parser = new();
    private readonly ExcelExportService _exporter = new();
    private ParseResult? _result;
    private string? _sourcePath;
    private string? _commentsPath;
    private string? _dutPath;
    private readonly ObservableCollection<PlcSymbol> _visibleSymbols = [];

    public MainWindow()
    {
        InitializeComponent();
        SymbolGrid.ItemsSource = _visibleSymbols;
        GroupFilter.Items.Add("全部变量表");
        GroupFilter.SelectedIndex = 0;
    }

    private void ChooseFile_Click(object sender, RoutedEventArgs e)
    {
        var dialog = new OpenFileDialog
        {
            Title = "选择 InoProShop 符号配置 XML",
            Filter = "XML 文件 (*.xml)|*.xml|所有文件 (*.*)|*.*",
            CheckFileExists = true,
            Multiselect = false
        };
        if (dialog.ShowDialog(this) == true)
            _ = LoadXmlAsync(dialog.FileName);
    }

    private void ChooseComments_Click(object sender, RoutedEventArgs e)
    {
        if (_sourcePath is null) return;
        var dialog = new OpenFileDialog
        {
            Title = "选择 InoProShop 全局变量注释表",
            InitialDirectory = Path.GetDirectoryName(_sourcePath),
            Filter = "Excel 注释表 (*.xls;*.xlsx)|*.xls;*.xlsx"
        };
        if (dialog.ShowDialog(this) == true)
            _ = LoadXmlAsync(_sourcePath, dialog.FileName, _dutPath);
    }

    private void ClearComments_Click(object sender, RoutedEventArgs e)
    {
        if (_sourcePath is not null) _ = LoadXmlAsync(_sourcePath, null, _dutPath);
    }

    private void ChooseDut_Click(object sender, RoutedEventArgs e)
    {
        if (_sourcePath == null) return;
        var dialog = new OpenFileDialog
        {
            Title = "选择同一工程的结构体定义",
            InitialDirectory = Path.GetDirectoryName(_sourcePath),
            Filter = "ST 文本或 PLCopen XML|*.st;*.txt;*.dut;*.xml"
        };
        if (dialog.ShowDialog(this) == true) _ = LoadXmlAsync(_sourcePath, _commentsPath, dialog.FileName);
    }

    private void ClearDut_Click(object sender, RoutedEventArgs e)
    {
        if (_sourcePath != null) _ = LoadXmlAsync(_sourcePath, _commentsPath);
    }

    private async Task LoadXmlAsync(string path, string? commentsPath = null, string? dutPath = null)
    {
        SetBusy(true, commentsPath is null ? "正在解析 XML、类型定义和变量映射..." : "正在按变量路径和数组下标匹配注释...");
        try
        {
            var parsed = await Task.Run(() => _parser.Parse(path, commentsPath, dutPath));
            _result = null;
            _commentsPath = commentsPath;
            _dutPath = dutPath;
            DutFileText.Visibility = ClearDutButton.Visibility = dutPath == null ? Visibility.Collapsed : Visibility.Visible;
            DutFileText.Text = Path.GetFileName(dutPath);
            DutFileText.ToolTip = dutPath;
            DutButton.Content = dutPath == null ? "导入 DUT（可选）" : "更换 DUT";
            var loaded = commentsPath is not null ? Visibility.Visible : Visibility.Collapsed;
            CommentsFileText.Visibility = ClearCommentsButton.Visibility = MatchPanel.Visibility = loaded;
            CommentsFileText.Text = Path.GetFileName(commentsPath);
            CommentsFileText.ToolTip = commentsPath;
            CommentsButton.Content = commentsPath is null ? "导入注释表（可选）" : "更换注释表";
            SearchBox.Clear();
            MappedOnlyCheck.IsChecked = false;
            UpdateReview(parsed);
            MatchedOnlyCheck.IsChecked = MatchedOnlyCheck.IsEnabled;
            _sourcePath = path;
            FileNameText.Text = Path.GetFileName(path);
            FileNameText.ToolTip = path;
            ProjectNameText.Text = string.IsNullOrWhiteSpace(parsed.Metadata.ProjectName) ? "未命名项目" : parsed.Metadata.ProjectName;
            ProjectMetaText.Text = $"{parsed.Metadata.DeviceName} / {parsed.Metadata.ApplicationName}\n{parsed.Metadata.Profile}";
            SymbolCountText.Text = parsed.Symbols.Count.ToString("N0");
            MappedCountText.Text = parsed.MappedSymbolCount.ToString("N0");
            ExpandedCountText.Text = parsed.LeafCount.ToString("N0");
            GroupCountText.Text = parsed.GroupCount.ToString("N0");

            GroupFilter.Items.Clear();
            GroupFilter.Items.Add("全部变量表");
            foreach (var group in parsed.Symbols.Select(x => x.Group).Distinct().OrderBy(x => x, StringComparer.CurrentCulture))
                GroupFilter.Items.Add(group);
            GroupFilter.SelectedIndex = 0;
            _result = parsed;
            ApplyFilter();
            var warningText = parsed.Warnings.Count == 0 ? string.Empty : $"，{parsed.Warnings.Count} 条解析提示";
            if (!parsed.HasComments) warningText += "，源文件缺少变量注释";
            StatusText.Text = $"解析完成：{parsed.Symbols.Count:N0} 个符号，{parsed.LeafCount:N0} 个展开变量{warningText}";
        }
        catch (Exception ex)
        {
            StatusText.Text = _result is null ? "导入失败" : "导入失败，仍显示上次成功导入的数据";
            MessageBox.Show(this, ex.Message, StatusText.Text, MessageBoxButton.OK, MessageBoxImage.Error);
        }
        finally
        {
            SetBusy(false);
        }
    }

    private async void Export_Click(object sender, RoutedEventArgs e)
    {
        if (_result is null || _sourcePath is null)
            return;

        var defaultName = Path.GetFileNameWithoutExtension(_sourcePath) + (LegacyCheck.IsChecked == true ? "_符号变量.xlsx" : "_上位机对接.xlsx");
        var dialog = new SaveFileDialog
        {
            Title = "导出 Excel 文件",
            Filter = "Excel 工作簿 (*.xlsx)|*.xlsx",
            FileName = defaultName,
            AddExtension = true,
            DefaultExt = ".xlsx",
            OverwritePrompt = true
        };
        if (dialog.ShowDialog(this) != true)
            return;

        if (string.Equals(dialog.FileName, _commentsPath, StringComparison.OrdinalIgnoreCase))
        {
            MessageBox.Show(this, "请另选文件名，以免覆盖注释表。", "导出 Excel");
            return;
        }
        SetBusy(true, "正在生成 Excel 工作簿...");
        try
        {
            var options = new ExportOptions(
                GroupSheetsCheck.IsChecked == true,
                ExpandedCheck.IsChecked == true,
                CollapseGroupsCheck.IsChecked == true,
                LegacyCheck.IsChecked == true);
            await Task.Run(() => _exporter.Export(_result, dialog.FileName, options));
            StatusText.Text = $"导出完成：{dialog.FileName}";
            var notice = _result.Warnings.Count == 0 ? "" : string.Join("\n", _result.Warnings.Take(3)) + "\n";
            var result = MessageBox.Show(this, notice + "Excel 文件已生成。是否打开所在文件夹？", "导出完成", MessageBoxButton.YesNo, MessageBoxImage.Information);
            if (result == MessageBoxResult.Yes)
                Process.Start(new ProcessStartInfo("explorer.exe", $"/select,\"{dialog.FileName}\"") { UseShellExecute = true });
        }
        catch (IOException ex)
        {
            StatusText.Text = "导出失败：文件可能正被 Excel 占用";
            MessageBox.Show(this, $"无法写入 Excel 文件。请关闭已打开的同名文件后重试。\n\n{ex.Message}", "导出失败", MessageBoxButton.OK, MessageBoxImage.Warning);
        }
        catch (Exception ex)
        {
            StatusText.Text = "导出失败";
            MessageBox.Show(this, ex.Message, "导出失败", MessageBoxButton.OK, MessageBoxImage.Error);
        }
        finally
        {
            SetBusy(false);
        }
    }

    private void Filter_Changed(object sender, EventArgs e) => ApplyFilter();

    private void Unmatched_Click(object sender, RoutedEventArgs e)
    {
        if (_result == null || new UnmatchedWindow(_result) { Owner = this }.ShowDialog() != true) return;
        UpdateReview(_result);
        MatchedOnlyCheck.IsChecked = MatchedOnlyCheck.IsEnabled;
        ApplyFilter();
        StatusText.Text = $"已确认 {_result.AcceptedComments.Count} 条别名，重新导出 Excel 即可应用。";
    }

    private void UpdateReview(ParseResult data)
    {
        var accepted = data.AcceptedComments.Count;
        var pending = data.UnmatchedComments.Count;
        UnmatchedButton.Visibility = pending + accepted > 0 ? Visibility.Visible : Visibility.Collapsed;
        UnmatchedButton.Content = $"未匹配注释 {pending:N0}  ·  已确认 {accepted:N0}";
        MatchedOnlyCheck.IsEnabled = data.MatchedComments.Count > 0;
        MatchPanel.Visibility = _commentsPath != null || accepted > 0 ? Visibility.Visible : Visibility.Collapsed;
        MatchSummary.Text = _commentsPath != null ? data.CommentSummary : $"已确认 {accepted:N0} 条 XML 别名";
        CommentNotice.Text = data.CommentWarning;
        if (!data.HasComments) CommentNotice.Text += "源文件缺少变量注释，可导入注释表，否则注释列留空。";
        if (_dutPath != null) CommentNotice.Text += $"DUT 核对到 {data.UnmatchedComments.Count(n => n.DutVerified)} 条未导出成员注释。";
        CommentNotice.Visibility = CommentNotice.Text.Length > 0 ? Visibility.Visible : Visibility.Collapsed;
    }

    private void ApplyFilter()
    {
        if (_result is null || SearchBox is null || GroupFilter is null || MappedOnlyCheck is null)
            return;
        var search = SearchBox.Text.Trim();
        var group = GroupFilter.SelectedItem as string;
        var mappedOnly = MappedOnlyCheck.IsChecked == true;
        var query = (MatchedOnlyCheck.IsChecked == true ? _result.MatchedComments : _result.Symbols).AsEnumerable();

        if (!string.IsNullOrWhiteSpace(group) && group != "全部变量表")
            query = query.Where(x => x.Group == group);
        if (mappedOnly)
            query = query.Where(x => x.HasMapping);
        if (!string.IsNullOrWhiteSpace(search))
        {
            query = query.Where(x =>
                x.Name.Contains(search, StringComparison.CurrentCultureIgnoreCase) ||
                x.FullPath.Contains(search, StringComparison.CurrentCultureIgnoreCase) ||
                x.IecType.Contains(search, StringComparison.CurrentCultureIgnoreCase) ||
                x.DirectAddress.Contains(search, StringComparison.OrdinalIgnoreCase) ||
                x.Comment.Contains(search, StringComparison.CurrentCultureIgnoreCase));
        }

        _visibleSymbols.Clear();
        foreach (var item in query)
            _visibleSymbols.Add(item);
    }

    private void Window_DragOver(object sender, DragEventArgs e)
    {
        e.Effects = TryGetFiles(e.Data, out _, out _) ? DragDropEffects.Copy : DragDropEffects.None;
        e.Handled = true;
    }

    private void Window_Drop(object sender, DragEventArgs e)
    {
        if (TryGetFiles(e.Data, out var xml, out var comments))
            _ = LoadXmlAsync(xml, comments, xml == _sourcePath && comments != null ? _dutPath : null);
    }

    private bool TryGetFiles(IDataObject data, out string xml, out string? comments)
    {
        xml = "";
        comments = null;
        if (data.GetData(DataFormats.FileDrop) is not string[] { Length: 1 or 2 } files) return false;
        foreach (var file in files)
        {
            switch (Path.GetExtension(file).ToLowerInvariant())
            {
                case ".xml" when xml.Length == 0: xml = file; break;
                case ".xls" or ".xlsx" when comments is null: comments = file; break;
                default: return false;
            }
        }
        if (xml.Length == 0) xml = _sourcePath ?? "";
        return xml.Length > 0;
    }

    private void SetBusy(bool busy, string? message = null)
    {
        AllowDrop = XmlButton.IsEnabled = !busy;
        DutButton.IsEnabled = ClearDutButton.IsEnabled = CommentsButton.IsEnabled = ClearCommentsButton.IsEnabled = ExportButton.IsEnabled = !busy && _result is not null;
        UnmatchedButton.IsEnabled = !busy;
        BusyProgress.Visibility = busy ? Visibility.Visible : Visibility.Collapsed;
        if (message is not null) StatusText.Text = message;
        Mouse.OverrideCursor = busy ? Cursors.Wait : null;
    }
}
