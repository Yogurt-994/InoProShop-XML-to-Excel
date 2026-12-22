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
    private ImportFiles? _files;
    private readonly ObservableCollection<PlcSymbol> _visibleSymbols = [];

    public MainWindow()
    {
        InitializeComponent();
        SymbolGrid.ItemsSource = _visibleSymbols;
        GroupFilter.Items.Add("全部变量表");
        GroupFilter.SelectedIndex = 0;
    }

    private void ShowHelp(object sender, ExecutedRoutedEventArgs e) =>
        new HelpWindow { Owner = this }.ShowDialog();

    private void Minimize_Click(object sender, RoutedEventArgs e) => SystemCommands.MinimizeWindow(this);

    private void ToggleMaximize_Click(object sender, RoutedEventArgs e)
    {
        if (WindowState == WindowState.Maximized) SystemCommands.RestoreWindow(this);
        else SystemCommands.MaximizeWindow(this);
    }

    private void Close_Click(object sender, RoutedEventArgs e) => SystemCommands.CloseWindow(this);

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
            _ = LoadXmlAsync(new(dialog.FileName, [], []));
    }

    private void ChooseComments_Click(object sender, RoutedEventArgs e) => ChooseFiles(true);
    private void ChooseDut_Click(object sender, RoutedEventArgs e) => ChooseFiles(false);

    private void ChooseFiles(bool comments)
    {
        if (_files == null) return;
        var dialog = new OpenFileDialog
        {
            Title = comments ? "添加全局变量注释表（可多选）" : "添加同一工程的 DUT 定义（可多选）",
            InitialDirectory = Path.GetDirectoryName(_files.Xml),
            Filter = comments ? "Excel 注释表 (*.xls;*.xlsx)|*.xls;*.xlsx" : "DUT 结构体表、ST 或 PLCopen XML|*.xls;*.xlsx;*.st;*.txt;*.dut;*.xml|Excel 结构体表|*.xls;*.xlsx",
            Multiselect = true
        };
        if (dialog.ShowDialog(this) == true)
            _ = LoadXmlAsync(comments ? _files.Append(dialog.FileNames, []) : _files.Append([], dialog.FileNames));
    }

    private void ClearComments_Click(object sender, RoutedEventArgs e)
    {
        if (_files != null) _ = LoadXmlAsync(_files with { Comments = [] });
    }

    private void ClearDut_Click(object sender, RoutedEventArgs e)
    {
        if (_files != null) _ = LoadXmlAsync(_files with { Duts = [] });
    }

    private void RemoveFile_Click(object sender, RoutedEventArgs e)
    {
        if (_files != null && sender is Button { Tag: string path }) _ = LoadXmlAsync(_files.Remove(path));
    }

    private static void ShowFiles(ItemsControl list, Button add, Button clear, string label, string[] files)
    {
        list.ItemsSource = files.Select(path => new { Path = path, Name = Path.GetFileName(path) }).ToList();
        clear.Visibility = files.Length == 0 ? Visibility.Collapsed : Visibility.Visible;
        add.Content = files.Length == 0 ? $"导入{label}（多选）" : $"追加{label}（{files.Length}）";
    }

    private async Task LoadXmlAsync(ImportFiles files)
    {
        var path = files.Xml;
        SetBusy(true, $"正在解析 XML、{files.Comments.Length} 份注释表和 {files.Duts.Length} 份 DUT…");
        try
        {
            var parsed = await Task.Run(() => _parser.ParseMany(path, files.Comments, files.Duts));
            _result = null;
            _files = files;
            ShowFiles(CommentFiles, CommentsButton, ClearCommentsButton, "注释表", files.Comments);
            ShowFiles(DutFiles, DutButton, ClearDutButton, " DUT", files.Duts);
            SearchBox.Clear();
            MappedOnlyCheck.IsChecked = false;
            UpdateReview(parsed);
            MatchedOnlyCheck.IsChecked = MatchedOnlyCheck.IsEnabled;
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
        if (_result is null || _files is null)
            return;

        var defaultName = Path.GetFileNameWithoutExtension(_files.Xml) + (LegacyCheck.IsChecked == true ? "_符号变量.xlsx" : "_上位机对接.xlsx");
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

        if (_files.Contains(dialog.FileName))
        {
            MessageBox.Show(this, "请另选文件名，以免覆盖输入文件。", "导出 Excel");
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
        MatchPanel.Visibility = _files?.Comments.Length > 0 || accepted > 0 || data.DutChecks.Count > 0 ? Visibility.Visible : Visibility.Collapsed;
        MatchSummary.Text = _files?.Comments.Length > 0 ? data.CommentSummary : data.DutChecks.Count > 0
            ? $"DUT 结构体：{string.Join("、", data.DutChecks.Select(d => d.Structure).Distinct())}" : $"已确认 {accepted:N0} 条 XML 别名";
        CommentNotice.Text = data.CommentWarning;
        if (!data.HasComments) CommentNotice.Text += "源文件缺少变量注释，可导入注释表，否则注释列留空。";
        if (data.DutChecks.Count > 0) CommentNotice.Text += data.DutSummary + "详见“DUT 注释核对”表。";
        else if (_files?.Duts.Length > 0) CommentNotice.Text += $"DUT 核对到 {data.UnmatchedComments.Count(n => n.DutVerified)} 条未导出成员注释。";
        if (data.DutConflicts.Count > 0) CommentNotice.Text += $"有 {data.DutConflicts.Count} 个 DUT 成员定义冲突，悬停查看详情。";
        if (data.SkippedDuts.Count > 0) CommentNotice.Text += $"已跳过 {data.SkippedDuts.Count} 份无结构体成员的 DUT，悬停查看详情。";
        CommentNotice.ToolTip = data.DutConflicts.Count + data.SkippedDuts.Count == 0 ? null :
            string.Join("\n", data.DutConflicts.Concat(data.SkippedDuts));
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
        e.Effects = e.Data.GetData(DataFormats.FileDrop) is string[] { Length: > 0 } files && files.All(ImportFiles.Supported)
            ? DragDropEffects.Copy : DragDropEffects.None;
        e.Handled = true;
    }

    private async void Window_Drop(object sender, DragEventArgs e)
    {
        if (e.Data.GetData(DataFormats.FileDrop) is not string[] { Length: > 0 } paths) return;
        e.Handled = true;
        SetBusy(true, "正在识别符号 XML、注释表和 DUT…");
        try
        {
            var files = await Task.Run(() => ImportFiles.FromDrop(paths, _files));
            await LoadXmlAsync(files);
        }
        catch (Exception ex)
        {
            SetBusy(false, "未导入拖入的文件，请检查文件类型。");
            MessageBox.Show(this, ex.Message, "导入失败", MessageBoxButton.OK, MessageBoxImage.Error);
        }
    }

    private void SetBusy(bool busy, string? message = null)
    {
        AllowDrop = XmlButton.IsEnabled = !busy;
        DutButton.IsEnabled = ClearDutButton.IsEnabled = CommentsButton.IsEnabled = ClearCommentsButton.IsEnabled = ExportButton.IsEnabled = !busy && _result is not null;
        CommentFiles.IsEnabled = DutFiles.IsEnabled = UnmatchedButton.IsEnabled = !busy;
        BusyProgress.Visibility = busy ? Visibility.Visible : Visibility.Collapsed;
        if (message is not null) StatusText.Text = message;
        Mouse.OverrideCursor = busy ? Cursors.Wait : null;
    }
}
