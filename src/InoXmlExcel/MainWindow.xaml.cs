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

    private async Task LoadXmlAsync(string path)
    {
        SetBusy(true, "正在解析 XML、类型定义和变量映射...");
        try
        {
            var parsed = await Task.Run(() => _parser.Parse(path));
            _result = parsed;
            _sourcePath = path;
            FileNameText.Text = Path.GetFileName(path);
            FileNameText.ToolTip = path;
            ProjectNameText.Text = string.IsNullOrWhiteSpace(parsed.Metadata.ProjectName) ? "未命名项目" : parsed.Metadata.ProjectName;
            ProjectMetaText.Text = $"{parsed.Metadata.DeviceName} / {parsed.Metadata.ApplicationName}\n{parsed.Metadata.Profile}";
            SymbolCountText.Text = parsed.Symbols.Count.ToString("N0");
            MappedCountText.Text = parsed.MappedSymbolCount.ToString("N0");
            ExpandedCountText.Text = parsed.ExpandedVariables.Count.ToString("N0");
            GroupCountText.Text = parsed.GroupCount.ToString("N0");

            GroupFilter.Items.Clear();
            GroupFilter.Items.Add("全部变量表");
            foreach (var group in parsed.Symbols.Select(x => x.Group).Distinct().OrderBy(x => x, StringComparer.CurrentCulture))
                GroupFilter.Items.Add(group);
            GroupFilter.SelectedIndex = 0;
            ApplyFilter();
            ExportButton.IsEnabled = true;
            var warningText = parsed.Warnings.Count == 0 ? string.Empty : $"，{parsed.Warnings.Count} 条解析提示";
            StatusText.Text = $"解析完成：{parsed.Symbols.Count:N0} 个符号，{parsed.ExpandedVariables.Count:N0} 个展开变量{warningText}";
        }
        catch (Exception ex)
        {
            _result = null;
            _sourcePath = null;
            ExportButton.IsEnabled = false;
            StatusText.Text = "解析失败";
            MessageBox.Show(this, ex.Message, "无法解析 XML", MessageBoxButton.OK, MessageBoxImage.Error);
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

        var defaultName = Path.GetFileNameWithoutExtension(_sourcePath) + "_符号变量.xlsx";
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

        SetBusy(true, "正在生成 Excel 工作簿...");
        ExportButton.IsEnabled = false;
        try
        {
            var options = new ExportOptions(
                GroupSheetsCheck.IsChecked == true,
                ExpandedCheck.IsChecked == true,
                CollapseGroupsCheck.IsChecked == true);
            await Task.Run(() => _exporter.Export(_result, dialog.FileName, options));
            StatusText.Text = $"导出完成：{dialog.FileName}";
            var result = MessageBox.Show(this, "Excel 文件已生成。是否打开所在文件夹？", "导出完成", MessageBoxButton.YesNo, MessageBoxImage.Information);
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
            ExportButton.IsEnabled = _result is not null;
        }
    }

    private void Filter_Changed(object sender, EventArgs e) => ApplyFilter();

    private void ApplyFilter()
    {
        if (_result is null || SearchBox is null || GroupFilter is null || MappedOnlyCheck is null)
            return;
        var search = SearchBox.Text.Trim();
        var group = GroupFilter.SelectedItem as string;
        var mappedOnly = MappedOnlyCheck.IsChecked == true;
        var query = _result.Symbols.AsEnumerable();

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
        e.Effects = HasSingleXml(e.Data) ? DragDropEffects.Copy : DragDropEffects.None;
        e.Handled = true;
    }

    private void Window_Drop(object sender, DragEventArgs e)
    {
        if (!HasSingleXml(e.Data))
            return;
        var files = (string[])e.Data.GetData(DataFormats.FileDrop)!;
        _ = LoadXmlAsync(files[0]);
    }

    private static bool HasSingleXml(IDataObject data)
    {
        if (!data.GetDataPresent(DataFormats.FileDrop)) return false;
        var files = data.GetData(DataFormats.FileDrop) as string[];
        return files is { Length: 1 } && string.Equals(Path.GetExtension(files[0]), ".xml", StringComparison.OrdinalIgnoreCase);
    }

    private void SetBusy(bool busy, string? message = null)
    {
        BusyProgress.Visibility = busy ? Visibility.Visible : Visibility.Collapsed;
        if (message is not null) StatusText.Text = message;
        Mouse.OverrideCursor = busy ? Cursors.Wait : null;
    }
}
