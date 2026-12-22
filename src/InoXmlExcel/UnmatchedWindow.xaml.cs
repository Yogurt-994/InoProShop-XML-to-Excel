using System.Windows;
using InoXmlExcel.Models;
using InoXmlExcel.Services;

namespace InoXmlExcel;

public partial class UnmatchedWindow : Window
{
    private sealed record ReviewRow(UnmatchedComment Item, bool Accepted)
    {
        public string State => Accepted ? "已确认" : Item.Status;
    }

    private readonly ParseResult _result;
    private readonly HashSet<UnmatchedComment> _selected;
    private readonly UnmatchedComment[] _all;

    public UnmatchedWindow(ParseResult result)
    {
        _result = result;
        _selected = result.AcceptedComments.ToHashSet();
        _all = result.UnmatchedComments.Concat(result.AcceptedComments).OrderByDescending(n => n.CanAccept).ToArray();
        InitializeComponent();
        StateFilter.SelectedIndex = 0;
    }

    private void Filter_Changed(object sender, EventArgs e) => Refresh();

    private void Refresh(UnmatchedComment? current = null)
    {
        if (ReviewGrid == null) return;
        var text = Query.Text.Trim();
        var status = (StateFilter.SelectedItem as System.Windows.Controls.ComboBoxItem)?.Content as string;
        var rows = _all.Select(n => new ReviewRow(n, _selected.Contains(n)))
            .Where(r => StateFilter.SelectedIndex <= 0 || r.State == status)
            .Where(r => text.Length == 0 || r.Item.Cells.Any(s => s.Contains(text, StringComparison.OrdinalIgnoreCase))).ToList();
        ReviewGrid.ItemsSource = rows;
        EmptyText.Visibility = rows.Count == 0 ? Visibility.Visible : Visibility.Collapsed;
        SummaryText.Text = $"未匹配 {_all.Length - _selected.Count:N0} 条    待确认 {_all.Count(n => n.CanAccept) - _selected.Count:N0} 条    已确认 {_selected.Count:N0} 条    当前显示 {rows.Count:N0} 条";
        var selected = rows.FirstOrDefault(r => r.Item == current) ?? rows.FirstOrDefault();
        ReviewGrid.SelectedItem = selected;
        if (selected != null) ReviewGrid.ScrollIntoView(selected);
        UpdateDetails();
    }

    private void Selection_Changed(object sender, EventArgs e) => UpdateDetails();

    private void UpdateDetails()
    {
        var row = ReviewGrid.SelectedItem as ReviewRow;
        ToggleButton.IsEnabled = row?.Item.CanAccept == true;
        ToggleButton.Content = row?.Accepted == true ? "撤销确认" : "确认匹配";
        Detail.Text = row == null ? "请选择一条记录。" :
            $"{row.Item.Source}    {row.Item.SourcePath}    {row.Item.Comment}\n" +
            (row.Item.CandidatePath.Length > 0 ? $"→ {row.Item.CandidatePath}    {row.Item.TargetType}    {row.Item.Address}\n" : "") +
            (row.Accepted ? "已确认此别名，可撤销。" : $"{row.Item.Reason}。{row.Item.Action}");
    }

    private void Toggle_Click(object sender, RoutedEventArgs e)
    {
        if (ReviewGrid.SelectedItem is not ReviewRow row || !row.Item.CanAccept) return;
        if (!_selected.Add(row.Item)) _selected.Remove(row.Item);
        Refresh(row.Item);
    }

    private void Save_Click(object sender, RoutedEventArgs e)
    {
        try
        {
            AliasStore.Save(_result, _selected);
            DialogResult = true;
        }
        catch (Exception ex)
        {
            MessageBox.Show(this, ex.Message, "保存别名失败", MessageBoxButton.OK, MessageBoxImage.Error);
        }
    }
}
