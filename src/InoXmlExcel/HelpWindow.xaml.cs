using System.Windows;
using System.Windows.Controls;
using InoXmlExcel.Services;

namespace InoXmlExcel;

public partial class HelpWindow : Window
{
    public HelpWindow()
    {
        InitializeComponent();
        CurrentVersion.Text = "当前版本  " + HelpContent.Version;
        GuideTab.IsChecked = true;
    }

    private void SectionChanged(object sender, RoutedEventArgs e)
    {
        Topics.ItemsSource = sender == GuideTab ? HelpContent.Guide : HelpContent.Changes;
        Topics.SelectedIndex = 0;
        Topics.ScrollIntoView(Topics.SelectedItem);
    }

    private void TopicChanged(object sender, SelectionChangedEventArgs e) => Reader.ScrollToTop();
}
