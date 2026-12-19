using System.Windows;
using InoXmlExcel.Models;
using InoXmlExcel.Services;

namespace InoXmlExcel;

public partial class App : Application
{
    protected override void OnStartup(StartupEventArgs e)
    {
        base.OnStartup(e);
        if (e.Args.Length >= 3 && e.Args[0].Equals("--convert", StringComparison.OrdinalIgnoreCase))
        {
            try
            {
                var parsed = new InoSymbolParser().Parse(e.Args[1]);
                new ExcelExportService().Export(parsed, e.Args[2], new ExportOptions());
                Shutdown(0);
            }
            catch (Exception ex)
            {
                File.WriteAllText(e.Args[2] + ".error.txt", ex.ToString());
                Shutdown(1);
            }
            return;
        }

        new MainWindow().Show();
    }
}
