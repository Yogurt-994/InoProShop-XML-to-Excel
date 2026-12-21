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
                if (e.Args.Length != 3 && (e.Args.Length != 5 || e.Args[3] != "--comments"))
                    throw new ArgumentException("用法：--convert input.xml output.xlsx [--comments comments.xls]");
                if (e.Args.Length == 5 && string.Equals(Path.GetFullPath(e.Args[2]), Path.GetFullPath(e.Args[4]), StringComparison.OrdinalIgnoreCase))
                    throw new ArgumentException("输出文件不能覆盖注释表。");
                var parsed = new InoSymbolParser().Parse(e.Args[1], e.Args.Length == 5 ? e.Args[4] : null);
                new ExcelExportService().Export(parsed, e.Args[2], new ExportOptions());
                var reportPath = e.Args[2] + ".comments.txt";
                if (e.Args.Length == 5)
                    File.WriteAllText(reportPath, parsed.CommentSummary + Environment.NewLine + string.Join(Environment.NewLine, parsed.Warnings));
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
