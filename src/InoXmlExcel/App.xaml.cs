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
                List<string> comments = [], duts = [];
                var output = Path.GetFullPath(e.Args[2]);
                for (var i = 3; i < e.Args.Length; i += 2)
                {
                    if (i + 1 >= e.Args.Length) throw new ArgumentException("缺少文件路径。");
                    if (e.Args[i] == "--comments") comments.Add(e.Args[i + 1]);
                    else if (e.Args[i] == "--dut") duts.Add(e.Args[i + 1]);
                    else throw new ArgumentException("用法：--convert input.xml output.xlsx [--comments comments.xls]... [--dut types.st]...");
                }
                var files = new ImportFiles(Path.GetFullPath(e.Args[1]), ImportFiles.Unique(comments), ImportFiles.Unique(duts));
                if (files.Contains(output) || files.Contains(output + ".comments.txt"))
                    throw new ArgumentException("输出文件不能覆盖输入文件。");
                var parsed = new InoSymbolParser().ParseMany(files.Xml, files.Comments, files.Duts);
                new ExcelExportService().Export(parsed, e.Args[2], new ExportOptions());
                var reportPath = e.Args[2] + ".comments.txt";
                if (comments.Count > 0 || duts.Count > 0 || parsed.AcceptedComments.Count + parsed.UnmatchedComments.Count > 0)
                {
                    var lines = new List<string>();
                    if (comments.Count > 0) lines.Add(parsed.CommentSummary);
                    if (parsed.DutChecks.Count > 0)
                    {
                        lines.Add("DUT 结构体：" + string.Join("、", parsed.DutChecks.Select(d => d.Structure).Distinct()));
                        lines.Add(parsed.DutSummary);
                    }
                    lines.Add($"未匹配 {parsed.UnmatchedComments.Count} 条，其中待确认 {parsed.UnmatchedComments.Count(n => n.CanAccept)} 条，DUT 已核对 {parsed.UnmatchedComments.Count(n => n.DutVerified)} 条。已确认 {parsed.AcceptedComments.Count} 条。");
                    File.WriteAllLines(reportPath, lines.Concat(parsed.Warnings));
                }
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
