using System.Xml;

namespace InoXmlExcel.Services;

internal sealed record ImportFiles(string Xml, string[] Comments, string[] Duts)
{
    internal static string[] Unique(IEnumerable<string> paths) => paths.Select(Path.GetFullPath)
        .Distinct(StringComparer.OrdinalIgnoreCase).ToArray();

    internal ImportFiles Append(IEnumerable<string> comments, IEnumerable<string> duts) =>
        new(Xml, Unique(Comments.Concat(comments)), Unique(Duts.Concat(duts)));

    internal ImportFiles Remove(string path) => new(Xml, Comments.Where(p => p != path).ToArray(), Duts.Where(p => p != path).ToArray());

    internal bool Contains(string path) => Comments.Concat(Duts).Append(Xml)
        .Contains(Path.GetFullPath(path), StringComparer.OrdinalIgnoreCase);

    internal static bool Supported(string path) => Path.GetExtension(path).ToLowerInvariant() is
        ".xls" or ".xlsx" or ".xml" or ".st" or ".txt" or ".dut";

    internal static ImportFiles FromDrop(string[] files, ImportFiles? current)
    {
        string? source = null;
        List<string> comments = [], duts = [];
        foreach (var path in Unique(files))
        {
            if (!Supported(path)) throw new InvalidDataException($"不支持的文件格式：{path}");
            switch (Path.GetExtension(path).ToLowerInvariant())
            {
                case ".xls" or ".xlsx":
                    if (DutSpreadsheet.LooksLikeDut(path)) duts.Add(path);
                    else comments.Add(path);
                    break;
                case ".xml":
                    using (var reader = XmlReader.Create(path, new XmlReaderSettings { DtdProcessing = DtdProcessing.Prohibit, XmlResolver = null }))
                    {
                        reader.MoveToContent();
                        if (!reader.LocalName.Equals("Symbolconfiguration", StringComparison.OrdinalIgnoreCase)) duts.Add(path);
                        else if (source != null) throw new InvalidDataException("一次只能导入一个符号配置 XML，可同时导入多个注释表和 DUT。");
                        else source = path;
                    }
                    break;
                default: duts.Add(path); break;
            }
        }
        if (source != null && !source.Equals(current?.Xml, StringComparison.OrdinalIgnoreCase))
            current = new(source, [], []);
        return current?.Append(comments, duts) ?? throw new InvalidDataException("请先选择或同时拖入一个符号配置 XML。");
    }

    internal static void ReadEach(IEnumerable<string> paths, Action<string> read)
    {
        foreach (var path in paths.Order(StringComparer.OrdinalIgnoreCase))
        {
            try { read(path); }
            catch (Exception ex) when (ex is not OutOfMemoryException)
            {
                throw new InvalidDataException($"无法导入 {path}\n{ex.Message}", ex);
            }
        }
    }
}
