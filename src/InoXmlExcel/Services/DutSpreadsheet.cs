using System.Text;
using ExcelDataReader;
using InoXmlExcel.Models;

namespace InoXmlExcel.Services;

// An InoProShop structure export describes one type per sheet, not a list of variable paths.
internal static class DutSpreadsheet
{
    private static readonly StringComparer Names = StringComparer.OrdinalIgnoreCase;
    internal sealed record Field(string Name, string Type, string Comment);
    internal sealed record Sheet(string Source, string Title, List<Field> Fields);
    private sealed record Header(int Name, int Type, int Comment);

    internal static bool IsExcel(string path) => Path.GetExtension(path).ToLowerInvariant() is ".xls" or ".xlsx";

    private static Header? FindHeader(IExcelDataReader reader)
    {
        while (reader.Read())
        {
            int name = -1, type = -1, comment = -1;
            for (int i = 0; i < reader.FieldCount; i++)
            {
                switch (reader.GetValue(i)?.ToString()?.Trim().Replace(" ", "").ToUpperInvariant())
                {
                    case "NAME" or "名称" or "成员名" or "变量名": name = i; break;
                    case "DATATYPE" or "数据类型" or "类型": type = i; break;
                    case "COMMENT" or "注释" or "变量注释": comment = i; break;
                }
            }
            if (name >= 0 && comment >= 0) return type >= 0 ? new(name, type, comment) : null;
            if (reader.Depth >= 31) break;
        }
        return null;
    }

    internal static bool LooksLikeDut(string path)
    {
        if (!File.Exists(path)) return false;
        Encoding.RegisterProvider(CodePagesEncodingProvider.Instance);
        using var stream = File.Open(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite);
        using var reader = ExcelReaderFactory.CreateReader(stream);
        do { if (FindHeader(reader) != null) return true; } while (reader.NextResult());
        return false;
    }

    internal static IEnumerable<Sheet> Read(string path)
    {
        Encoding.RegisterProvider(CodePagesEncodingProvider.Instance);
        using var stream = File.Open(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite);
        using var reader = ExcelReaderFactory.CreateReader(stream);
        var found = false;
        do
        {
            var header = FindHeader(reader);
            if (header == null) continue;
            found = true;
            string Cell(int i) => reader.GetValue(i)?.ToString()?.Trim() ?? "";
            var fields = new List<Field>();
            while (reader.Read())
            {
                var name = Cell(header.Name);
                var type = Cell(header.Type);
                if (name.Length == 0 || type.Length == 0) continue;
                // DocuComment may repeat a different member's GrpComment across many rows.
                var text = Cell(header.Comment);
                fields.Add(new(name, type, GroupComment.IsGroup(text) ? "" : text));
            }
            if (fields.Count > 0) yield return new(Path.GetFileName(path) + " / " + reader.Name, reader.Name, fields);
        } while (reader.NextResult());
        if (!found) throw new InvalidDataException("DUT 表需要 Name、DataType 和 Comment 三列。全局变量注释表请使用“导入注释表”。");
    }

    internal static bool SameType(string a, string b) => Names.Equals(
        string.Concat(a.Where(c => !char.IsWhiteSpace(c))), string.Concat(b.Where(c => !char.IsWhiteSpace(c))));

    internal static PlcTypeDefinition Identify(Sheet sheet, string path, ParseResult data, IReadOnlyDictionary<string, string> typeNames)
    {
        var fields = sheet.Fields.ToLookup(f => f.Name, Names);
        var types = data.Types.Where(t => t.Members.Count > 0 && t.IecName.Length > 0 &&
            !Names.Equals(t.TypeClass, "Enum") && !Names.Equals(t.PouClass, "FUNCTION_BLOCK"));
        var scores = types.Select(t => new
        {
            Type = t,
            Hits = t.Members.Count(m => fields[m.Name].Any(f => SameType(f.Type, typeNames.GetValueOrDefault(m.TypeName, ""))))
        }).OrderByDescending(t => t.Hits).ToList();
        // A sheet name is more specific than the file name of a multi-sheet workbook.
        foreach (var hint in new[] { sheet.Title, Path.GetFileNameWithoutExtension(path) })
        {
            var named = scores.Where(s => Names.Equals(s.Type.IecName, hint)).ToArray();
            if (named.Length == 0) continue;
            if (named.Length == 1 && named[0].Hits > 0) return named[0].Type;
            throw new InvalidDataException($"{sheet.Source} 与 {hint} 的成员或类型不符，请核对工程版本。");
        }
        // Generic names such as Sheet1 are common. Require full coverage of a unique strongest
        // XML structure. The PLC may have exported only a subset of its declared members.
        var best = scores.FirstOrDefault();
        if (best != null && best.Hits >= 2 && best.Hits == best.Type.Members.Count &&
            (scores.Count == 1 || best.Hits > scores[1].Hits) &&
            scores.Count(s => Names.Equals(s.Type.IecName, best.Type.IecName)) == 1)
            return best.Type;
        var candidates = string.Join("、", scores.Where(s => s.Hits > 0).Take(4).Select(s => s.Type.IecName));
        throw new InvalidDataException($"无法唯一确定 {sheet.Source} 对应的结构体。请把工作表名或文件名改为 XML 中的结构体名后重新导入。" +
            (candidates.Length > 0 ? $"可核对 {candidates}。" : ""));
    }
}
