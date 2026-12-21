using System.Text;
using ExcelDataReader;
using InoXmlExcel.Models;

namespace InoXmlExcel.Services;

internal static class ElementComments
{
    private static readonly StringComparer Names = StringComparer.OrdinalIgnoreCase;

    // A blank value is not an instruction to clear an existing XML comment.
    private static Dictionary<string, string> Read(string path)
    {
        Encoding.RegisterProvider(CodePagesEncodingProvider.Instance);
        using var file = File.Open(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite);
        using var reader = ExcelReaderFactory.CreateReader(file);
        var entries = new Dictionary<string, string>(Names);
        var foundHeader = false;
        do
        {
            int name = -1, comment = -1;
            string Cell(int i) => reader.GetValue(i)?.ToString()?.Trim() ?? "";
            while (reader.Read())
            {
                if (name < 0 || comment < 0)
                {
                    name = comment = -1;
                    for (int i = 0; i < reader.FieldCount; i++)
                    {
                        switch (Cell(i).ToUpperInvariant())
                        {
                            case "名称" or "变量名" or "变量名称" or "完整路径" or "NAME": name = i; break;
                            case "注释" or "变量注释" or "COMMENT" or "COMMENTS": comment = i; break;
                        }
                    }
                    if (name >= 0 && comment >= 0) foundHeader = true;
                    continue;
                }
                var key = Normalize(Cell(name));
                var text = Cell(comment);
                if (key.Length == 0 || text.Length == 0) continue;
                if (!entries.TryAdd(key, text) && entries[key] != text)
                    entries[key] = ""; // Conflicting duplicate. Never choose by row order.
            }
        } while (reader.NextResult());

        if (!foundHeader)
            throw new InvalidDataException("未找到“名称”和“注释”列，请选择 InoProShop 导出的全局变量注释表。");
        return entries;
    }

    private static string Normalize(string path)
    {
        if (path.StartsWith("Application.", StringComparison.OrdinalIgnoreCase))
            path = path["Application.".Length..];
        return path.Replace(" ", "").Replace("\t", "").Replace("，", ",");
    }

    private sealed record Target(PlcSymbol Symbol, VariableRow Row);

    internal static void Apply(ParseResult data, string fileName)
    {
        var entries = Read(fileName);
        var targets = new Dictionary<string, Target?>(Names);
        void Consider(string key, PlcSymbol symbol, VariableRow row)
        {
            if (!entries.ContainsKey(key)) return;
            if (!targets.TryAdd(key, new Target(symbol, row)))
                targets[key] = null; // The same relative path exists in multiple GVLs.
        }

        // Retain only actual comment candidates, never the complete expanded tree.
        foreach (var symbol in data.Symbols)
        {
            if (entries.Count == 0) break;
            var prefix = Normalize(symbol.Group) + ".";
            foreach (var row in data.Tree.Rows(symbol))
            {
                var path = Normalize(row.Path);
                Consider(path, symbol, row);
                if (path.StartsWith(prefix, StringComparison.OrdinalIgnoreCase))
                    Consider(path[prefix.Length..], symbol, row);
            }
        }

        var matches = new Dictionary<string, string>(Names);
        foreach (var (key, target) in targets)
        {
            if (target == null || entries[key].Length == 0) continue;
            var row = target.Row;
            var fullKey = Normalize(row.Path);
            // A qualified entry wins over an unqualified one, even if it conflicts.
            if (!Names.Equals(key, fullKey) && entries.ContainsKey(fullKey)) continue;
            var text = entries[key];
            matches.Add(row.Path, text);
            var preview = target.Symbol with
            {
                Name = row.Name, FullPath = row.Path, IecType = row.Type,
                DirectAddress = row.Address, HasMapping = row.Address.Length > 0, Comment = text
            };
            data.MatchedComments.Add(preview);
            if (row.Depth == 1)
                data.Symbols[target.Symbol.Sequence - 1] = target.Symbol with { Comment = text };
        }

        data.Tree.ImportedComments = matches;
        data.HasComments |= matches.Count > 0;
        data.CommentSummary = $"已匹配 {matches.Count:N0} / {entries.Count:N0} 条注释";
        if (entries.Count == 0)
            data.CommentWarning = "注释表中没有非空注释。";
        else if (entries.Count > matches.Count)
            data.CommentWarning = $"有 {entries.Count - matches.Count:N0} 条注释未采用。请检查变量路径、全局变量表名和重复注释。";
        if (data.CommentWarning.Length > 0) data.Warnings.Add(data.CommentWarning);
    }
}
