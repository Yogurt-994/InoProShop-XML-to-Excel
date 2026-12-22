using System.Text;
using ExcelDataReader;
using InoXmlExcel.Models;

namespace InoXmlExcel.Services;

internal static class ElementComments
{
    private static readonly StringComparer Names = StringComparer.OrdinalIgnoreCase;
    // A blank value is not an instruction to clear an existing XML comment.
    private static Dictionary<string, string> Read(string path, Dictionary<string, HashSet<string>> conflicts)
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
                {
                    if (!conflicts.TryGetValue(key, out var variants))
                        conflicts[key] = variants = [entries[key]];
                    variants.Add(text);
                    entries[key] = "";
                }
            }
        } while (reader.NextResult());

        if (!foundHeader)
            throw new InvalidDataException("未找到“名称”和“注释”列，请选择 InoProShop 导出的全局变量注释表。");
        return entries;
    }

    internal static string Normalize(string path)
    {
        if (path.StartsWith("Application.", StringComparison.OrdinalIgnoreCase))
            path = path["Application.".Length..];
        return path.Replace(" ", "").Replace("\t", "").Replace("，", ",");
    }

    private sealed record Target(PlcSymbol Symbol, VariableRow Row);

    internal static void Apply(ParseResult data, string fileName)
    {
        var conflicts = new Dictionary<string, HashSet<string>>(Names);
        var entries = Read(fileName, conflicts);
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
        var matchedEntries = new HashSet<string>(Names);
        void Match(string entryKey, Target target, string text)
        {
            var row = target.Row;
            matches[row.Path] = text;
            matchedEntries.Add(entryKey);
            var preview = target.Symbol with
            {
                Name = row.Name, FullPath = row.Path, IecType = row.Type,
                DirectAddress = row.Address, HasMapping = row.Address.Length > 0, Comment = text
            };
            data.MatchedComments.Add(preview);
            if (row.Depth == 1)
                data.Symbols[target.Symbol.Sequence - 1] = target.Symbol with { Comment = text };
        }

        foreach (var (key, target) in targets)
        {
            if (target == null || entries[key].Length == 0) continue;
            var fullKey = Normalize(target.Row.Path);
            // A qualified entry wins over an unqualified one, even if it conflicts.
            if (!Names.Equals(key, fullKey) && entries.ContainsKey(fullKey)) continue;
            Match(key, target, entries[key]);
        }

        foreach (var (key, text) in entries)
        {
            if (matchedEntries.Contains(key)) continue;
            var reason = conflicts.ContainsKey(key) ? "同一路径有不同注释" :
                !targets.TryGetValue(key, out var target) ? "" :
                target == null ? "路径对应多个变量" : "已优先采用完整路径";
            var note = conflicts.TryGetValue(key, out var variants) ? string.Join(" / ", variants) : text;
            data.UnmatchedComments.Add(new(key, note, reason, false));
        }

        data.Tree.ImportedComments = matches;
        data.ExternalFile = Path.GetFullPath(fileName).ToUpperInvariant();
        data.ExternalCount = entries.Count;
        data.ExternalMatched = matches.Count;
        data.RefreshWarning();
    }
}
