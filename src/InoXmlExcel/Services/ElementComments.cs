using System.Text;
using ExcelDataReader;
using InoXmlExcel.Models;

namespace InoXmlExcel.Services;

internal static class ElementComments
{
    private static readonly StringComparer Names = StringComparer.OrdinalIgnoreCase;
    // A blank value is not an instruction to clear an existing XML comment.
    private sealed class Entry
    {
        public HashSet<string> Texts { get; } = new(StringComparer.Ordinal);
        public HashSet<string> Files { get; } = new(Names);
    }

    private static void Read(string path, Dictionary<string, Entry> entries)
    {
        if (DutSpreadsheet.LooksLikeDut(path))
            throw new InvalidDataException("检测到结构体成员表，请使用“导入 DUT”或 --dut 导入。");
        Encoding.RegisterProvider(CodePagesEncodingProvider.Instance);
        using var file = File.Open(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite);
        using var reader = ExcelReaderFactory.CreateReader(file);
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
                if (!entries.TryGetValue(key, out var entry)) entries[key] = entry = new();
                entry.Texts.Add(text);
                entry.Files.Add(path);
            }
        } while (reader.NextResult());

        if (!foundHeader)
            throw new InvalidDataException("未找到“名称”和“注释”列，请选择 InoProShop 导出的全局变量注释表。");
    }

    internal static string Normalize(string path)
    {
        if (path.StartsWith("Application.", StringComparison.OrdinalIgnoreCase))
            path = path["Application.".Length..];
        return path.Replace(" ", "").Replace("\t", "").Replace("，", ",");
    }

    private sealed record Target(PlcSymbol Symbol, VariableRow Row);

    internal static void Apply(ParseResult data, string[] fileNames)
    {
        var entries = new Dictionary<string, Entry>(Names);
        ImportFiles.ReadEach(fileNames, path => Read(path, entries));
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
            if (target == null || entries[key].Texts.Count != 1) continue;
            var fullKey = Normalize(target.Row.Path);
            // A qualified entry wins over an unqualified one, even if it conflicts.
            if (!Names.Equals(key, fullKey) && entries.ContainsKey(fullKey)) continue;
            Match(key, target, entries[key].Texts.Single());
        }

        foreach (var (key, entry) in entries)
        {
            if (matchedEntries.Contains(key)) continue;
            var reason = entry.Texts.Count > 1 ? "同一路径有不同注释" :
                !targets.TryGetValue(key, out var target) ? "" :
                target == null ? "路径对应多个变量" : "已优先采用完整路径";
            var paths = entry.Files.Order(Names).ToArray();
            var names = paths.Select(Path.GetFileName).ToArray();
            var source = string.Join("、", names.Distinct(Names).Count() == paths.Length ? names : paths);
            data.UnmatchedComments.Add(new(key, string.Join(" / ", entry.Texts.Order(StringComparer.Ordinal)), reason, false)
            {
                Source = source, SourceFiles = string.Join("|", paths).ToUpperInvariant()
            });
        }

        data.Tree.ImportedComments = matches;
        data.HasExternalFiles = true;
        data.ExternalCount = entries.Count;
        data.ExternalMatched = matches.Count;
        data.RefreshWarning();
    }
}
