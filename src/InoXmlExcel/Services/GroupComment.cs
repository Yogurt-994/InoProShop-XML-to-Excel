using System.Globalization;
using System.Text.Json;
using System.Text.RegularExpressions;
using System.Xml.Linq;

namespace InoXmlExcel.Services;

// A comment tree belongs to one variable instance, not to every instance of its PLC type.
internal sealed partial class GroupComment
{
    private Dictionary<string, GroupComment>? _children;
    internal string Text { get; private set; } = "";
    internal bool HasChildren => _children?.Count > 0;
    internal GroupComment? Child(string key) => _children?.GetValueOrDefault(key);

    internal IEnumerable<(string Path, string Comment)> Flatten(string path)
    {
        if (Text.Length > 0) yield return (path, Text);
        if (_children is null) yield break;
        foreach (var (key, child) in _children)
        {
            var childPath = key.StartsWith("[", StringComparison.Ordinal) ? path + key : path + "." + key;
            foreach (var item in child.Flatten(childPath))
                yield return item;
        }
    }

    internal static GroupComment? Read(XElement element, List<string> warnings)
    {
        foreach (var comment in element.Elements().Where(e => e.Name.LocalName == "Comment" && e.Attribute("index") == null))
        {
            var raw = comment.HasElements && comment.Elements().Any(e => e.Name.LocalName == "GrpComment")
                ? comment.Elements().First(e => e.Name.LocalName == "GrpComment").ToString(SaveOptions.DisableFormatting)
                : comment.Value.Trim();
            if (!IsGroup(raw)) continue;

            var result = new GroupComment();
            try
            {
                // An escaped GrpComment may contain literal '&' or '<' inside a quoted string.
                // Extract the language block without parsing its contents as another XML document.
                var blocks = LanguageBlock().Matches(raw).Cast<Match>()
                    .Where(m => SubMarker().Replace(m.Groups["body"].Value, "").Trim().Length > 0);
                var block = blocks.OrderByDescending(m => m.Groups["lang"].Value.ToLowerInvariant() switch
                {
                    "zh-cn" => 2, "zh" or "zh-hans" => 1, _ => 0
                }).FirstOrDefault();
                if (block == null)
                {
                    if (!LanguageBlock().IsMatch(raw)) throw new FormatException();
                    return result;
                }
                var parts = SubMarker().Split(block.Groups["body"].Value, 2);
                result.Text = InoSymbolParser.NormalizeComment(parts[0]);
                if (parts.Length < 2 || string.IsNullOrWhiteSpace(parts[1])) return result;

                // InoProShop uses unquoted names (including hexadecimal indices) and literal
                // tabs. Never rewrite keys or punctuation inside a quoted comment.
                var json = Tokens().Replace(parts[1], m => m.Value[0] == '"'
                    ? m.Value.Replace('\t', ' ').Replace('\r', ' ').Replace('\n', ' ')
                    : $"\"{m.Value}\"");
                using var doc = JsonDocument.Parse(json);
                var root = doc.RootElement;
                var keys = root.GetProperty("k").EnumerateArray().Select(x => x.GetString() ?? "").ToArray();
                result._children = Decode(root, keys)._children;
            }
            catch (Exception ex) when (ex is JsonException or InvalidOperationException or FormatException
                or KeyNotFoundException or OverflowException or RegexMatchTimeoutException)
            {
                var name = element.Attribute("iecname") ?? element.Attribute("name");
                warnings.Add($"变量 {name?.Value} 的分组注释格式异常，已跳过子注释。");
            }
            return result;
        }
        return null;
    }

    internal static bool IsGroup(string text) =>
        text.TrimStart().StartsWith("<GrpComment", StringComparison.OrdinalIgnoreCase);

    private static GroupComment Decode(JsonElement node, string[] keys)
    {
        var result = new GroupComment();
        if (node.ValueKind == JsonValueKind.String)
        {
            result.Text = InoSymbolParser.NormalizeComment(node.GetString());
            return result;
        }
        if (node.ValueKind == JsonValueKind.Null) return result;
        if (node.TryGetProperty("v", out var value))
            result.Text = InoSymbolParser.NormalizeComment(value.GetString());
        if (!node.TryGetProperty("s", out var children)) return result;

        string Key(string? index)
        {
            if (!int.TryParse(index, NumberStyles.HexNumber, CultureInfo.InvariantCulture, out var i)
                || (uint)i >= keys.Length) throw new FormatException();
            return keys[i];
        }

        var map = new Dictionary<string, GroupComment>(StringComparer.OrdinalIgnoreCase);
        if (children.ValueKind == JsonValueKind.Object)
        {
            foreach (var child in children.EnumerateObject())
                map[Key(child.Name)] = Decode(child.Value, keys);
        }
        else
        {
            // t references the array bounds in k. A bare integer in s counts empty
            // positions; it is neither a comment nor an absolute array index.
            var bounds = JsonSerializer.Deserialize<int[][]>(Key(node.GetProperty("t").GetString()));
            if (bounds is not { Length: > 0 } || bounds.Any(d => d is not { Length: 2 } || d[0] > d[1]))
                throw new FormatException();
            long offset = 0;
            var index = new int[bounds.Length];
            foreach (var child in children.EnumerateArray())
            {
                if (child.ValueKind == JsonValueKind.Number)
                {
                    var gap = child.GetInt32();
                    if (gap < 0) throw new FormatException();
                    offset = checked(offset + gap);
                    continue;
                }
                var remaining = offset++;
                for (int i = bounds.Length - 1; i >= 0; i--)
                {
                    var length = (long)bounds[i][1] - bounds[i][0] + 1;
                    index[i] = (int)(bounds[i][0] + remaining % length);
                    remaining /= length;
                }
                if (remaining != 0) break;
                map[$"[{string.Join(",", index)}]"] = Decode(child, keys);
            }
        }
        result._children = map;
        return result;
    }

    [GeneratedRegex(@"<GrpComment_(?<lang>[\w-]+)\b[^>]*>(?<body>.*?)</GrpComment_\k<lang>\s*>",
        RegexOptions.Singleline | RegexOptions.IgnoreCase, 1000)]
    private static partial Regex LanguageBlock();

    [GeneratedRegex(@"<Sub\b[^>]*/\s*>", RegexOptions.IgnoreCase)]
    private static partial Regex SubMarker();

    [GeneratedRegex(""" "(?:\\.|[^"\\])*" | \b[a-zA-Z0-9_]+(?=\s*:) """,
        RegexOptions.IgnorePatternWhitespace | RegexOptions.Singleline, 1000)]
    private static partial Regex Tokens();
}
