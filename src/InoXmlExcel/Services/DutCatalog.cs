using System.Text;
using System.Text.RegularExpressions;
using System.Xml;
using System.Xml.Linq;
using InoXmlExcel.Models;

namespace InoXmlExcel.Services;

// Supplementary type information only. Layout and addresses always come from Symbolconfiguration.
internal sealed class DutCatalog
{
    private readonly Dictionary<string, Dictionary<string, string>> _types = new(StringComparer.OrdinalIgnoreCase);
    private readonly Dictionary<string, string> _sources = new(StringComparer.OrdinalIgnoreCase);
    private readonly Dictionary<string, string> _conflicts = new(StringComparer.OrdinalIgnoreCase);
    private static readonly Regex ArrayType = new(@"^ARRAY\s*\[([^\]]+)\]\s*OF\s+(.+)$", RegexOptions.IgnoreCase);
    private static readonly Regex Token = new(@"\G(?:\.(\w+)|\[(-?\d+(?:,-?\d+)*)\])");

    internal static DutCatalog Load(string[] paths, ParseResult data)
    {
        var catalog = new DutCatalog();
        var typeNames = data.Types.ToDictionary(t => t.Name, t => t.IecName);
        foreach (var type in data.Types)
            foreach (var member in type.Members)
                catalog.Add(type.IecName, member.Name, typeNames.GetValueOrDefault(member.TypeName, ""), data.Metadata.SourceFile);
        ImportFiles.ReadEach(paths, path =>
        {
            if (catalog.Read(path) == 0)
                data.SkippedDuts.Add($"已跳过不含结构体成员的 {Path.GetFileName(path)}。");
        });
        data.Warnings.AddRange(data.SkippedDuts);
        data.DutConflicts.AddRange(catalog._conflicts.Values);
        data.Warnings.AddRange(data.DutConflicts);
        return catalog;
    }

    private int Read(string path)
    {
        var count = 0;
        bool hasTypeDeclaration;
        if (Path.GetExtension(path).Equals(".xml", StringComparison.OrdinalIgnoreCase))
        {
            using var reader = XmlReader.Create(path, new XmlReaderSettings { DtdProcessing = DtdProcessing.Prohibit, XmlResolver = null });
            var doc = XDocument.Load(reader);
            hasTypeDeclaration = doc.Descendants().Any(e => e.Name.LocalName == "dataType");
            foreach (var type in doc.Descendants().Where(e => e.Name.LocalName == "dataType"))
            foreach (var field in type.Elements().Where(e => e.Name.LocalName == "baseType")
                         .Elements().Where(e => e.Name.LocalName == "struct").Elements().Where(e => e.Name.LocalName == "variable"))
            {
                var value = field.Elements().FirstOrDefault(e => e.Name.LocalName == "type")?.Elements().FirstOrDefault();
                if (Add((string?)type.Attribute("name"), (string?)field.Attribute("name"), PlcType(value), path)) count++;
            }
        }
        else
        {
            string text;
            try { text = File.ReadAllText(path, new UTF8Encoding(false, true)); }
            catch (DecoderFallbackException)
            {
                Encoding.RegisterProvider(CodePagesEncodingProvider.Instance);
                text = File.ReadAllText(path, Encoding.GetEncoding(936));
            }
            text = Regex.Replace(text, @"(?s)\(\*.*?\*\)|//[^\r\n]*|\{[^}]*\}", " ");
            hasTypeDeclaration = Regex.IsMatch(text, @"(?is)\bTYPE\s+\w+\s*:\s*.+?\bEND_TYPE\b");
            foreach (Match type in Regex.Matches(text, @"(?is)\bTYPE\s+(\w+)\s*:\s*STRUCT\b(.*?)\bEND_STRUCT\b"))
            foreach (var declaration in type.Groups[2].Value.Split(';'))
            {
                var match = Regex.Match(declaration, @"(?is)^\s*(\w+)\s*:\s*([^:;]+?)(?:\s*:=.*)?\s*$");
                if (match.Success && Add(type.Groups[1].Value, match.Groups[1].Value,
                    Regex.Replace(match.Groups[2].Value, @"\s+", " "), path)) count++;
            }
        }
        if (count == 0 && !hasTypeDeclaration)
            throw new InvalidDataException("未找到类型定义，请选择包含 TYPE 声明的 ST 文本或 PLCopen XML。");
        return count;
    }

    private bool Add(string? type, string? member, string value, string source)
    {
        if (string.IsNullOrWhiteSpace(type) || string.IsNullOrWhiteSpace(member) || value.Length == 0) return false;
        if (!_types.TryGetValue(type, out var fields)) _types[type] = fields = new(StringComparer.OrdinalIgnoreCase);
        var key = type + "." + member;
        if (fields.TryAdd(member, value)) _sources[key] = source;
        else if (!_conflicts.ContainsKey(key) && !string.Equals(fields[member].Replace(" ", ""), value.Replace(" ", ""), StringComparison.OrdinalIgnoreCase))
        {
            var first = _sources[key];
            var sameName = string.Equals(Path.GetFileName(first), Path.GetFileName(source), StringComparison.OrdinalIgnoreCase);
            _conflicts[key] = $"DUT 成员 {key} 定义冲突，{(sameName ? first : Path.GetFileName(first))} 为 {fields[member]}，{(sameName ? source : Path.GetFileName(source))} 为 {value}。";
        }
        return true;
    }

    private static string PlcType(XElement? node)
    {
        if (node == null) return "";
        if (node.Name.LocalName == "derived") return (string?)node.Attribute("name") ?? "";
        if (node.Name.LocalName != "array") return node.Name.LocalName;
        var bounds = node.Elements().Where(e => e.Name.LocalName == "dimension")
            .Select(e => $"{e.Attribute("lower")?.Value}..{e.Attribute("upper")?.Value}");
        var element = PlcType(node.Elements().FirstOrDefault(e => e.Name.LocalName == "baseType")?.Elements().FirstOrDefault());
        return element.Length == 0 ? "" : $"ARRAY [{string.Join(",", bounds)}] OF {element}";
    }

    internal bool Resolve(PlcSymbol symbol, string suffix, out string result, out string? conflict)
    {
        conflict = null;
        result = "";
        var type = symbol.IecType;
        if (suffix.Length == 0) return false;
        for (int pos = 0; pos < suffix.Length;)
        {
            var token = Token.Match(suffix, pos);
            if (!token.Success) return false;
            pos += token.Length;
            if (token.Groups[1].Success)
            {
                if (_conflicts.TryGetValue(type + "." + token.Groups[1].Value, out conflict)) return false;
                if (!_types.TryGetValue(type, out var fields) || !fields.TryGetValue(token.Groups[1].Value, out var member)
                    || member.Length == 0) return false;
                type = member;
                continue;
            }
            var array = ArrayType.Match(type);
            if (!array.Success) return false;
            var dimensions = array.Groups[1].Value.Split(',');
            var indices = token.Groups[2].Value.Split(',');
            if (dimensions.Length != indices.Length) return false;
            for (int i = 0; i < indices.Length; i++)
            {
                var bounds = dimensions[i].Split("..");
                if (bounds.Length != 2 || !int.TryParse(bounds[0], out var low) || !int.TryParse(bounds[1], out var high)
                    || !int.TryParse(indices[i], out var index) || index < low || index > high) return false;
            }
            type = array.Groups[2].Value;
        }
        result = type;
        return true;
    }
}
