using System.Globalization;
using System.Text;
using System.Text.RegularExpressions;
using System.Xml;
using System.Xml.Linq;
using InoXmlExcel.Models;

namespace InoXmlExcel.Services;

public sealed partial class InoSymbolParser
{
    public ParseResult Parse(string filePath, string? commentsPath = null, string? dutPath = null) =>
        ParseMany(filePath, string.IsNullOrWhiteSpace(commentsPath) ? [] : [commentsPath],
            string.IsNullOrWhiteSpace(dutPath) ? [] : [dutPath]);

    public ParseResult ParseMany(string filePath, IEnumerable<string> commentPaths, IEnumerable<string> dutPaths)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(filePath);
        if (!File.Exists(filePath))
            throw new FileNotFoundException("找不到 XML 文件。", filePath);

        XDocument document;
        try
        {
            var settings = new XmlReaderSettings { DtdProcessing = DtdProcessing.Prohibit, XmlResolver = null };
            using var reader = XmlReader.Create(filePath, settings);
            document = XDocument.Load(reader, LoadOptions.SetLineInfo);
        }
        catch (XmlException ex)
        {
            throw new InvalidDataException($"XML 格式无效：第 {ex.LineNumber} 行，第 {ex.LinePosition} 列。", ex);
        }

        var root = document.Root ?? throw new InvalidDataException("XML 文件没有根节点。");
        if (!string.Equals(root.Name.LocalName, "Symbolconfiguration", StringComparison.OrdinalIgnoreCase))
            throw new InvalidDataException("这不是 InoProShop/CODESYS Symbolconfiguration 导出文件。");

        var metadata = ReadMetadata(root, filePath);
        var result = new ParseResult { Metadata = metadata };
        var typeMap = ReadTypes(root, result);
        ReadSymbols(root, typeMap, result);
        result.Tree = new VariableTree(typeMap, result.Warnings);
        foreach (var symbol in result.Symbols)
            result.Tree.Measure(symbol.TypeName);
        result.HasSourceComments = result.Symbols.Any(x => x.Comment.Length > 0 || x.IndexComments != null || x.Grouped?.HasChildren == true)
            || result.Types.Any(t => t.Comment.Length > 0 || t.IndexComments != null || t.Grouped?.HasChildren == true
                || t.Members.Any(m => m.Comment.Length > 0 || m.IndexComments != null || m.Grouped?.HasChildren == true));
        var tables = ImportFiles.Unique(commentPaths);
        if (tables.Length > 0) ElementComments.Apply(result, tables);
        CommentReview.Analyze(result, ImportFiles.Unique(dutPaths));
        return result;
    }

    private static ProjectMetadata ReadMetadata(XElement root, string filePath)
    {
        var header = Child(root, "Header");
        var projectInfo = header is null ? null : Child(header, "ProjectInfo");
        var config = header is null ? null : Child(header, "SymbolConfigObject");
        return new ProjectMetadata(
            Attr(projectInfo, "name"),
            Attr(projectInfo, "devicename"),
            Attr(projectInfo, "appname"),
            Attr(config, "profile"),
            Child(header, "Version")?.Value.Trim() ?? string.Empty,
            Attr(config, "runtimeid"),
            Path.GetFullPath(filePath));
    }

    internal static Dictionary<string, PlcTypeDefinition> ReadTypes(XElement root, ParseResult result)
    {
        var map = new Dictionary<string, PlcTypeDefinition>(StringComparer.Ordinal);
        var typeList = Child(root, "TypeList");
        if (typeList is null)
        {
            result.Warnings.Add("XML 中没有 TypeList，类型名称和复合变量无法展开。");
            return map;
        }

        foreach (var element in typeList.Elements())
        {
            var name = Attr(element, "name");
            if (string.IsNullOrWhiteSpace(name))
                continue;

            var grouped = GroupComment.Read(element, result.Warnings);
            var definition = new PlcTypeDefinition
            {
                Name = name,
                Kind = element.Name.LocalName,
                IecName = Attr(element, "iecname"),
                TypeClass = Attr(element, "typeclass"),
                Size = IntAttr(element, "size"),
                NativeSize = IntAttr(element, "nativesize"),
                Comment = ReadComment(element, grouped),
                Grouped = grouped,
                IndexComments = ReadIndexComments(element),
                BaseType = NullIfEmpty(Attr(element, "basetype")),
                PouClass = NullIfEmpty(Attr(element, "pouclass"))
            };

            foreach (var dim in element.Elements().Where(x => x.Name.LocalName == "ArrayDim"))
                definition.Dimensions.Add(new ArrayDimension(IntAttr(dim, "minrange"), IntAttr(dim, "maxrange")));

            foreach (var member in element.Elements().Where(x => x.Name.LocalName == "UserDefElement"))
            {
                var memberGroup = GroupComment.Read(member, result.Warnings);
                definition.Members.Add(new PlcTypeMember(
                    name,
                    Attr(member, "iecname"),
                    Attr(member, "type"),
                    IntAttr(member, "byteoffset"),
                    IntAttr(member, "bitoffset"),
                    Attr(member, "vartype"),
                    ReadComment(member, memberGroup),
                    Attr(member, "directaddress"),
                    ReadIndexComments(member)) { Grouped = memberGroup });
            }

            if (!map.TryAdd(name, definition))
                result.Warnings.Add($"发现重复类型定义：{name}。已保留第一个定义。");
            else
                result.Types.Add(definition);
        }

        return map;
    }

    private static void ReadSymbols(XElement root, IReadOnlyDictionary<string, PlcTypeDefinition> types, ParseResult result)
    {
        var nodeList = Child(root, "NodeList");
        if (nodeList is null)
            throw new InvalidDataException("XML 中没有 NodeList，无法找到符号变量。");

        var sequence = 1;
        foreach (var node in nodeList.Elements().Where(x => x.Name.LocalName == "Node"))
            VisitNode(node, [], types, result, ref sequence);

        if (result.Symbols.Count == 0)
            result.Warnings.Add("NodeList 中没有带 type 属性的符号变量。");
    }

    private static void VisitNode(
        XElement node,
        IReadOnlyList<string> parentPath,
        IReadOnlyDictionary<string, PlcTypeDefinition> types,
        ParseResult result,
        ref int sequence)
    {
        var name = Attr(node, "name");
        var path = parentPath.Concat([name]).Where(x => !string.IsNullOrWhiteSpace(x)).ToArray();
        var typeName = Attr(node, "type");

        if (!string.IsNullOrWhiteSpace(typeName))
        {
            types.TryGetValue(typeName, out var type);
            var group = ResolveGroup(path);
            var directAddress = Attr(node, "directaddress");
            var grouped = GroupComment.Read(node, result.Warnings);
            result.Symbols.Add(new PlcSymbol(
                sequence++,
                group,
                ResolveCategory(group, directAddress),
                name,
                string.Join('.', path),
                typeName,
                type?.IecName ?? TrimTypePrefix(typeName),
                type?.TypeClass ?? "Unknown",
                type?.Size ?? 0,
                Attr(node, "access"),
                directAddress,
                !string.IsNullOrWhiteSpace(directAddress),
                ReadComment(node, grouped),
                ReadIndexComments(node)) { Grouped = grouped });
        }

        foreach (var child in node.Elements().Where(x => x.Name.LocalName == "Node"))
            VisitNode(child, path, types, result, ref sequence);
    }

    internal static string CalculateAddress(string directAddress, int byteOffset, int bitOffset)
    {
        if (string.IsNullOrWhiteSpace(directAddress)) return "";
        if (byteOffset == 0 && bitOffset == 0) return directAddress.Trim();
        var match = DirectAddressRegex().Match(directAddress.Trim());
        if (!match.Success || !long.TryParse(match.Groups[2].Value, out var index)) return "";

        var prefix = match.Groups[1].Value.ToUpperInvariant();
        var width = prefix[^1] switch { 'W' => 2, 'D' => 4, 'L' => 8, _ => 1 };
        var bit = 0;
        if (match.Groups[3].Success && !int.TryParse(match.Groups[3].Value, out bit)) return "";
        var bits = (long)bit + bitOffset;
        var bytes = checked(index * width + byteOffset + bits / 8);
        if (prefix.EndsWith('X') || match.Groups[3].Success || bits % 8 != 0)
            return $"{prefix[..2]}X{bytes}.{bits % 8}";
        // A misaligned field cannot be represented by an integral word index.
        return bytes % width == 0 ? $"{prefix}{bytes / width}" : $"{prefix[..2]}B{bytes}";
    }

    private static string ReadComment(XElement element, GroupComment? grouped = null)
    {
        if (grouped is { Text.Length: > 0 }) return grouped.Text;
        foreach (var name in new[] { "Comment", "Documentation", "Description" })
        {
            foreach (var child in element.Elements().Where(x =>
                         x.Name.LocalName.Equals(name, StringComparison.OrdinalIgnoreCase) && Attr(x, "index") == ""))
            {
                if (child.Elements().Any(e => e.Name.LocalName == "GrpComment") || GroupComment.IsGroup(child.Value)) continue;
                if (!string.IsNullOrWhiteSpace(child.Value)) return NormalizeComment(child.Value);
            }
            var value = Attr(element, name.ToLowerInvariant());
            if (value.Length > 0 && !GroupComment.IsGroup(value)) return NormalizeComment(value);
        }
        return "";
    }

    private static Dictionary<string, string>? ReadIndexComments(XElement element)
    {
        Dictionary<string, string>? comments = null;
        foreach (var child in element.Elements())
        {
            var index = Attr(child, "index");
            if (index.Length == 0) continue;
            var text = child.Name.LocalName == "Comment" ? NormalizeComment(child.Value) : ReadComment(child);
            if (text.Length == 0 || GroupComment.IsGroup(text)) continue;
            var key = index.Trim('[', ']').Replace(" ", "").Replace("][", ",");
            (comments ??= [])[key] = text;
        }
        return comments;
    }

    private static string ResolveGroup(IReadOnlyList<string> path)
    {
        if (path.Count >= 3 && path[0].Equals("Application", StringComparison.OrdinalIgnoreCase))
            return path[1];
        if (path.Count >= 2)
            return path[^2];
        return "未分组";
    }

    private static string ResolveCategory(string group, string address)
    {
        if (group.Contains("输入", StringComparison.OrdinalIgnoreCase) || group.Contains("_I", StringComparison.OrdinalIgnoreCase)) return "数字输入";
        if (group.Contains("输出", StringComparison.OrdinalIgnoreCase) || group.Contains("_Q", StringComparison.OrdinalIgnoreCase)) return "数字输出";
        if (group.Contains("AI", StringComparison.OrdinalIgnoreCase)) return "模拟输入";
        if (group.Contains("AO", StringComparison.OrdinalIgnoreCase)) return "模拟输出";
        if (address.StartsWith("%I", StringComparison.OrdinalIgnoreCase)) return "输入映射";
        if (address.StartsWith("%Q", StringComparison.OrdinalIgnoreCase)) return "输出映射";
        return string.IsNullOrWhiteSpace(address) ? "内部变量" : "内存映射";
    }

    private static XElement? Child(XElement? parent, string localName) =>
        parent?.Elements().FirstOrDefault(x => x.Name.LocalName == localName);

    private static string Attr(XElement? element, string name) =>
        element?.Attributes().FirstOrDefault(x => x.Name.LocalName.Equals(name, StringComparison.OrdinalIgnoreCase))?.Value.Trim() ?? string.Empty;

    private static int IntAttr(XElement element, string name) =>
        int.TryParse(Attr(element, name), NumberStyles.Integer, CultureInfo.InvariantCulture, out var value) ? value : 0;

    private static string? NullIfEmpty(string value) => string.IsNullOrWhiteSpace(value) ? null : value;
    private static string TrimTypePrefix(string typeName) => typeName.StartsWith("T_", StringComparison.Ordinal) ? typeName[2..] : typeName;

    internal static string NormalizeComment(string? comment)
    {
        if (string.IsNullOrWhiteSpace(comment))
            return string.Empty;

        var builder = new StringBuilder(comment.Length);
        var previousWasWhitespace = false;
        foreach (var character in comment.Trim())
        {
            if (char.IsWhiteSpace(character))
            {
                if (!previousWasWhitespace)
                    builder.Append(' ');
                previousWasWhitespace = true;
            }
            else
            {
                builder.Append(character);
                previousWasWhitespace = false;
            }
        }
        return builder.ToString();
    }

    [GeneratedRegex(@"^(%[IQM][XBWDL]?)(\d+)(?:\.(\d+))?$", RegexOptions.IgnoreCase | RegexOptions.CultureInvariant)]
    private static partial Regex DirectAddressRegex();
}
