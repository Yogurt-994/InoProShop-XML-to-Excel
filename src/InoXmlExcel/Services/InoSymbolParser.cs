using System.Globalization;
using System.Text;
using System.Text.RegularExpressions;
using System.Xml;
using System.Xml.Linq;
using InoXmlExcel.Models;

namespace InoXmlExcel.Services;

public sealed partial class InoSymbolParser
{
    private const int MaxExpandedVariables = 250_000;

    public ParseResult Parse(string filePath)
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
        ExpandSymbols(typeMap, result);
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

    private static Dictionary<string, PlcTypeDefinition> ReadTypes(XElement root, ParseResult result)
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

            var definition = new PlcTypeDefinition
            {
                Name = name,
                Kind = element.Name.LocalName,
                IecName = Attr(element, "iecname"),
                TypeClass = Attr(element, "typeclass"),
                Size = IntAttr(element, "size"),
                BaseType = NullIfEmpty(Attr(element, "basetype")),
                PouClass = NullIfEmpty(Attr(element, "pouclass"))
            };

            foreach (var dim in element.Elements().Where(x => x.Name.LocalName == "ArrayDim"))
                definition.Dimensions.Add(new ArrayDimension(IntAttr(dim, "minrange"), IntAttr(dim, "maxrange")));

            foreach (var member in element.Elements().Where(x => x.Name.LocalName == "UserDefElement"))
            {
                definition.Members.Add(new PlcTypeMember(
                    name,
                    Attr(member, "iecname"),
                    Attr(member, "type"),
                    IntAttr(member, "byteoffset"),
                    IntAttr(member, "bitoffset"),
                    Attr(member, "vartype")));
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
                NormalizeComment(Child(node, "Comment")?.Value)));
        }

        foreach (var child in node.Elements().Where(x => x.Name.LocalName == "Node"))
            VisitNode(child, path, types, result, ref sequence);
    }

    private static void ExpandSymbols(IReadOnlyDictionary<string, PlcTypeDefinition> types, ParseResult result)
    {
        var sequence = 1;
        foreach (var symbol in result.Symbols)
        {
            ExpandType(
                types,
                result,
                symbol,
                symbol.TypeName,
                symbol.FullPath,
                0,
                0,
                0,
                new HashSet<string>(StringComparer.Ordinal),
                ref sequence);

            if (result.ExpandedVariables.Count >= MaxExpandedVariables)
            {
                result.Warnings.Add($"展开变量超过 {MaxExpandedVariables:N0} 行，已停止继续展开。原始符号仍完整保留。");
                break;
            }
        }
    }

    private static void ExpandType(
        IReadOnlyDictionary<string, PlcTypeDefinition> types,
        ParseResult result,
        PlcSymbol symbol,
        string typeName,
        string path,
        int byteOffset,
        int bitOffset,
        int depth,
        HashSet<string> typeStack,
        ref int sequence)
    {
        if (result.ExpandedVariables.Count >= MaxExpandedVariables)
            return;
        if (depth > 20)
        {
            result.Warnings.Add($"类型展开深度超过限制：{path}。");
            AddLeaf(types, result, symbol, typeName, path, byteOffset, bitOffset, ref sequence);
            return;
        }
        if (!types.TryGetValue(typeName, out var type))
        {
            AddLeaf(types, result, symbol, typeName, path, byteOffset, bitOffset, ref sequence);
            return;
        }

        if (type.Kind == "TypeArray" && type.BaseType is not null && type.Dimensions.Count > 0)
        {
            var elementSize = types.TryGetValue(type.BaseType, out var baseType) ? Math.Max(baseType.Size, 1) : 1;
            var linearIndex = 0;
            foreach (var indices in EnumerateIndices(type.Dimensions))
            {
                var suffix = string.Concat(indices.Select(x => $"[{x.ToString(CultureInfo.InvariantCulture)}]"));
                ExpandType(types, result, symbol, type.BaseType, path + suffix,
                    checked(byteOffset + linearIndex * elementSize), bitOffset, depth + 1, typeStack, ref sequence);
                linearIndex++;
            }
            return;
        }

        if (type.Kind == "TypeUserDef" && type.Members.Count > 0)
        {
            if (!typeStack.Add(typeName))
            {
                result.Warnings.Add($"检测到递归类型：{typeName}。已在 {path} 停止展开。");
                AddLeaf(types, result, symbol, typeName, path, byteOffset, bitOffset, ref sequence);
                return;
            }

            foreach (var member in type.Members)
            {
                ExpandType(types, result, symbol, member.TypeName, path + "." + member.Name,
                    checked(byteOffset + member.ByteOffset), bitOffset + member.BitOffset,
                    depth + 1, typeStack, ref sequence);
            }
            typeStack.Remove(typeName);
            return;
        }

        AddLeaf(types, result, symbol, typeName, path, byteOffset, bitOffset, ref sequence);
    }

    private static void AddLeaf(
        IReadOnlyDictionary<string, PlcTypeDefinition> types,
        ParseResult result,
        PlcSymbol symbol,
        string typeName,
        string path,
        int byteOffset,
        int bitOffset,
        ref int sequence)
    {
        types.TryGetValue(typeName, out var type);
        result.ExpandedVariables.Add(new ExpandedVariable(
            sequence++,
            symbol.Group,
            symbol.Category,
            symbol.FullPath,
            path,
            type?.IecName ?? TrimTypePrefix(typeName),
            type?.TypeClass ?? "Unknown",
            type?.Size ?? 0,
            symbol.Access,
            symbol.DirectAddress,
            byteOffset,
            bitOffset,
            CalculateAddress(symbol.DirectAddress, byteOffset, bitOffset),
            symbol.Comment));
    }

    private static IEnumerable<int[]> EnumerateIndices(IReadOnlyList<ArrayDimension> dimensions)
    {
        var current = new int[dimensions.Count];
        return Walk(0);

        IEnumerable<int[]> Walk(int depth)
        {
            if (depth == dimensions.Count)
            {
                yield return (int[])current.Clone();
                yield break;
            }
            for (var i = dimensions[depth].Min; i <= dimensions[depth].Max; i++)
            {
                current[depth] = i;
                foreach (var item in Walk(depth + 1))
                    yield return item;
            }
        }
    }

    internal static string CalculateAddress(string directAddress, int byteOffset, int bitOffset)
    {
        if (string.IsNullOrWhiteSpace(directAddress))
            return string.Empty;
        if (byteOffset == 0 && bitOffset == 0)
            return directAddress;

        var match = DirectAddressRegex().Match(directAddress.Trim());
        if (!match.Success)
            return $"{directAddress} + {byteOffset} byte" + (bitOffset == 0 ? string.Empty : $" + {bitOffset} bit");

        var prefix = match.Groups[1].Value;
        var baseNumber = long.Parse(match.Groups[2].Value, CultureInfo.InvariantCulture);
        var baseBit = match.Groups[3].Success ? int.Parse(match.Groups[3].Value, CultureInfo.InvariantCulture) : 0;

        if (prefix.EndsWith('X'))
        {
            var totalBits = baseBit + checked(byteOffset * 8) + bitOffset;
            return $"{prefix}{baseNumber + totalBits / 8}.{totalBits % 8}";
        }

        return $"{directAddress} + {byteOffset} byte" + (bitOffset == 0 ? string.Empty : $" + {bitOffset} bit");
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
        element?.Attributes().FirstOrDefault(x => x.Name.LocalName == name)?.Value.Trim() ?? string.Empty;

    private static int IntAttr(XElement element, string name) =>
        int.TryParse(Attr(element, name), NumberStyles.Integer, CultureInfo.InvariantCulture, out var value) ? value : 0;

    private static string? NullIfEmpty(string value) => string.IsNullOrWhiteSpace(value) ? null : value;
    private static string TrimTypePrefix(string typeName) => typeName.StartsWith("T_", StringComparison.Ordinal) ? typeName[2..] : typeName;

    private static string NormalizeComment(string? comment)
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
