using InoXmlExcel.Models;

namespace InoXmlExcel.Services;

// Cache sizes by type. Only the current path is materialized during a large export.
internal sealed class VariableTree(IReadOnlyDictionary<string, PlcTypeDefinition> types, List<string> warnings)
{
    internal readonly record struct Shape(long Rows, long Leaves);
    private readonly Dictionary<string, Shape> _shapes = [];
    private readonly HashSet<string> _visiting = [];
    private readonly HashSet<string> _unknownAddresses = [];
    internal Dictionary<string, string> ImportedComments { get; set; } = new(StringComparer.OrdinalIgnoreCase);

    internal Dictionary<PlcTypeMember, string> DutComments { get; } = new(ReferenceEqualityComparer.Instance);

    private static bool IsArray(PlcTypeDefinition t) =>
        t.Kind == "TypeArray" && t.BaseType != null && t.Dimensions.Count > 0;

    private static bool IsEnum(PlcTypeDefinition t) =>
        t.TypeClass.Equals("Enum", StringComparison.OrdinalIgnoreCase);

    private static long Length(PlcTypeDefinition t) => t.Dimensions.Aggregate(1L,
        (product, d) => d.Max < d.Min ? throw new InvalidDataException($"数组范围无效：{t.IecName}")
            : checked(product * ((long)d.Max - d.Min + 1)));

    internal Shape Measure(string name)
    {
        if (_shapes.TryGetValue(name, out var saved)) return saved;
        if (!types.TryGetValue(name, out var type)) return new(1, 1);
        if (_visiting.Count >= 64 || !_visiting.Add(name))
        {
            warnings.Add($"类型递归或嵌套过深，在 {name} 停止展开。");
            return new(1, 1);
        }

        var shape = new Shape(1, 1);
        if (IsArray(type))
        {
            var element = Measure(type.BaseType!);
            var count = Length(type);
            shape = new(checked(1 + count * element.Rows), checked(count * element.Leaves));
        }
        else if (!IsEnum(type) && type.Members.Count > 0)
        {
            var children = type.Members.Select(m => Measure(m.TypeName)).ToArray();
            shape = new(1 + children.Sum(x => x.Rows), children.Sum(x => x.Leaves));
        }

        _visiting.Remove(name);
        return _shapes[name] = shape;
    }

    private int Stride(PlcTypeDefinition array)
    {
        var count = Length(array);
        if (array.NativeSize > 0 && array.NativeSize % count == 0)
            return (int)(array.NativeSize / count);
        if (array.Size > 0 && array.Size % count == 0)
            return (int)(array.Size / count);
        return types.TryGetValue(array.BaseType!, out var element)
            ? element.NativeSize > 0 ? element.NativeSize : element.Size
            : 0;
    }

    private string Kind(PlcTypeDefinition? type)
    {
        for (var i = 0; i < 64 && type != null && IsArray(type); i++)
            types.TryGetValue(type.BaseType!, out type);
        if (type == null) return "未知类型";
        if (IsEnum(type)) return "枚举";
        return type.PouClass switch
        {
            "FUNCTION_BLOCK" => "功能块",
            "UNION" => "联合体",
            _ => type.Kind == "TypeUserDef" ? "工程结构体" : "基本类型"
        };
    }

    internal static string DisplayPath(PlcSymbol symbol) =>
        symbol.FullPath.StartsWith("Application.", StringComparison.OrdinalIgnoreCase)
            ? symbol.FullPath["Application.".Length..] : symbol.FullPath;

    internal IEnumerable<VariableRow> Rows(PlcSymbol symbol, Dictionary<string, string>? pending = null)
    {
        return Walk(symbol.TypeName, symbol.Name, DisplayPath(symbol), symbol.Comment, symbol.IndexComments,
            symbol.DirectAddress, 0, 0, 1, [], symbol.Grouped, pending, symbol.Grouped);
    }

    private IEnumerable<VariableRow> Walk(string typeName, string name, string path, string comment,
        IReadOnlyDictionary<string, string>? indexed, string address, int bytes, int bits, int depth,
        HashSet<string> stack, GroupComment? grouped, Dictionary<string, string>? pending, GroupComment? declaration,
        PlcTypeMember? field = null)
    {
        types.TryGetValue(typeName, out var type);
        if (pending != null)
        {
            // Only index sparse comments, never every path of a large array.
            if (declaration?.HasChildren == true)
                foreach (var note in declaration.Flatten(path)) pending.TryAdd(note.Path, note.Comment);
            if (type?.Grouped?.HasChildren == true)
                foreach (var note in type.Grouped.Flatten(path)) pending.TryAdd(note.Path, note.Comment);
            if (indexed != null)
                foreach (var (index, text) in indexed) pending.TryAdd($"{path}[{index}]", text);
            if (type?.IndexComments != null)
                foreach (var (index, text) in type.IndexComments) pending.TryAdd($"{path}[{index}]", text);
            pending.Remove(path);
        }
        var expand = type != null && depth <= 64 && !stack.Contains(typeName);
        var descendants = expand ? Measure(typeName).Rows - 1 : 0;
        var finalAddress = InoSymbolParser.CalculateAddress(address, bytes, bits);
        if (address.Length > 0 && finalAddress.Length == 0 && _unknownAddresses.Add(address))
            warnings.Add($"无法计算 {address} 的子地址，已留空。");
        var iec = type?.IecName;
        if (string.IsNullOrEmpty(iec))
            iec = typeName.StartsWith("T_", StringComparison.Ordinal) ? typeName[2..] : typeName;
        if (comment.Length == 0) comment = type?.Comment ?? "";
        if (depth > 1 && grouped is { Text.Length: > 0 }) comment = grouped.Text;
        var xmlComment = comment;
        if (field != null && DutComments.TryGetValue(field, out var dut)) comment = dut;
        if (ImportedComments.TryGetValue(path, out var imported)) comment = imported;
        yield return new(name, path, iec, Kind(type), comment, finalAddress, depth, descendants,
            type?.TypeClass ?? "Unknown", type?.Size ?? 0, bytes, bits, field, xmlComment);

        if (descendants == 0 || type == null) yield break;
        stack.Add(typeName);
        if (IsArray(type))
        {
            var stride = Stride(type);
            var count = Length(type);
            var indices = type.Dimensions.Select(x => x.Min).ToArray();
            for (long i = 0; i < count; i++)
            {
                var key = string.Join(",", indices);
                var suffix = $"[{key}]";
                var elementComment = indexed?.GetValueOrDefault(key) ?? type.IndexComments?.GetValueOrDefault(key) ?? "";
                var location = address;
                if (i > 0 && stride == 0 && address.Length > 0)
                {
                    if (i == 1 && _unknownAddresses.Add(path)) warnings.Add($"数组 {path} 缺少元素长度，后续地址留空。");
                    location = "";
                }
                foreach (var row in Walk(type.BaseType!, name + suffix, path + suffix, elementComment,
                             null, location, checked((int)(bytes + i * stride)), bits, depth + 1, stack,
                             grouped?.Child(suffix) ?? type.Grouped?.Child(suffix), pending, null))
                    yield return row;

                for (var j = indices.Length - 1; j >= 0; j--)
                {
                    if (indices[j] < type.Dimensions[j].Max) { indices[j]++; break; }
                    indices[j] = type.Dimensions[j].Min;
                }
            }
        }
        else
        {
            foreach (var member in type.Members)
            {
                var own = member.DirectAddress.Length > 0;
                var offsetBits = own ? 0 : checked(bits + member.BitOffset);
                var offsetBytes = own ? 0 : checked(bytes + member.ByteOffset + offsetBits / 8);
                foreach (var row in Walk(member.TypeName, member.Name, path + "." + member.Name,
                             member.Comment, member.IndexComments, own ? member.DirectAddress : address,
                             offsetBytes, offsetBits % 8, depth + 1, stack,
                             grouped?.Child(member.Name) ?? type.Grouped?.Child(member.Name) ?? member.Grouped,
                             pending, member.Grouped, member))
                    yield return row;
            }
        }
        stack.Remove(typeName);
    }

    internal IEnumerable<ExpandedVariable> Leaves(IEnumerable<PlcSymbol> symbols)
    {
        int sequence = 0;
        foreach (var symbol in symbols)
        foreach (var row in Rows(symbol))
        {
            if (row.Descendants != 0) continue;
            var prefix = symbol.FullPath.StartsWith("Application.", StringComparison.OrdinalIgnoreCase)
                ? symbol.FullPath[.."Application.".Length] : "";
            yield return new(++sequence, symbol.Group, symbol.Category, symbol.FullPath, prefix + row.Path,
                row.Type, row.TypeClass, row.Size, symbol.Access, symbol.DirectAddress, row.ByteOffset,
                row.BitOffset, row.Address, row.Comment.Length == 0 && symbol.Grouped == null && !ImportedComments.ContainsKey(DisplayPath(symbol))
                    ? symbol.Comment : row.Comment);
        }
    }
}
