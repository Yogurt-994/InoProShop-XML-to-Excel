using InoXmlExcel.Services;

namespace InoXmlExcel.Models;

public sealed record ProjectMetadata(
    string ProjectName,
    string DeviceName,
    string ApplicationName,
    string Profile,
    string ExportVersion,
    string RuntimeVersion,
    string SourceFile);

public sealed class PlcTypeDefinition
{
    public required string Name { get; init; }
    public required string Kind { get; init; }
    public required string IecName { get; init; }
    public required string TypeClass { get; init; }
    public required int Size { get; init; }
    public int NativeSize { get; init; }
    public string Comment { get; init; } = "";
    internal GroupComment? Grouped { get; init; }
    public IReadOnlyDictionary<string, string>? IndexComments { get; init; }
    public string? BaseType { get; init; }
    public string? PouClass { get; init; }
    public List<ArrayDimension> Dimensions { get; } = [];
    public List<PlcTypeMember> Members { get; } = [];
}

public sealed record ArrayDimension(int Min, int Max);

public sealed record PlcTypeMember(
    string ParentType,
    string Name,
    string TypeName,
    int ByteOffset,
    int BitOffset,
    string VariableType,
    string Comment = "",
    string DirectAddress = "",
    IReadOnlyDictionary<string, string>? IndexComments = null)
{
    internal GroupComment? Grouped { get; init; }
}

public sealed record PlcSymbol(
    int Sequence,
    string Group,
    string Category,
    string Name,
    string FullPath,
    string TypeName,
    string IecType,
    string TypeClass,
    int Size,
    string Access,
    string DirectAddress,
    bool HasMapping,
    string Comment,
    IReadOnlyDictionary<string, string>? IndexComments = null)
{
    internal GroupComment? Grouped { get; init; }
}

internal sealed record VariableRow(
    string Name, string Path, string Type, string Kind, string Comment, string Address,
    int Depth, long Descendants, string TypeClass, int Size, int ByteOffset, int BitOffset);

public sealed record ExpandedVariable(
    int Sequence,
    string Group,
    string Category,
    string SourceSymbol,
    string VariablePath,
    string IecType,
    string TypeClass,
    int Size,
    string Access,
    string BaseAddress,
    int RelativeByteOffset,
    int RelativeBitOffset,
    string CalculatedAddress,
    string Comment);

public sealed class ParseResult
{
    public required ProjectMetadata Metadata { get; init; }
    public List<PlcTypeDefinition> Types { get; } = [];
    public List<PlcSymbol> Symbols { get; } = [];
    internal VariableTree Tree { get; set; } = null!;
    public long LeafCount => Symbols.Sum(x => Tree.Measure(x.TypeName).Leaves);
    public bool HasComments { get; internal set; }
    public string CommentSummary { get; internal set; } = "";
    public string CommentWarning { get; internal set; } = "";
    public List<PlcSymbol> MatchedComments { get; } = [];
    private List<ExpandedVariable>? _expanded;
    public List<ExpandedVariable> ExpandedVariables => _expanded ??= Tree.Leaves(Symbols).ToList();
    public List<string> Warnings { get; } = [];
    public int MappedSymbolCount => Symbols.Count(x => x.HasMapping);
    public int GroupCount => Symbols.Select(x => x.Group).Distinct(StringComparer.OrdinalIgnoreCase).Count();
}

public sealed record ExportOptions(
    bool CreateGroupSheets = false,
    bool IncludeExpandedVariables = true,
    bool CollapseLargeGroups = true,
    bool LegacyFormat = false);
