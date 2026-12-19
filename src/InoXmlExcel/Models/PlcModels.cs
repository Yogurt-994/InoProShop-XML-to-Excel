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
    string VariableType);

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
    string Comment);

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
    public List<ExpandedVariable> ExpandedVariables { get; } = [];
    public List<string> Warnings { get; } = [];
    public int MappedSymbolCount => Symbols.Count(x => x.HasMapping);
    public int GroupCount => Symbols.Select(x => x.Group).Distinct(StringComparer.OrdinalIgnoreCase).Count();
}

public sealed record ExportOptions(
    bool CreateGroupSheets = true,
    bool IncludeExpandedVariables = true,
    bool CollapseLargeGroups = true);
