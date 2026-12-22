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
    int Depth, long Descendants, string TypeClass, int Size, int ByteOffset, int BitOffset,
    PlcTypeMember? Member = null, string XmlComment = "");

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

public sealed record UnmatchedComment(string SourcePath, string Comment, string Reason = "", bool FromXml = true)
{
    internal string SourceFiles { get; init; } = "";
    public string Source { get; init; } = FromXml ? "XML" : "注释表";
    public string CandidatePath { get; init; } = "";
    public string Action { get; init; } = "检查变量表名、冲突注释和导出范围";
    public string TargetType { get; init; } = "";
    public string Address { get; init; } = "";
    public bool CanAccept => Target != null;
    internal PlcSymbol? Target { get; init; }
    public string Status => CanAccept ? "待确认" : DutVerified ? "DUT 已核对" : "待核查";
    public bool DutVerified { get; init; }
    internal string[] Cells => [Source, SourcePath, Comment, Status, CandidatePath, TargetType, Address, Reason, Action];
    internal static readonly string[] Headers = ["来源", "原始路径", "注释内容", "状态", "候选变量", "数据类型", "地址", "原因", "处理建议"];
    internal static readonly int[] Widths = [32, 50, 44, 17, 48, 23, 18, 38, 50];
}

internal sealed record DutCheck(string Source, string Structure, string Member, string DataType,
    string Path, string Address, string DutComment, string XmlComment, string FinalComment, string Status)
{
    internal const string SheetName = "DUT 注释核对";
    internal static readonly string[] Headers = ["来源文件 / 工作表", "结构体", "成员名", "DUT 数据类型", "XML 变量路径", "地址", "DUT 注释", "XML 原注释", "最终注释", "处理结果"];
    internal static readonly int[] Widths = [30, 24, 30, 26, 46, 18, 64, 64, 64, 26];
    internal string[] Cells => [Source, Structure, Member, DataType, Path, Address, DutComment, XmlComment, FinalComment, Status];
}

public sealed class ParseResult
{
    public required ProjectMetadata Metadata { get; init; }
    public List<PlcTypeDefinition> Types { get; } = [];
    public List<PlcSymbol> Symbols { get; } = [];
    internal VariableTree Tree { get; set; } = null!;
    public long LeafCount => Symbols.Sum(x => Tree.Measure(x.TypeName).Leaves);
    internal bool HasSourceComments { get; set; }
    public bool HasComments => HasSourceComments || MatchedComments.Count > 0;
    internal int ExternalCount { get; set; }
    internal int ExternalMatched { get; set; }
    public string CommentSummary => $"已匹配 {ExternalMatched + AcceptedComments.Count(x => !x.FromXml):N0} / {ExternalCount:N0} 条注释";
    public string CommentWarning { get; internal set; } = "";
    public List<PlcSymbol> MatchedComments { get; } = [];
    public List<UnmatchedComment> UnmatchedComments { get; } = [];
    public List<UnmatchedComment> AcceptedComments { get; } = [];
    internal bool HasExternalFiles { get; set; }
    internal List<DutCheck> DutChecks { get; } = [];
    internal string DutSummary => $"DUT 匹配 {DutChecks.Count(r => r.Status is "补充空白" or "覆盖 XML" or "注释一致"):N0} 条，" +
        $"补充 {DutChecks.Count(r => r.Status == "补充空白"):N0} 条，覆盖 XML {DutChecks.Count(r => r.Status == "覆盖 XML"):N0} 条，" +
        $"未导出 {DutChecks.Count(r => r.Status == "XML 未导出"):N0} 条。";
    internal List<string> DutConflicts { get; } = [];
    internal List<string> SkippedDuts { get; } = [];
    internal void RefreshWarning()
    {
        if (!HasExternalFiles) return;
        if (CommentWarning.Length > 0) Warnings.Remove(CommentWarning);
        var missing = ExternalCount - ExternalMatched - AcceptedComments.Count(x => !x.FromXml);
        CommentWarning = ExternalCount == 0 ? "注释表中没有非空注释。" : missing == 0 ? "" :
            $"注释表中有 {missing:N0} 条注释未采用。请查看未匹配注释。";
        if (CommentWarning.Length > 0) Warnings.Add(CommentWarning);
    }
    private List<ExpandedVariable>? _expanded;
    public List<ExpandedVariable> ExpandedVariables => _expanded ??= Tree.Leaves(Symbols).ToList();
    public List<string> Warnings { get; } = [];
    public int MappedSymbolCount => Symbols.Count(x => x.HasMapping);
    public int GroupCount => Symbols.Select(x => x.Group).Distinct(StringComparer.OrdinalIgnoreCase).Count();

    internal void SetAccepted(UnmatchedComment item, bool accept)
    {
        if (item.Target is not { } target) throw new InvalidOperationException("没有可确认的候选变量。");
        if (accept)
        {
            if (Tree.ImportedComments.ContainsKey(target.FullPath) || !UnmatchedComments.Remove(item))
                throw new InvalidOperationException("目标已有注释，请重新核对。");
            Tree.ImportedComments.Add(target.FullPath, item.Comment);
            AcceptedComments.Add(item);
            MatchedComments.Add(target);
        }
        else
        {
            if (!AcceptedComments.Remove(item)) return;
            Tree.ImportedComments.Remove(target.FullPath);
            UnmatchedComments.Add(item);
            MatchedComments.Remove(target);
        }
        if (VariableTree.DisplayPath(Symbols[target.Sequence - 1]) == target.FullPath)
            Symbols[target.Sequence - 1] = Symbols[target.Sequence - 1] with { Comment = accept ? item.Comment : "" };
        RefreshWarning();
        _expanded = null;
    }
}

public sealed record ExportOptions(
    bool CreateGroupSheets = false,
    bool IncludeExpandedVariables = true,
    bool CollapseLargeGroups = true,
    bool LegacyFormat = false);
