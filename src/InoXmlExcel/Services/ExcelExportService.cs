using System.Globalization;
using ClosedXML.Excel;
using InoXmlExcel.Models;

namespace InoXmlExcel.Services;

public sealed class ExcelExportService
{
    internal const int LargeGroupThreshold = 20;
    private static readonly XLColor HeaderColor = XLColor.FromHtml("#185B45");
    private static readonly XLColor AccentColor = XLColor.FromHtml("#0C7A5B");
    private static readonly XLColor LightGreen = XLColor.FromHtml("#E7F2ED");
    private static readonly XLColor LightGray = XLColor.FromHtml("#F2F4F2");
    private static readonly XLColor WarningColor = XLColor.FromHtml("#FFF1C7");

    public void Export(ParseResult data, string outputPath, ExportOptions options)
    {
        ArgumentNullException.ThrowIfNull(data);
        ArgumentException.ThrowIfNullOrWhiteSpace(outputPath);

        var fullPath = Path.GetFullPath(outputPath);
        var directory = Path.GetDirectoryName(fullPath);
        if (!string.IsNullOrWhiteSpace(directory))
            Directory.CreateDirectory(directory);

        if (!options.LegacyFormat)
        {
            InterfaceWorkbook.Save(data, fullPath, options);
            return;
        }
        if (data.LeafCount > 250_000)
            throw new InvalidOperationException("旧版分析报表最多支持 25 万个展开变量，请取消勾选旧版格式后导出完整对接表。");

        using var workbook = new XLWorkbook();
        workbook.Properties.Title = $"{data.Metadata.ProjectName} PLC 符号表";
        workbook.Properties.Subject = "InoProShop Symbolconfiguration XML 转换结果";
        workbook.Properties.Author = "PLC XML 转 Excel 工具";
        workbook.Properties.Comments = "由 InoProShop 符号配置 XML 自动生成";

        AddSummary(workbook, data);
        AddAllSymbolsSheet(workbook, data, options.CollapseLargeGroups);
        AddGroupSummary(workbook, data.Symbols);
        AddMappedSheet(workbook, data, options.CollapseLargeGroups);

        if (options.IncludeExpandedVariables)
            AddExpandedSheet(workbook, data.ExpandedVariables, options.CollapseLargeGroups);

        AddTypeSheet(workbook, data.Types);
        AddMemberSheet(workbook, data.Types.SelectMany(x => x.Members).Select(m =>
            data.Tree.DutComments.TryGetValue(m, out var text) ? m with { Comment = text } : m));

        if (options.CreateGroupSheets)
            AddGroupSheets(workbook, data.Symbols);
        if (data.Warnings.Count > 0)
            AddWarnings(workbook, data);
        if (data.UnmatchedComments.Count > 0)
            AddReport(workbook, "未匹配注释", UnmatchedComment.Headers, UnmatchedComment.Widths,
                data.UnmatchedComments.Select(c => c.Cells));
        if (data.DutChecks.Count > 0)
            AddReport(workbook, DutCheck.SheetName, DutCheck.Headers, DutCheck.Widths,
                data.DutChecks.Select(c => c.Cells));

        workbook.Worksheet("导出摘要").SetTabActive();
        workbook.SaveAs(fullPath, validate: true, evaluateFormulae: false);
    }

    private static void AddSummary(XLWorkbook workbook, ParseResult data)
    {
        var ws = workbook.Worksheets.Add("导出摘要");
        ws.ShowGridLines = false;
        ws.TabColor = AccentColor;

        ws.Cell("B2").Value = string.IsNullOrWhiteSpace(data.Metadata.ProjectName)
            ? "PLC 符号变量导出"
            : data.Metadata.ProjectName + " PLC 符号变量";
        ws.Range("B2:H2").Merge();
        ws.Cell("B2").Style.Font.SetBold().Font.SetFontSize(20).Font.SetFontColor(XLColor.FromHtml("#173D30"));
        ws.Range("B3:H3").Style.Border.BottomBorder = XLBorderStyleValues.Thin;
        ws.Range("B3:H3").Style.Border.BottomBorderColor = XLColor.FromHtml("#BFCBC4");
        ws.Cell("B5").Value = "项目资料";
        StyleSection(ws.Range("B5:D5"));

        var projectRows = new (string Label, string Value)[]
        {
            ("项目名称", data.Metadata.ProjectName),
            ("设备名称", data.Metadata.DeviceName),
            ("应用名称", data.Metadata.ApplicationName),
            ("开发环境", data.Metadata.Profile),
            ("导出版本", data.Metadata.ExportVersion),
            ("运行时版本", data.Metadata.RuntimeVersion),
            ("源文件", Path.GetFileName(data.Metadata.SourceFile)),
            ("转换时间", DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss", CultureInfo.InvariantCulture))
        };
        var row = 6;
        foreach (var item in projectRows)
        {
            ws.Cell(row, 2).Value = item.Label;
            ws.Cell(row, 2).Style.Font.SetBold().Font.SetFontColor(XLColor.FromHtml("#53635A"));
            ws.Range(row, 3, row, 4).Merge().Value = item.Value;
            row++;
        }

        ws.Cell("F5").Value = "导出统计";
        StyleSection(ws.Range("F5:H5"));
        var stats = new (string Label, int Value)[]
        {
            ("实际符号", data.Symbols.Count),
            ("映射符号", data.MappedSymbolCount),
            ("展开变量", data.ExpandedVariables.Count),
            ("变量分组", data.GroupCount),
            ("类型定义", data.Types.Count),
            ("结构体成员", data.Types.Sum(x => x.Members.Count)),
            ("解析提示", data.Warnings.Count)
        };
        row = 6;
        foreach (var item in stats)
        {
            ws.Cell(row, 6).Value = item.Label;
            ws.Cell(row, 7).Value = item.Value;
            ws.Cell(row, 7).Style.NumberFormat.Format = "#,##0";
            ws.Cell(row, 7).Style.Font.SetBold().Font.SetFontColor(AccentColor);
            row++;
        }

        ws.Cell("B16").Value = "工作表说明";
        StyleSection(ws.Range("B16:H16"));
        var notes = new[]
        {
            "全部符号：按“全局变量表 → 顶层变量 → 子变量”显示；数组和结构体可折叠展开。",
            "映射变量：按“全局变量表 → 顶层变量 → 叶子变量”显示映射地址、偏移和注释。",
            "展开变量：数组、结构体及结构体内数组均展开到单个索引项，并保留完整变量路径。",
            "Excel 左侧大纲可折叠整个全局变量表，也可单独折叠某个顶层变量的叶子明细。"
        };
        for (var i = 0; i < notes.Length; i++)
            ws.Range(17 + i, 2, 17 + i, 8).Merge().Value = notes[i];

        ws.Column(1).Width = 2;
        ws.Column(2).Width = 16;
        ws.Columns(3, 4).Width = 21;
        ws.Column(5).Width = 3;
        ws.Column(6).Width = 16;
        ws.Column(7).Width = 14;
        ws.Column(8).Width = 16;
        ws.Rows(17, 20).Height = 22;
        ws.SheetView.FreezeRows(3);
    }

    private static void AddSymbolSheet(
        XLWorkbook workbook,
        string sheetName,
        IEnumerable<PlcSymbol> symbols,
        string tableName,
        bool groupRows = false,
        bool collapseLargeGroups = false)
    {
        var rows = symbols.ToList();
        var ws = workbook.Worksheets.Add(sheetName);
        ws.TabColor = XLColor.FromHtml("#477A67");
        var headers = new[] { "序号", "全局变量表", "分类", "变量名称", "完整路径", "IEC 类型", "XML 类型名", "类型类别", "字节数", "访问权限", "映射地址", "有映射", "注释" };
        WriteHeaders(ws, headers);

        if (groupRows)
        {
            var lastRow = WriteGroupedRows(
                ws,
                rows.GroupBy(x => x.Group),
                headers.Length,
                (sheet, row, item) => WriteSymbolRow(sheet, row, item),
                items => $"符号：{items.Count:N0}，映射：{items.Count(x => x.HasMapping):N0}",
                collapseLargeGroups);
            FinishGroupedSheet(ws, headers.Length, lastRow);
        }
        else
        {
            var row = 2;
            foreach (var item in rows)
                WriteSymbolRow(ws, row++, item);
            FinishTable(ws, headers.Length, rows.Count, tableName);
        }

        SetWidths(ws, [8, 23, 13, 27, 50, 24, 34, 14, 10, 13, 20, 10, 42]);
    }

    private static void AddAllSymbolsSheet(XLWorkbook workbook, ParseResult data, bool collapseLargeGroups)
    {
        var ws = workbook.Worksheets.Add("全部符号");
        ws.TabColor = XLColor.FromHtml("#477A67");
        var headers = new[]
        {
            "序号", "全局变量表", "行类型", "分类", "顶层变量", "变量路径", "IEC 类型", "XML 类型名",
            "类型类别", "字节数", "访问权限", "原始映射地址", "相对字节偏移", "相对位偏移",
            "最终地址", "注释"
        };
        WriteHeaders(ws, headers);

        var leavesBySource = data.ExpandedVariables
            .GroupBy(x => x.SourceSymbol, StringComparer.Ordinal)
            .ToDictionary(x => x.Key, x => x.ToList(), StringComparer.Ordinal);
        var row = 2;
        foreach (var group in data.Symbols.GroupBy(x => x.Group))
        {
            var symbols = group.ToList();
            var childCount = symbols.Sum(symbol =>
                leavesBySource.TryGetValue(symbol.FullPath, out var leaves) && RequiresChildRows(symbol, leaves)
                    ? leaves.Count
                    : 0);
            var groupHeaderRow = row++;
            var groupHeader = ws.Range(groupHeaderRow, 1, groupHeaderRow, headers.Length);
            groupHeader.Merge();
            groupHeader.Value = $"全局变量表：{group.Key}，顶层变量：{symbols.Count:N0}，子变量：{childCount:N0}，映射：{symbols.Count(x => x.HasMapping):N0}";
            StyleGroupHeader(groupHeader);
            ws.Row(groupHeaderRow).Height = 24;

            var groupContentStart = row;
            var childRanges = new List<(int Start, int End, bool Collapse)>();
            foreach (var symbol in symbols)
            {
                WriteAllSymbolRow(ws, row, symbol);
                StyleTopLevelSymbolRow(ws.Range(row, 1, row, headers.Length));
                row++;

                if (!leavesBySource.TryGetValue(symbol.FullPath, out var leaves) || !RequiresChildRows(symbol, leaves))
                    continue;

                var childStart = row;
                for (var index = 0; index < leaves.Count; index++)
                    WriteAllSymbolChildRow(ws, row++, symbol, leaves[index], index + 1);
                var childEnd = row - 1;
                childRanges.Add((childStart, childEnd, collapseLargeGroups && leaves.Count >= LargeGroupThreshold));
                StyleDetailRange(ws.Range(childStart, 1, childEnd, headers.Length));
            }

            var groupContentEnd = row - 1;
            if (groupContentEnd >= groupContentStart)
            {
                var groupRows = ws.Rows(groupContentStart, groupContentEnd);
                groupRows.Group(1);
                if (collapseLargeGroups && groupContentEnd - groupContentStart + 1 >= LargeGroupThreshold)
                    groupRows.Hide();
            }

            foreach (var child in childRanges)
            {
                var childRows = ws.Rows(child.Start, child.End);
                childRows.Group(2);
                if (child.Collapse)
                    childRows.Hide();
            }
        }

        FinishGroupedSheet(ws, headers.Length, row - 1);
        SetWidths(ws, [8, 23, 12, 13, 28, 62, 26, 34, 14, 10, 13, 20, 16, 14, 28, 40]);
    }

    private static bool RequiresChildRows(PlcSymbol symbol, IReadOnlyList<ExpandedVariable> leaves) =>
        leaves.Count != 1 || !string.Equals(leaves[0].VariablePath, symbol.FullPath, StringComparison.Ordinal);

    private static void WriteAllSymbolRow(IXLWorksheet ws, int row, PlcSymbol item)
    {
        ws.Cell(row, 1).Value = item.Sequence;
        ws.Cell(row, 2).Value = item.Group;
        ws.Cell(row, 3).Value = "顶层变量";
        ws.Cell(row, 4).Value = item.Category;
        ws.Cell(row, 5).Value = item.Name;
        ws.Cell(row, 6).Value = item.FullPath;
        ws.Cell(row, 7).Value = item.IecType;
        ws.Cell(row, 8).Value = item.TypeName;
        ws.Cell(row, 9).Value = item.TypeClass;
        ws.Cell(row, 10).Value = item.Size;
        ws.Cell(row, 11).Value = item.Access;
        ws.Cell(row, 12).Value = item.DirectAddress;
        ws.Cell(row, 13).Value = 0;
        ws.Cell(row, 14).Value = 0;
        ws.Cell(row, 15).Value = item.DirectAddress;
        ws.Cell(row, 16).Value = item.Comment;
        if (item.HasMapping)
            ws.Range(row, 12, row, 15).Style.Fill.BackgroundColor = LightGreen;
    }

    private static void WriteAllSymbolChildRow(
        IXLWorksheet ws,
        int row,
        PlcSymbol symbol,
        ExpandedVariable item,
        int childSequence)
    {
        ws.Cell(row, 1).Value = $"{symbol.Sequence}.{childSequence}";
        ws.Cell(row, 2).Value = item.Group;
        ws.Cell(row, 3).Value = "子变量";
        ws.Cell(row, 4).Value = item.Category;
        ws.Cell(row, 5).Value = symbol.Name;
        ws.Cell(row, 6).Value = item.VariablePath;
        ws.Cell(row, 7).Value = item.IecType;
        ws.Cell(row, 9).Value = item.TypeClass;
        ws.Cell(row, 10).Value = item.Size;
        ws.Cell(row, 11).Value = item.Access;
        ws.Cell(row, 12).Value = item.BaseAddress;
        ws.Cell(row, 13).Value = item.RelativeByteOffset;
        ws.Cell(row, 14).Value = item.RelativeBitOffset;
        ws.Cell(row, 15).Value = item.CalculatedAddress;
        ws.Cell(row, 16).Value = item.Comment;
        if (!string.IsNullOrWhiteSpace(item.BaseAddress))
            ws.Range(row, 12, row, 15).Style.Fill.BackgroundColor = WarningColor;
    }

    private static void WriteSymbolRow(IXLWorksheet ws, int row, PlcSymbol item)
    {
        ws.Cell(row, 1).Value = item.Sequence;
        ws.Cell(row, 2).Value = item.Group;
        ws.Cell(row, 3).Value = item.Category;
        ws.Cell(row, 4).Value = item.Name;
        ws.Cell(row, 5).Value = item.FullPath;
        ws.Cell(row, 6).Value = item.IecType;
        ws.Cell(row, 7).Value = item.TypeName;
        ws.Cell(row, 8).Value = item.TypeClass;
        ws.Cell(row, 9).Value = item.Size;
        ws.Cell(row, 9).Style.NumberFormat.Format = "0";
        ws.Cell(row, 10).Value = item.Access;
        ws.Cell(row, 11).Value = item.DirectAddress;
        ws.Cell(row, 12).Value = item.HasMapping ? "是" : "否";
        ws.Cell(row, 13).Value = item.Comment;
        if (item.HasMapping)
            ws.Cell(row, 11).Style.Fill.BackgroundColor = LightGreen;
    }

    private static void AddGroupSummary(XLWorkbook workbook, IEnumerable<PlcSymbol> symbols)
    {
        var grouped = symbols.GroupBy(x => x.Group)
            .Select(x => new
            {
                Group = x.Key,
                Total = x.Count(),
                Mapped = x.Count(y => y.HasMapping),
                Input = x.Count(y => y.Category.Contains("输入", StringComparison.Ordinal)),
                Output = x.Count(y => y.Category.Contains("输出", StringComparison.Ordinal)),
                Types = string.Join("、", x.Select(y => y.IecType).Distinct().OrderBy(y => y).Take(12))
            })
            .OrderBy(x => x.Group, StringComparer.CurrentCulture)
            .ToList();
        var ws = workbook.Worksheets.Add("分组汇总");
        var headers = new[] { "序号", "全局变量表", "变量数", "映射变量数", "输入变量数", "输出变量数", "涉及 IEC 类型" };
        WriteHeaders(ws, headers);
        for (var i = 0; i < grouped.Count; i++)
        {
            var row = i + 2;
            ws.Cell(row, 1).Value = i + 1;
            ws.Cell(row, 2).Value = grouped[i].Group;
            ws.Cell(row, 3).Value = grouped[i].Total;
            ws.Cell(row, 4).Value = grouped[i].Mapped;
            ws.Cell(row, 5).Value = grouped[i].Input;
            ws.Cell(row, 6).Value = grouped[i].Output;
            ws.Cell(row, 7).Value = grouped[i].Types;
        }
        FinishTable(ws, headers.Length, grouped.Count, "GroupSummary");
        SetWidths(ws, [8, 30, 12, 15, 15, 15, 60]);
    }

    private static void AddMappedSheet(XLWorkbook workbook, ParseResult data, bool collapseLargeGroups)
    {
        var rows = data.ExpandedVariables.Where(x => !string.IsNullOrWhiteSpace(x.BaseAddress)).ToList();
        var ws = workbook.Worksheets.Add("映射变量");
        ws.TabColor = XLColor.FromHtml("#D79B2B");
        var headers = new[] { "序号", "全局变量表", "分类", "顶层变量", "展开变量路径", "IEC 类型", "字节数", "原始映射地址", "相对字节偏移", "相对位偏移", "最终地址", "访问权限", "注释" };
        WriteHeaders(ws, headers);
        var sequence = 1;
        var lastRow = WriteVariableHierarchyRows(
            ws,
            rows,
            headers.Length,
            (sheet, row, item) =>
            {
                sheet.Cell(row, 1).Value = sequence++;
                sheet.Cell(row, 2).Value = item.Group;
                sheet.Cell(row, 3).Value = item.Category;
                sheet.Cell(row, 4).Value = item.SourceSymbol;
                sheet.Cell(row, 5).Value = item.VariablePath;
                sheet.Cell(row, 6).Value = item.IecType;
                sheet.Cell(row, 7).Value = item.Size;
                sheet.Cell(row, 8).Value = item.BaseAddress;
                sheet.Cell(row, 9).Value = item.RelativeByteOffset;
                sheet.Cell(row, 10).Value = item.RelativeBitOffset;
                sheet.Cell(row, 11).Value = item.CalculatedAddress;
                sheet.Cell(row, 12).Value = item.Access;
                sheet.Cell(row, 13).Value = item.Comment;
                sheet.Range(row, 8, row, 11).Style.Fill.BackgroundColor = WarningColor;
            },
            items => $"叶子变量：{items.Count:N0}，顶层变量：{items.Select(x => x.SourceSymbol).Distinct(StringComparer.Ordinal).Count():N0}",
            collapseLargeGroups);
        FinishGroupedSheet(ws, headers.Length, lastRow);
        SetWidths(ws, [8, 24, 13, 46, 56, 24, 10, 20, 16, 14, 28, 13, 40]);
    }

    private static void AddExpandedSheet(XLWorkbook workbook, IReadOnlyList<ExpandedVariable> rows, bool collapseLargeGroups)
    {
        var ws = workbook.Worksheets.Add("展开变量");
        var headers = new[] { "序号", "全局变量表", "分类", "顶层变量", "展开变量路径", "IEC 类型", "类型类别", "字节数", "访问权限", "原始映射地址", "相对字节偏移", "相对位偏移", "最终地址", "注释" };
        WriteHeaders(ws, headers);
        var lastRow = WriteVariableHierarchyRows(
            ws,
            rows,
            headers.Length,
            (sheet, row, item) =>
            {
                sheet.Cell(row, 1).Value = item.Sequence;
                sheet.Cell(row, 2).Value = item.Group;
                sheet.Cell(row, 3).Value = item.Category;
                sheet.Cell(row, 4).Value = item.SourceSymbol;
                sheet.Cell(row, 5).Value = item.VariablePath;
                sheet.Cell(row, 6).Value = item.IecType;
                sheet.Cell(row, 7).Value = item.TypeClass;
                sheet.Cell(row, 8).Value = item.Size;
                sheet.Cell(row, 9).Value = item.Access;
                sheet.Cell(row, 10).Value = item.BaseAddress;
                sheet.Cell(row, 11).Value = item.RelativeByteOffset;
                sheet.Cell(row, 12).Value = item.RelativeBitOffset;
                sheet.Cell(row, 13).Value = item.CalculatedAddress;
                sheet.Cell(row, 14).Value = item.Comment;
            },
            items => $"叶子变量：{items.Count:N0}，顶层变量：{items.Select(x => x.SourceSymbol).Distinct(StringComparer.Ordinal).Count():N0}，带映射：{items.Count(x => !string.IsNullOrWhiteSpace(x.BaseAddress)):N0}",
            collapseLargeGroups);
        FinishGroupedSheet(ws, headers.Length, lastRow);
        SetWidths(ws, [8, 23, 13, 48, 60, 24, 14, 10, 13, 20, 16, 14, 28, 40]);
    }

    private static int WriteGroupedRows<T>(
        IXLWorksheet ws,
        IEnumerable<IGrouping<string, T>> groups,
        int columnCount,
        Action<IXLWorksheet, int, T> writeDetailRow,
        Func<IReadOnlyList<T>, string> groupSummary,
        bool collapseLargeGroups)
    {
        var row = 2;
        foreach (var group in groups)
        {
            var items = group.ToList();
            var groupHeaderRow = row++;
            var header = ws.Range(groupHeaderRow, 1, groupHeaderRow, columnCount);
            header.Merge();
            header.Value = $"全局变量表：{group.Key}，{groupSummary(items)}";
            StyleGroupHeader(header);
            ws.Row(groupHeaderRow).Height = 24;

            var detailStart = row;
            foreach (var item in items)
                writeDetailRow(ws, row++, item);
            var detailEnd = row - 1;

            if (detailEnd >= detailStart)
            {
                var collapse = collapseLargeGroups && items.Count >= LargeGroupThreshold;
                var detailRows = ws.Rows(detailStart, detailEnd);
                detailRows.Group(1);
                if (collapse)
                    detailRows.Hide();
                var detailRange = ws.Range(detailStart, 1, detailEnd, columnCount);
                detailRange.Style.Alignment.Vertical = XLAlignmentVerticalValues.Center;
                detailRange.Style.Border.BottomBorder = XLBorderStyleValues.Hair;
                detailRange.Style.Border.BottomBorderColor = XLColor.FromHtml("#E1E6E2");
            }
        }
        return row - 1;
    }

    private static int WriteVariableHierarchyRows(
        IXLWorksheet ws,
        IEnumerable<ExpandedVariable> source,
        int columnCount,
        Action<IXLWorksheet, int, ExpandedVariable> writeDetailRow,
        Func<IReadOnlyList<ExpandedVariable>, string> groupSummary,
        bool collapseLargeGroups)
    {
        var row = 2;
        foreach (var group in source.GroupBy(x => x.Group))
        {
            var items = group.ToList();
            var groupHeaderRow = row++;
            var groupHeader = ws.Range(groupHeaderRow, 1, groupHeaderRow, columnCount);
            groupHeader.Merge();
            groupHeader.Value = $"全局变量表：{group.Key}，{groupSummary(items)}";
            StyleGroupHeader(groupHeader);
            ws.Row(groupHeaderRow).Height = 24;

            var groupContentStart = row;
            var detailRanges = new List<(int Start, int End, bool Collapse)>();
            foreach (var variable in items.GroupBy(x => x.SourceSymbol))
            {
                var leaves = variable.ToList();
                var variableHeaderRow = row++;
                var variableHeader = ws.Range(variableHeaderRow, 1, variableHeaderRow, columnCount);
                variableHeader.Merge();
                variableHeader.Value = $"顶层变量：{GetVariableName(variable.Key)}，叶子变量：{leaves.Count:N0}，完整路径：{variable.Key}";
                StyleVariableHeader(variableHeader);

                var detailStart = row;
                foreach (var item in leaves)
                    writeDetailRow(ws, row++, item);
                var detailEnd = row - 1;

                if (detailEnd >= detailStart)
                {
                    detailRanges.Add((
                        detailStart,
                        detailEnd,
                        collapseLargeGroups && leaves.Count >= LargeGroupThreshold));
                    StyleDetailRange(ws.Range(detailStart, 1, detailEnd, columnCount));
                }
            }

            var groupContentEnd = row - 1;
            if (groupContentEnd >= groupContentStart)
            {
                var groupRows = ws.Rows(groupContentStart, groupContentEnd);
                groupRows.Group(1);
                if (collapseLargeGroups && items.Count >= LargeGroupThreshold)
                    groupRows.Hide();
            }

            foreach (var detail in detailRanges)
            {
                var detailRows = ws.Rows(detail.Start, detail.End);
                detailRows.Group(2);
                if (detail.Collapse)
                    detailRows.Hide();
            }
        }
        return row - 1;
    }

    private static string GetVariableName(string sourceSymbol)
    {
        var separator = sourceSymbol.LastIndexOf('.');
        return separator >= 0 && separator < sourceSymbol.Length - 1
            ? sourceSymbol[(separator + 1)..]
            : sourceSymbol;
    }

    private static void StyleDetailRange(IXLRange range)
    {
        range.Style.Alignment.Vertical = XLAlignmentVerticalValues.Center;
        range.Style.Border.BottomBorder = XLBorderStyleValues.Hair;
        range.Style.Border.BottomBorderColor = XLColor.FromHtml("#E1E6E2");
    }

    private static void FinishGroupedSheet(IXLWorksheet ws, int columnCount, int lastRow)
    {
        ws.ShowGridLines = false;
        ws.Outline.SummaryVLocation = XLOutlineSummaryVLocation.Top;
        if (lastRow <= 1)
            ws.Range(2, 1, 2, columnCount).Merge().Value = "没有数据";
    }

    private static void AddTypeSheet(XLWorkbook workbook, IReadOnlyList<PlcTypeDefinition> types)
    {
        var ws = workbook.Worksheets.Add("类型定义");
        var headers = new[] { "序号", "XML 类型名", "IEC 类型", "定义类别", "类型类别", "字节数", "基础类型", "POU 类别", "数组维度", "成员数" };
        WriteHeaders(ws, headers);
        for (var i = 0; i < types.Count; i++)
        {
            var item = types[i];
            var row = i + 2;
            ws.Cell(row, 1).Value = i + 1;
            ws.Cell(row, 2).Value = item.Name;
            ws.Cell(row, 3).Value = item.IecName;
            ws.Cell(row, 4).Value = item.Kind;
            ws.Cell(row, 5).Value = item.TypeClass;
            ws.Cell(row, 6).Value = item.Size;
            ws.Cell(row, 7).Value = item.BaseType ?? string.Empty;
            ws.Cell(row, 8).Value = item.PouClass ?? string.Empty;
            ws.Cell(row, 9).Value = string.Join(" × ", item.Dimensions.Select(x => $"[{x.Min}..{x.Max}]"));
            ws.Cell(row, 10).Value = item.Members.Count;
        }
        FinishTable(ws, headers.Length, types.Count, "TypeDefinitions");
        SetWidths(ws, [8, 38, 42, 16, 16, 10, 34, 18, 24, 10]);
    }

    private static void AddMemberSheet(XLWorkbook workbook, IEnumerable<PlcTypeMember> members)
    {
        var rows = members.ToList();
        var ws = workbook.Worksheets.Add("结构体成员");
        var headers = new[] { "序号", "所属类型", "成员名称", "成员类型", "变量类别", "字节偏移", "位偏移", "注释" };
        WriteHeaders(ws, headers);
        for (var i = 0; i < rows.Count; i++)
        {
            var row = i + 2;
            ws.Cell(row, 1).Value = i + 1;
            ws.Cell(row, 2).Value = rows[i].ParentType;
            ws.Cell(row, 3).Value = rows[i].Name;
            ws.Cell(row, 4).Value = rows[i].TypeName;
            ws.Cell(row, 5).Value = rows[i].VariableType;
            ws.Cell(row, 6).Value = rows[i].ByteOffset;
            ws.Cell(row, 7).Value = rows[i].BitOffset;
            ws.Cell(row, 8).Value = rows[i].Comment;
        }
        FinishTable(ws, headers.Length, rows.Count, "StructMembers");
        SetWidths(ws, [8, 42, 38, 40, 16, 14, 12, 42]);
    }

    private static void AddGroupSheets(XLWorkbook workbook, IEnumerable<PlcSymbol> symbols)
    {
        var usedNames = new HashSet<string>(workbook.Worksheets.Select(x => x.Name), StringComparer.OrdinalIgnoreCase);
        var tableIndex = 1;
        foreach (var group in symbols.GroupBy(x => x.Group).OrderBy(x => x.Key, StringComparer.CurrentCulture))
        {
            var sheetName = UniqueSheetName("组_" + group.Key, usedNames);
            AddSymbolSheet(workbook, sheetName, group, $"Group_{tableIndex++}");
        }
    }

    private static void AddWarnings(XLWorkbook workbook, ParseResult data)
    {
        var ws = workbook.Worksheets.Add("解析提示");
        WriteHeaders(ws, ["序号", "提示"]);
        for (var i = 0; i < data.Warnings.Count; i++)
        {
            ws.Cell(i + 2, 1).Value = i + 1;
            ws.Cell(i + 2, 2).Value = data.Warnings[i];
        }
        FinishTable(ws, 2, data.Warnings.Count, "ParseWarnings");
        SetWidths(ws, [8, 100]);
    }

    private static void AddReport(XLWorkbook workbook, string title, string[] headers, int[] widths, IEnumerable<string[]> rows)
    {
        var ws = workbook.Worksheets.Add(title);
        WriteHeaders(ws, headers);
        int row = 1;
        foreach (var cells in rows)
        {
            row++;
            for (var j = 0; j < cells.Length; j++) ws.Cell(row, j + 1).Value = cells[j];
        }
        ws.Range(1, 1, 1, headers.Length).Style.Fill.BackgroundColor = XLColor.FromHtml("#1F4E78");
        ws.Range(1, 1, row, headers.Length).SetAutoFilter();
        SetWidths(ws, widths.Select(w => (double)w).ToArray());
    }

    private static void WriteHeaders(IXLWorksheet ws, IReadOnlyList<string> headers)
    {
        for (var i = 0; i < headers.Count; i++)
            ws.Cell(1, i + 1).Value = headers[i];
        var range = ws.Range(1, 1, 1, headers.Count);
        range.Style.Fill.BackgroundColor = HeaderColor;
        range.Style.Font.SetBold().Font.SetFontColor(XLColor.White);
        range.Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
        range.Style.Alignment.Vertical = XLAlignmentVerticalValues.Center;
        range.Style.Alignment.WrapText = true;
        ws.Row(1).Height = 30;
        ws.SheetView.FreezeRows(1);
    }

    private static void FinishTable(IXLWorksheet ws, int columnCount, int dataCount, string tableName)
    {
        if (dataCount > 0)
        {
            var table = ws.Range(1, 1, dataCount + 1, columnCount).CreateTable(tableName);
            table.Theme = XLTableTheme.TableStyleMedium4;
            table.ShowAutoFilter = true;
            table.ShowRowStripes = true;
            ws.Range(2, 1, dataCount + 1, columnCount).Style.Alignment.Vertical = XLAlignmentVerticalValues.Center;
            ws.Range(2, 1, dataCount + 1, columnCount).Style.Alignment.WrapText = false;
        }
        else
        {
            ws.Range(2, 1, 2, columnCount).Merge().Value = "没有数据";
            ws.Range(2, 1, 2, columnCount).Style.Font.FontColor = XLColor.Gray;
        }
        ws.ShowGridLines = false;
    }

    private static void SetWidths(IXLWorksheet ws, IReadOnlyList<double> widths)
    {
        for (var i = 0; i < widths.Count; i++)
            ws.Column(i + 1).Width = widths[i];
    }

    private static void StyleSection(IXLRange range)
    {
        range.Style.Fill.BackgroundColor = LightGray;
        range.Style.Font.SetBold().Font.SetFontColor(XLColor.FromHtml("#304138"));
        range.Style.Border.BottomBorder = XLBorderStyleValues.Thin;
        range.Style.Border.BottomBorderColor = XLColor.FromHtml("#C7D0CA");
    }

    private static void StyleGroupHeader(IXLRange range)
    {
        range.Style.Fill.BackgroundColor = XLColor.FromHtml("#DCE9E2");
        range.Style.Font.SetBold().Font.SetFontColor(XLColor.FromHtml("#173D30"));
        range.Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Left;
        range.Style.Alignment.Vertical = XLAlignmentVerticalValues.Center;
        range.Style.Border.TopBorder = XLBorderStyleValues.Thin;
        range.Style.Border.TopBorderColor = XLColor.FromHtml("#AFC2B7");
        range.Style.Border.BottomBorder = XLBorderStyleValues.Thin;
        range.Style.Border.BottomBorderColor = XLColor.FromHtml("#AFC2B7");
    }

    private static void StyleVariableHeader(IXLRange range)
    {
        range.Style.Fill.BackgroundColor = XLColor.FromHtml("#F2F4F2");
        range.Style.Font.SetBold().Font.SetFontColor(XLColor.FromHtml("#304138"));
        range.Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Left;
        range.Style.Alignment.Vertical = XLAlignmentVerticalValues.Center;
        range.Style.Border.BottomBorder = XLBorderStyleValues.Thin;
        range.Style.Border.BottomBorderColor = XLColor.FromHtml("#D3DAD6");
    }

    private static void StyleTopLevelSymbolRow(IXLRange range)
    {
        range.Style.Fill.BackgroundColor = XLColor.FromHtml("#F2F4F2");
        range.Style.Font.SetBold().Font.SetFontColor(XLColor.FromHtml("#304138"));
        range.Style.Alignment.Vertical = XLAlignmentVerticalValues.Center;
        range.Style.Border.BottomBorder = XLBorderStyleValues.Thin;
        range.Style.Border.BottomBorderColor = XLColor.FromHtml("#D3DAD6");
    }

    internal static string UniqueSheetName(string requested, ISet<string> used)
    {
        var invalid = new HashSet<char>(['[', ']', ':', '*', '?', '/', '\\']);
        var clean = new string(requested.Where(c => !invalid.Contains(c)).ToArray()).Trim().Trim('\'');
        if (string.IsNullOrWhiteSpace(clean)) clean = "分组";
        if (clean.Length > 31) clean = clean[..31];
        var candidate = clean;
        var suffix = 2;
        while (!used.Add(candidate))
        {
            var tail = "_" + suffix++;
            candidate = clean[..Math.Min(clean.Length, 31 - tail.Length)] + tail;
        }
        return candidate;
    }
}
