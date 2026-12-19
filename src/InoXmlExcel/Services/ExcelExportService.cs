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

        using var workbook = new XLWorkbook();
        workbook.Properties.Title = $"{data.Metadata.ProjectName} PLC 符号表";
        workbook.Properties.Subject = "InoProShop Symbolconfiguration XML 转换结果";
        workbook.Properties.Author = "PLC XML 转 Excel 工具";
        workbook.Properties.Comments = "由 InoProShop 符号配置 XML 自动生成";

        AddSummary(workbook, data);
        AddSymbolSheet(workbook, "全部符号", data.Symbols, "AllSymbols", groupRows: true, options.CollapseLargeGroups);
        AddGroupSummary(workbook, data.Symbols);
        AddMappedSheet(workbook, data, options.CollapseLargeGroups);

        if (options.IncludeExpandedVariables)
            AddExpandedSheet(workbook, data.ExpandedVariables, options.CollapseLargeGroups);

        AddTypeSheet(workbook, data.Types);
        AddMemberSheet(workbook, data.Types.SelectMany(x => x.Members));

        if (options.CreateGroupSheets)
            AddGroupSheets(workbook, data.Symbols);
        if (data.Warnings.Count > 0)
            AddWarnings(workbook, data.Warnings);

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
            "全部符号：XML NodeList 中所有带 type 属性的实际变量，按 PLC 分组显示。",
            "映射变量：集中列出 directaddress 及其展开成员，按分组显示并保留注释。",
            "展开变量：将数组和结构体递归展开到叶子字段，并显示相对偏移与注释。",
            "分组标题下的明细可通过 Excel 左侧 + / - 折叠或展开；大组可默认折叠。"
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
        var headers = new[] { "序号", "分组", "分类", "变量名称", "完整路径", "IEC 类型", "XML 类型名", "类型类别", "字节数", "访问权限", "映射地址", "有映射", "注释" };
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
        var headers = new[] { "序号", "分组", "变量数", "映射变量数", "输入变量数", "输出变量数", "涉及 IEC 类型" };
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
        var headers = new[] { "序号", "分组", "分类", "源符号", "展开变量路径", "IEC 类型", "字节数", "原始映射地址", "相对字节偏移", "相对位偏移", "计算地址/偏移表达式", "访问权限", "注释" };
        WriteHeaders(ws, headers);
        var sequence = 1;
        var lastRow = WriteGroupedRows(
            ws,
            rows.GroupBy(x => x.Group),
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
            items => $"映射变量：{items.Count:N0}",
            collapseLargeGroups);
        FinishGroupedSheet(ws, headers.Length, lastRow);
        SetWidths(ws, [8, 24, 13, 46, 56, 24, 10, 20, 16, 14, 28, 13, 40]);
    }

    private static void AddExpandedSheet(XLWorkbook workbook, IReadOnlyList<ExpandedVariable> rows, bool collapseLargeGroups)
    {
        var ws = workbook.Worksheets.Add("展开变量");
        var headers = new[] { "序号", "分组", "分类", "源符号", "展开变量路径", "IEC 类型", "类型类别", "字节数", "访问权限", "原始映射地址", "相对字节偏移", "相对位偏移", "计算地址/偏移表达式", "注释" };
        WriteHeaders(ws, headers);
        var lastRow = WriteGroupedRows(
            ws,
            rows.GroupBy(x => x.Group),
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
            items => $"展开变量：{items.Count:N0}，带映射：{items.Count(x => !string.IsNullOrWhiteSpace(x.BaseAddress)):N0}",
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
            header.Value = $"分组：{group.Key}，{groupSummary(items)}";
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
        var headers = new[] { "序号", "所属类型", "成员名称", "成员类型", "变量类别", "字节偏移", "位偏移" };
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
        }
        FinishTable(ws, headers.Length, rows.Count, "StructMembers");
        SetWidths(ws, [8, 42, 38, 40, 16, 14, 12]);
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

    private static void AddWarnings(XLWorkbook workbook, IReadOnlyList<string> warnings)
    {
        var ws = workbook.Worksheets.Add("解析提示");
        WriteHeaders(ws, ["序号", "提示"]);
        for (var i = 0; i < warnings.Count; i++)
        {
            ws.Cell(i + 2, 1).Value = i + 1;
            ws.Cell(i + 2, 2).Value = warnings[i];
        }
        FinishTable(ws, 2, warnings.Count, "ParseWarnings");
        SetWidths(ws, [8, 100]);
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

    private static string UniqueSheetName(string requested, ISet<string> used)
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
