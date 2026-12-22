using System.Globalization;
using System.Text;
using System.Xml;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using InoXmlExcel.Models;

namespace InoXmlExcel.Services;

// Write inline strings directly to the sheet part so a million paths do not
// accumulate in a shared string table or an in-memory worksheet.
internal static class InterfaceWorkbook
{
    private const int MaxRows = 1_048_576;
    private const int MaxLevel = 7;
    private static readonly string[] Headers = ["变量名", "数据类型", "类型归属", "注释", "完整路径", "地址"];
    private static readonly int[] Widths = [41, 43, 15, 80, 62, 17];

    public static void Save(ParseResult data, string path, ExportOptions options)
    {
        var temp = path + "." + Guid.NewGuid().ToString("N") + ".tmp";
        try
        {
            using (var file = SpreadsheetDocument.Create(temp, SpreadsheetDocumentType.Workbook))
            {
                var book = file.AddWorkbookPart();
                var sheets = new Sheets();
                book.Workbook = new Workbook(new BookViews(new WorkbookView { ActiveTab = 0 }), sheets);
                book.AddNewPart<WorkbookStylesPart>().Stylesheet = Styles();
                var used = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
                void Write(string title, IEnumerable<PlcSymbol> source)
                {
                    Sheet? sheet = null;
                    try
                    {
                        foreach (var group in source.GroupBy(x => x.Group))
                        {
                            var needHeader = true;
                            foreach (var symbol in group)
                            {
                                long rows = options.IncludeExpandedVariables ? data.Tree.Measure(symbol.TypeName).Rows : 1;
                                if (sheet != null && sheet.Count + rows + (needHeader ? 1 : 0) > MaxRows)
                                {
                                    sheet.Dispose();
                                    sheet = null;
                                    needHeader = true;
                                }
                                sheet ??= new Sheet(book, sheets, ExcelExportService.UniqueSheetName(title, used));
                                if (needHeader) sheet.Group(group.Key);
                                needHeader = false;
                                var hideBelow = int.MaxValue;
                                foreach (var row in data.Tree.Rows(symbol))
                                {
                                    if (sheet.Count == MaxRows)
                                    {
                                        sheet.Dispose();
                                        sheet = new Sheet(book, sheets, ExcelExportService.UniqueSheetName(title, used));
                                        sheet.Group(group.Key);
                                        hideBelow = int.MaxValue;
                                    }
                                    if (row.Depth <= hideBelow) hideBelow = int.MaxValue;
                                    var collapse = options.IncludeExpandedVariables && options.CollapseLargeGroups
                                        && row.Depth == 1 && row.Descendants >= ExcelExportService.LargeGroupThreshold;
                                    sheet.Detail(row, row.Depth > hideBelow, collapse);
                                    if (collapse) hideBelow = row.Depth;
                                    if (!options.IncludeExpandedVariables) break;
                                }
                            }
                        }
                        sheet ??= new Sheet(book, sheets, ExcelExportService.UniqueSheetName(title, used));
                    }
                    finally { sheet?.Dispose(); }
                }

                // Keep normal variables together when large unmapped function blocks
                // alone would force the interface list to spill onto another sheet.
                var symbols = data.Symbols;
                var total = symbols.Sum(x => data.Tree.Measure(x.TypeName).Rows) + data.GroupCount + 1;
                var overflow = options.IncludeExpandedVariables && total > MaxRows
                    ? symbols.Where(x => !x.HasMapping && data.Tree.Measure(x.TypeName).Rows > MaxRows / 4).ToList()
                    : [];
                if (overflow.Count == symbols.Count) overflow.Clear();
                Write("上位机对接", symbols.Where(x => !overflow.Contains(x)));
                if (overflow.Count != 0) Write("上位机对接", overflow);
                if (options.CreateGroupSheets)
                    foreach (var group in symbols.GroupBy(x => x.Group)) Write("组_" + group.Key, group);
                if (data.UnmatchedComments.Count > 0)
                    WriteReport(book, sheets, used, "未匹配注释", UnmatchedComment.Headers, UnmatchedComment.Widths,
                        data.UnmatchedComments.Select(c => c.Cells));
                for (int start = 0; start < data.DutChecks.Count; start += MaxRows - 1)
                    WriteReport(book, sheets, used, DutCheck.SheetName, DutCheck.Headers, DutCheck.Widths,
                        data.DutChecks.Skip(start).Take(MaxRows - 1).Select(c => c.Cells));
            }
            File.Move(temp, path, overwrite: true);
        }
        finally { File.Delete(temp); }
    }

    private static void WriteReport(
        WorkbookPart book, Sheets sheets, ISet<string> used, string title, string[] headers, int[] widths,
        IEnumerable<string[]> rows)
    {
        var part = book.AddNewPart<WorksheetPart>();
        sheets.Append(new DocumentFormat.OpenXml.Spreadsheet.Sheet
        {
            Id = book.GetIdOfPart(part),
            SheetId = (uint)sheets.ChildElements.Count + 1,
            Name = ExcelExportService.UniqueSheetName(title, used)
        });
        using var xml = XmlWriter.Create(part.GetStream(FileMode.Create, FileAccess.Write),
            new XmlWriterSettings { Encoding = new UTF8Encoding(false), CloseOutput = true });
        const string ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
        xml.WriteStartDocument();
        xml.WriteStartElement("worksheet", ns);
        xml.WriteStartElement("sheetViews");
        xml.WriteStartElement("sheetView");
        xml.WriteAttributeString("workbookViewId", "0");
        xml.WriteStartElement("pane");
        xml.WriteAttributeString("ySplit", "1");
        xml.WriteAttributeString("topLeftCell", "A2");
        xml.WriteAttributeString("activePane", "bottomLeft");
        xml.WriteAttributeString("state", "frozen");
        xml.WriteEndElement();
        xml.WriteEndElement();
        xml.WriteEndElement();
        xml.WriteStartElement("cols");
        for (var i = 0; i < headers.Length; i++)
        {
            xml.WriteStartElement("col");
            xml.WriteAttributeString("min", (i + 1).ToString(CultureInfo.InvariantCulture));
            xml.WriteAttributeString("max", (i + 1).ToString(CultureInfo.InvariantCulture));
            xml.WriteAttributeString("width", widths[i].ToString(CultureInfo.InvariantCulture));
            xml.WriteAttributeString("customWidth", "1");
            xml.WriteEndElement();
        }
        xml.WriteEndElement();
        xml.WriteStartElement("sheetData");
        WriteReportRow(xml, 1, headers, true);
        int row = 1;
        foreach (var cells in rows) WriteReportRow(xml, ++row, cells, false);
        xml.WriteEndElement();
        xml.WriteStartElement("autoFilter");
        xml.WriteAttributeString("ref", $"A1:{(char)('A' + headers.Length - 1)}{row}");
        xml.WriteEndElement();
        xml.WriteEndElement();
        xml.WriteEndDocument();
    }

    private static void WriteReportRow(XmlWriter xml, int row, IReadOnlyList<string> cells, bool header)
    {
        xml.WriteStartElement("row");
        xml.WriteAttributeString("r", row.ToString(CultureInfo.InvariantCulture));
        for (var i = 0; i < cells.Count; i++)
        {
            xml.WriteStartElement("c");
            xml.WriteAttributeString("r", ((char)('A' + i)).ToString() + row);
            if (header) xml.WriteAttributeString("s", "1");
            if (cells[i].Length > 0)
            {
                xml.WriteAttributeString("t", "inlineStr");
                xml.WriteStartElement("is");
                xml.WriteElementString("t", cells[i]);
                xml.WriteEndElement();
            }
            xml.WriteEndElement();
        }
        xml.WriteEndElement();
    }

    private static Stylesheet Styles()
    {
        static Font FontFor(string color, bool bold)
        {
            var font = new Font();
            if (bold) font.Append(new Bold());
            font.Append(new FontSize { Val = 10 }, new Color { Rgb = "FF" + color },
                new FontName { Val = "微软雅黑" });
            return font;
        }
        static Fill Solid(string color) => new(new PatternFill(
            new ForegroundColor { Rgb = "FF" + color }, new BackgroundColor { Indexed = 64 })
            { PatternType = PatternValues.Solid });
        var fonts = new Fonts(FontFor("102C4B", false), FontFor("FFFFFF", true), FontFor("102C4B", true));
        var fills = new Fills(new Fill(new PatternFill { PatternType = PatternValues.None }),
            new Fill(new PatternFill { PatternType = PatternValues.Gray125 }),
            Solid("1F4E78"), Solid("DCE6F1"), Solid("F3F6FA"));
        var formats = new CellFormats(new CellFormat());
        // Each depth has one style per column. -1 is the header and 0 is a GVL.
        for (int level = -1; level <= MaxLevel; level++)
        for (int col = 0; col < 6; col++)
        {
            bool center = level == -1 || col == 2;
            var alignment = new Alignment
            {
                Vertical = VerticalAlignmentValues.Center,
                Horizontal = center ? HorizontalAlignmentValues.Center : HorizontalAlignmentValues.Left,
                WrapText = col != 5
            };
            if (level > 0 && !center) alignment.Indent = (uint)(col == 5 ? 1 : level);
            formats.Append(new CellFormat(alignment)
            {
                FontId = level <= 0 ? 1U : level == 1 ? 2U : 0U,
                FillId = level <= 0 ? 2U : level == 1 ? 3U : level == 2 ? 4U : 0U,
                BorderId = 0, FormatId = 0, ApplyFont = true, ApplyFill = true, ApplyAlignment = true
            });
        }
        return new Stylesheet(fonts, fills, new Borders(new Border()),
            new CellStyleFormats(new CellFormat()), formats,
            new CellStyles(new CellStyle { Name = "Normal", FormatId = 0, BuiltinId = 0 }));
    }

    private sealed class Sheet : IDisposable
    {
        private const string Ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
        private readonly XmlWriter _xml;
        public int Count { get; private set; }

        public Sheet(WorkbookPart book, Sheets sheets, string name)
        {
            var part = book.AddNewPart<WorksheetPart>();
            sheets.Append(new DocumentFormat.OpenXml.Spreadsheet.Sheet
                { Id = book.GetIdOfPart(part), SheetId = (uint)sheets.ChildElements.Count + 1, Name = name });
            _xml = XmlWriter.Create(part.GetStream(FileMode.Create, FileAccess.Write),
                new XmlWriterSettings { Encoding = new UTF8Encoding(false), CloseOutput = true });
            _xml.WriteStartDocument();
            _xml.WriteStartElement("worksheet", Ns);
            _xml.WriteStartElement("sheetPr");
            Empty("outlinePr", ("summaryBelow", "0"));
            _xml.WriteEndElement();
            _xml.WriteStartElement("sheetViews");
            _xml.WriteStartElement("sheetView");
            _xml.WriteAttributeString("workbookViewId", "0");
            Empty("pane", ("ySplit", "1"), ("topLeftCell", "A2"), ("activePane", "bottomLeft"), ("state", "frozen"));
            Empty("selection", ("pane", "bottomLeft"), ("activeCell", "A2"), ("sqref", "A2"));
            _xml.WriteEndElement();
            _xml.WriteEndElement();
            Empty("sheetFormatPr", ("defaultRowHeight", "15"), ("outlineLevelRow", "7"));
            _xml.WriteStartElement("cols");
            for (int i = 0; i < Widths.Length; i++)
            {
                var col = (i + 1).ToString(CultureInfo.InvariantCulture);
                Empty("col", ("min", col), ("max", col), ("width", Widths[i].ToString(CultureInfo.InvariantCulture)), ("customWidth", "1"));
            }
            _xml.WriteEndElement();
            _xml.WriteStartElement("sheetData");
            WriteRow(-1, false, false, Headers);
        }

        private void Empty(string tag, params (string Name, string Value)[] attributes)
        {
            _xml.WriteStartElement(tag);
            foreach (var (name, value) in attributes) _xml.WriteAttributeString(name, value);
            _xml.WriteEndElement();
        }

        public void Group(string group) => WriteRow(0, false, false, [group, "", "", "", group, ""]);

        public void Detail(VariableRow item, bool hidden, bool collapsed) =>
            WriteRow(Math.Min(item.Depth, MaxLevel), hidden, collapsed,
                [item.Name, item.Type, item.Kind, item.Comment, item.Path, item.Address]);

        private void WriteRow(int level, bool hidden, bool collapsed, string[] cells)
        {
            string number = (++Count).ToString(CultureInfo.InvariantCulture);
            _xml.WriteStartElement("row");
            _xml.WriteAttributeString("r", number);
            if (level > 0) _xml.WriteAttributeString("outlineLevel", level.ToString(CultureInfo.InvariantCulture));
            if (hidden) _xml.WriteAttributeString("hidden", "1");
            if (collapsed) _xml.WriteAttributeString("collapsed", "1");
            int height = level switch { -1 => 22, 0 => 19, 1 => 17, _ => 15 };
            for (int c = 0; c < 5; c++)
            {
                int width = Math.Max(10, Widths[c] - (c == 2 ? 0 : 3 * level) - 2);
                int units = 0, lines = 0;
                foreach (var ch in cells[c])
                {
                    if (ch == '\n')
                    {
                        lines += Math.Max(1, (units + width - 1) / width);
                        units = 0;
                    }
                    else if (ch != '\r') units += ch > 127 ? 2 : 1;
                }
                lines += (units + width - 1) / width;
                height = Math.Max(height, Math.Min(405, lines * 15));
            }
            if (height != 15)
            {
                _xml.WriteAttributeString("ht", height.ToString(CultureInfo.InvariantCulture));
                _xml.WriteAttributeString("customHeight", "1");
            }
            for (int c = 0; c < 6; c++)
            {
                _xml.WriteStartElement("c");
                _xml.WriteAttributeString("r", (char)('A' + c) + number);
                _xml.WriteAttributeString("s", (1 + (level + 1) * 6 + c).ToString(CultureInfo.InvariantCulture));
                if (cells[c].Length > 0)
                {
                    _xml.WriteAttributeString("t", "inlineStr");
                    _xml.WriteStartElement("is");
                    _xml.WriteElementString("t", cells[c]);
                    _xml.WriteEndElement();
                }
                _xml.WriteEndElement();
            }
            _xml.WriteEndElement();
        }

        public void Dispose()
        {
            _xml.WriteEndElement();
            Empty("autoFilter", ("ref", $"A1:F{Count}"));
            _xml.WriteEndElement();
            _xml.Dispose();
        }
    }
}
