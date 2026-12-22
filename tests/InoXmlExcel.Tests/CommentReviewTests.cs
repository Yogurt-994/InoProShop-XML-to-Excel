using ClosedXML.Excel;
using InoXmlExcel.Models;
using InoXmlExcel.Services;

namespace InoXmlExcel.Tests;

public sealed class CommentReviewTests : IDisposable
{
    private readonly string _dir = Directory.CreateTempSubdirectory("ino-review-").FullName;
    private string Xml => Path.Combine(_dir, "test.xml");
    private string Excel => Path.Combine(_dir, "notes.xlsx");
    private string Output => Path.Combine(_dir, "output.xlsx");
    private readonly InoSymbolParser _parser = new();

    public CommentReviewTests()
    {
        File.WriteAllText(Xml, """
            <Symbolconfiguration><TypeList>
            <TypeSimple name="T_BOOL" iecname="BOOL" size="1"/>
            <TypeArray name="Flags" basetype="T_BOOL" iecname="ARRAY [1..2] OF BOOL" size="2"><ArrayDim minrange="1" maxrange="2"/></TypeArray>
            <TypeUserDef name="T_Zone" iecname="Zone" size="4" pouclass="STRUCTURE">
            <UserDefElement iecname="RunBtn" type="Flags" byteoffset="2"/>
            <UserDefElement iecname="ManulTime" type="T_BOOL" byteoffset="0"/>
            </TypeUserDef></TypeList>
            <NodeList><Node name="Application"><Node name="GVL">
            <Node name="Unit" type="T_Zone" directaddress="%MB100"/>
            <Node name="Other" type="T_Zone" directaddress="%MB200"/>
            </Node></Node></NodeList></Symbolconfiguration>
            """);
    }

    private ParseResult Import(params (string Path, string Text)[] entries)
    {
        using var book = new XLWorkbook();
        var sheet = book.AddWorksheet("GVL");
        sheet.Cell(1, 1).Value = "名称";
        sheet.Cell(1, 2).Value = "注释";
        int row = 2;
        foreach (var entry in entries)
        {
            sheet.Cell(row, 1).Value = entry.Path;
            sheet.Cell(row++, 2).Value = entry.Text;
        }
        book.SaveAs(Excel);
        return _parser.Parse(Xml, Excel);
    }

    [Fact]
    public void ConfirmedAlias_RestoresOnlyForSameSourceAndTarget_AndCanBeRevoked()
    {
        var data = Import(("Unit.RunButton[2]", "启动"));
        var note = Assert.Single(data.UnmatchedComments);
        Assert.Equal("GVL.Unit.RunBtn[2]", note.CandidatePath);
        Assert.Equal("%MB103", note.Address);
        Assert.All(data.ExpandedVariables, r => Assert.Empty(r.Comment));
        AliasStore.Save(data, new HashSet<UnmatchedComment> { note });
        Assert.Equal("%MB103", Assert.Single(data.ExpandedVariables, r => r.Comment == "启动").CalculatedAddress);
        Assert.Empty(data.Warnings);
        var restored = _parser.Parse(Xml, Excel);
        Assert.Single(restored.AcceptedComments);
        Assert.Empty(restored.UnmatchedComments);
        Assert.Contains("1 / 1", restored.CommentSummary);
        var source = File.ReadAllText(Xml);
        File.WriteAllText(Xml, source.Replace("%MB100", "%MB110"));
        Assert.Empty(_parser.Parse(Xml, Excel).AcceptedComments);
        File.WriteAllText(Xml, source);
        Assert.Empty(Import(("Unit.RunButton[2]", "内容已变")).AcceptedComments);
        AliasStore.Save(restored, new HashSet<UnmatchedComment>());
        Assert.All(restored.ExpandedVariables, r => Assert.Empty(r.Comment));
        Assert.Empty(Import(("Unit.RunButton[2]", "启动")).AcceptedComments);
    }

    [Fact]
    public void AmbiguousAliases_OccupiedVariables_AndOutOfRangeIndicesAreBlocked()
    {
        var data = Import(("Unit.ManualTime", "手动时间"), ("Unit.ManulTim", "工时"),
            ("Unit.RunButton[1]", "启动"), ("Unit.RunBtn[1]", "原文"), ("Unit.RunButton[3]", "越界"));
        Assert.Equal(4, data.UnmatchedComments.Count);
        Assert.All(data.UnmatchedComments, n => Assert.False(n.CanAccept));
        Assert.Equal(2, data.UnmatchedComments.Count(n => n.Reason.Contains("同一候选")));
        Assert.Equal("原文", Assert.Single(data.MatchedComments).Comment);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void BothExports_KeepPendingItems_AndWriteAcceptedTextOnlyOnItsOwnInstance(bool legacy)
    {
        var data = Import(("Unit.ManualTime", "手动时间"), ("Unit.Missing", "缺失"));
        var note = Assert.Single(data.UnmatchedComments, n => n.CanAccept);
        Assert.Empty(data.AcceptedComments);
        data.SetAccepted(note, true);
        new ExcelExportService().Export(data, Output, new ExportOptions(LegacyFormat: legacy));
        using var book = new XLWorkbook(Output);
        var sheet = book.Worksheet("未匹配注释");
        Assert.Equal(2, sheet.RowsUsed().Count());
        Assert.Equal("Unit.Missing", sheet.Cell("B2").GetString());
        Assert.Equal("待核查", sheet.Cell("D2").GetString());
        Assert.Equal("处理建议", sheet.Cell("I1").GetString());
        Assert.True(sheet.AutoFilter.IsEnabled);
        Assert.Contains(book.Worksheets, ws => ws.CellsUsed().Any(c => c.GetString() == "手动时间"));
        Assert.Equal("Application.GVL.Unit.ManulTime", Assert.Single(data.ExpandedVariables, r => r.Comment == "手动时间").VariablePath);
    }

    [Theory]
    [InlineData(".st", "TYPE Zone : STRUCT (*备注*) bFlag : ARRAY [1..2] OF BOOL; END_STRUCT END_TYPE")]
    [InlineData(".xml", "<project><dataType name='Zone'><baseType><struct><variable name='bFlag'><type><array><dimension lower='1' upper='2'/><baseType><BOOL/></baseType></array></type></variable></struct></baseType></dataType></project>")]
    public void Dut_ProvidesBoundCheckedTypesWithoutCreatingRowsOrAddresses(string extension, string source)
    {
        var original = Import(("Unit.bFlag[1]", "有效"), ("Unit.bFlag[3]", "越界"));
        var dut = Path.Combine(_dir, "definitions" + extension);
        File.WriteAllText(dut, source);
        var data = _parser.Parse(Xml, Excel, dut);
        var check = Assert.Single(data.UnmatchedComments, n => n.DutVerified);
        Assert.Equal("BOOL", check.TargetType);
        Assert.Empty(check.Address);
        Assert.Equal("有效", check.Comment);
        Assert.False(check.CanAccept);
        Assert.Equal(original.ExpandedVariables.ToArray(), data.ExpandedVariables.ToArray());
    }

    [Fact]
    public void XmlAlias_IsNeverAutoAppliedBeforeConfirmation()
    {
        File.WriteAllText(Xml, File.ReadAllText(Xml).Replace("directaddress=\"%MB100\"/>", """
            directaddress="%MB100"><Comment><![CDATA[<GrpComment><GrpComment_zh-cn><Sub/>{k:["manualtime"],s:{0:"手动时间"}}</GrpComment_zh-cn></GrpComment>]]></Comment></Node>
            """));
        var data = _parser.Parse(Xml);
        var item = Assert.Single(data.UnmatchedComments);
        Assert.True(item.CanAccept);
        Assert.All(data.ExpandedVariables, r => Assert.Empty(r.Comment));
        data.SetAccepted(item, true);
        Assert.Equal("%MB100", Assert.Single(data.ExpandedVariables, r => r.Comment == "手动时间").CalculatedAddress);
        data.SetAccepted(item, false);
        Assert.All(data.ExpandedVariables, r => Assert.Empty(r.Comment));
    }

    [Fact]
    public void MultiTable_MergesUniqueRowsAndRejectsConflictsRegardlessOfOrder()
    {
        Import(("Unit.RunBtn[1]", "第一项"), ("Unit.RunBtn[2]", "第二项"), ("Unit.ManulTime", "原值"));
        var first = Path.Combine(_dir, "first.xlsx");
        File.Move(Excel, first);
        Import(("Other.RunBtn[1]", "另一个实例"), ("unit.runbtn[2]", "第二项"), ("Unit.ManulTime", "冲突值"));
        var data = _parser.ParseMany(Xml, [Excel, first, Excel], []);
        Assert.Equal(4, data.ExternalCount);
        Assert.Equal(3, data.MatchedComments.Count);
        Assert.Contains(data.MatchedComments, n => n.DirectAddress == "%MB102" && n.Comment == "第一项");
        Assert.Contains(data.MatchedComments, n => n.DirectAddress == "%MB202" && n.Comment == "另一个实例");
        var conflict = Assert.Single(data.UnmatchedComments);
        Assert.False(conflict.CanAccept);
        Assert.Contains("first.xlsx", conflict.Source);
        Assert.Contains("notes.xlsx", conflict.Source);
        Assert.Contains("原值", conflict.Comment);
        Assert.Contains("冲突值", conflict.Comment);
        var reversed = _parser.ParseMany(Xml, [first, Excel], []);
        Assert.Equal(data.ExpandedVariables.ToArray(), reversed.ExpandedVariables.ToArray());
        Assert.Equal(conflict, Assert.Single(reversed.UnmatchedComments));
        new ExcelExportService().Export(data, Output, new ExportOptions());
        using var book = new XLWorkbook(Output);
        Assert.Equal(conflict.Source, book.Worksheet("未匹配注释").Cell("A2").GetString());
        Assert.Equal("原值", Assert.Single(_parser.Parse(Xml, first).ExpandedVariables, r => r.CalculatedAddress == "%MB100").Comment);
    }

    [Fact]
    public void MultiDut_MixesFormatsAndResolvesReferencesAcrossFiles()
    {
        Import(("Unit.Child[2].Ready", "就绪"), ("Unit.Child[0].Ready", "越界"));
        var parent = Path.Combine(_dir, "parent.st");
        var child = Path.Combine(_dir, "child.xml");
        File.WriteAllText(parent, "TYPE Zone : STRUCT Child : ARRAY [1..2] OF ChildType; END_STRUCT END_TYPE");
        File.WriteAllText(child, "<project><dataType name='ChildType'><baseType><struct><variable name='Ready'><type><BOOL/></type></variable></struct></baseType></dataType></project>");
        var data = _parser.ParseMany(Xml, [Excel], [child, parent, child]);
        var verified = Assert.Single(data.UnmatchedComments, x => x.DutVerified);
        Assert.Equal("就绪", verified.Comment);
        Assert.Equal("BOOL", verified.TargetType);
        Assert.Empty(verified.Address);
        Assert.DoesNotContain(_parser.ParseMany(Xml, [Excel], [parent]).UnmatchedComments, x => x.DutVerified);
        var files = ImportFiles.FromDrop([parent, Excel, child, Xml], null);
        Assert.Equal(Xml, files.Xml);
        Assert.Equal(2, files.Duts.Length);
        Assert.Single(files.Comments);
    }

    [Fact]
    public void MultiDut_ConflictsBlockFuzzyMatchingAndPreserveUnrelatedFields()
    {
        Import(("Unit.ManualTime", "手动时间"), ("Unit.Ready", "就绪"));
        var a = Path.Combine(_dir, "a.st");
        var b = Path.Combine(_dir, "b.dut");
        File.WriteAllText(a, "TYPE Zone : STRUCT ManualTime : BOOL; Ready : BOOL; END_STRUCT END_TYPE");
        File.WriteAllText(b, "TYPE Zone : STRUCT ManualTime : INT; Ready : bool; END_STRUCT END_TYPE");
        var data = _parser.ParseMany(Xml, [Excel], [b, a]);
        var conflict = Assert.Single(data.DutConflicts);
        Assert.Contains("a.st", conflict);
        Assert.Contains("b.dut", conflict);
        Assert.Equal(conflict, Assert.Single(data.UnmatchedComments, n => !n.DutVerified).Reason);
        Assert.DoesNotContain(data.UnmatchedComments, n => n.CanAccept);
        Assert.Equal("就绪", Assert.Single(data.UnmatchedComments, n => n.DutVerified).Comment);
    }

    [Fact]
    public void MultiDut_AllowsFilesWithoutStructuresWhenAnotherFileDefinesTypes()
    {
        Import(("Unit.ManualTime", "手动时间"));
        var data = Path.Combine(_dir, "data.dut");
        var type = Path.Combine(_dir, "type.dut");
        File.WriteAllText(data, "TYPE Number : INT; END_TYPE");
        File.WriteAllText(type, "TYPE Zone : STRUCT ManualTime : BOOL; END_STRUCT END_TYPE");
        var result = _parser.ParseMany(Xml, [Excel], [data, type]);
        Assert.True(Assert.Single(result.UnmatchedComments).DutVerified);
        Assert.Contains("data.dut", Assert.Single(result.SkippedDuts));
    }

    [Fact]
    public void Drop_AppendRemoveResetAndRejectTwoSources()
    {
        var second = Path.Combine(_dir, "other.xml");
        File.Copy(Xml, second);
        var a = Path.Combine(_dir, "a.st");
        var b = Path.Combine(_dir, "b.txt");
        var files = ImportFiles.FromDrop([Xml, Excel, a], null);
        var more = ImportFiles.FromDrop([b, Excel, Output, a], files);
        Assert.Equal(2, more.Comments.Length);
        Assert.Equal(2, more.Duts.Length);
        Assert.True(more.Contains(Output));
        var remaining = more.Remove(Excel).Remove(a);
        Assert.Equal(Output, Assert.Single(remaining.Comments));
        Assert.Equal(b, Assert.Single(remaining.Duts));
        var changed = ImportFiles.FromDrop([second], remaining);
        Assert.Empty(changed.Comments);
        Assert.Empty(changed.Duts);
        Assert.Throws<InvalidDataException>(() => ImportFiles.FromDrop([Xml, second], files));
    }

    [Fact]
    public void BrokenAdditionalFile_IdentifiesBadInputAndLeavesPriorDataIntact()
    {
        var original = Import(("Unit.RunBtn[1]", "原文"));
        File.WriteAllText(Output, "bad data");
        var ex = Assert.Throws<InvalidDataException>(() => _parser.ParseMany(Xml, [Excel, Output], []));
        Assert.Contains(Output, ex.Message);
        var bad = Path.Combine(_dir, "bad.st");
        File.WriteAllText(bad, "invalid");
        Assert.Contains(bad, Assert.Throws<InvalidDataException>(() => _parser.ParseMany(Xml, [Excel], [bad])).Message);
        Assert.Equal("原文", Assert.Single(original.MatchedComments).Comment);
    }

    [Fact]
    public void ExistingAlias_SurvivesUnrelatedTableButNotConflictingTable()
    {
        var first = Path.Combine(_dir, "first.xlsx");
        Import(("Other.RunBtn[1]", "其他"));
        File.Move(Excel, first);
        var original = Import(("Unit.ManualTime", "已确认"));
        AliasStore.Save(original, original.UnmatchedComments.ToHashSet());
        try
        {
            var data = _parser.ParseMany(Xml, [first, Excel], []);
            Assert.Single(data.AcceptedComments);
            Assert.Equal(2, data.MatchedComments.Count);
            Import(("Unit.ManualTime", "不同注释"));
            File.Move(Excel, first, true);
            Import(("Unit.ManualTime", "已确认"));
            Assert.Empty(_parser.ParseMany(Xml, [first, Excel], []).AcceptedComments);
        }
        finally { AliasStore.Save(original, new HashSet<UnmatchedComment>()); }
    }

    private string WriteDut(string file, string sheetName, params (string Name, string Type, string Text)[] entries)
    {
        using var book = new XLWorkbook();
        var sheet = book.AddWorksheet(sheetName);
        string[] columns = ["Name", "DataType", "InitValue", "Attribute", "Comment", "Comment1", "Comment2", "DocuComment"];
        for (var i = 0; i < columns.Length; i++) sheet.Cell(1, i + 1).Value = columns[i];
        int row = 2;
        foreach (var entry in entries)
        {
            sheet.Cell(row, 1).Value = entry.Name;
            sheet.Cell(row, 2).Value = entry.Type;
            sheet.Cell(row, 5).Value = entry.Text;
            sheet.Cell(row++, 8).Value = "<GrpComment>重复的其他成员注释</GrpComment>";
        }
        var path = Path.Combine(_dir, file);
        book.SaveAs(path);
        return path;
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void SpreadsheetDut_MatchesTypedMembersAndKeepsBothSources(bool legacy)
    {
        File.WriteAllText(Xml, File.ReadAllText(Xml).Replace("iecname=\"ManulTime\"", "iecname=\"ManulTime\" comment=\"原注释\""));
        var file = WriteDut("export.xlsx", "Sheet1", ("Extra", "INT", "未导出"), ("manultime", "bool", "新注释"),
            ("RunBtn", "ARRAY[1..2] OF BOOL", "按钮组"));
        var data = _parser.Parse(Xml, dutPath: file);
        Assert.Equal(4, data.MatchedComments.Count);
        Assert.Equal(2, data.DutChecks.Count(c => c.Status == "覆盖 XML" && c.XmlComment == "原注释"));
        Assert.Equal(2, data.DutChecks.Count(c => c.Status == "补充空白"));
        Assert.Empty(Assert.Single(data.DutChecks, c => c.Status == "XML 未导出").Address);
        Assert.Equal(2, data.ExpandedVariables.Count(v => v.Comment == "新注释"));
        Assert.DoesNotContain(data.ExpandedVariables, v => v.Comment == "按钮组" || v.VariablePath.EndsWith("Extra"));
        new ExcelExportService().Export(data, Output, new ExportOptions(LegacyFormat: legacy));
        using var book = new XLWorkbook(Output);
        var audit = book.Worksheet(DutCheck.SheetName);
        Assert.Equal(6, audit.RowsUsed().Count());
        Assert.True(audit.AutoFilter.IsEnabled);
        var record = Assert.Single(audit.RowsUsed(), r => r.Cell(5).GetString() == "GVL.Unit.ManulTime");
        Assert.Equal("%MB100", record.Cell(6).GetString());
        Assert.Equal("新注释", record.Cell(7).GetString());
        Assert.Equal("原注释", record.Cell(8).GetString());
        Assert.Equal("新注释", record.Cell(9).GetString());
        Assert.Contains(book.Worksheet(legacy ? "全部符号" : "上位机对接").CellsUsed(), c => c.GetString() == "新注释");
    }

    [Fact]
    public void SpreadsheetDut_GlobalPathTakesPrecedenceAndDragDropDistinguishesSheets()
    {
        Import(("Unit.ManulTime", "实例专用"));
        var dut = WriteDut("Zone.xlsx", "Sheet1", ("ManulTime", "BOOL", "类型默认值"));
        var files = ImportFiles.FromDrop([Xml, dut, Excel], null);
        Assert.Equal(dut, Assert.Single(files.Duts));
        Assert.Equal(Excel, Assert.Single(files.Comments));
        var data = _parser.ParseMany(files.Xml, files.Comments, files.Duts);
        Assert.Equal(2, data.MatchedComments.Count);
        Assert.Equal("%MB100", Assert.Single(data.MatchedComments, n => n.Comment == "实例专用").DirectAddress);
        Assert.Equal("%MB200", Assert.Single(data.MatchedComments, n => n.Comment == "类型默认值").DirectAddress);
        Assert.Contains("导入 DUT", Assert.Throws<InvalidDataException>(() => _parser.Parse(Xml, dut)).Message);
        Assert.Contains("DataType", Assert.Throws<InvalidDataException>(() => _parser.Parse(Xml, dutPath: Excel)).Message);
    }

    [Fact]
    public void SpreadsheetDut_RejectsAmbiguousSignatureAndDoesNotLeakBetweenTypes()
    {
        var xml = File.ReadAllText(Xml);
        var start = xml.IndexOf("<TypeUserDef", StringComparison.Ordinal);
        var copy = xml[start..xml.IndexOf("</TypeList>", StringComparison.Ordinal)].Replace("Zone", "OtherType");
        File.WriteAllText(Xml, xml.Replace("</TypeList>", copy + "</TypeList>")
            .Replace("name=\"Other\" type=\"T_Zone\"", "name=\"Other\" type=\"T_OtherType\""));
        var file = WriteDut("test.xlsx", "Sheet1", ("ManulTime", "BOOL", "独立"), ("RunBtn", "ARRAY [1..2] OF BOOL", ""));
        Assert.Contains("无法唯一确定", Assert.Throws<InvalidDataException>(() => _parser.Parse(Xml, dutPath: file)).Message);
        var named = WriteDut("named.xlsx", "Zone", ("ManulTime", "BOOL", "独立"), ("RunBtn", "ARRAY [1..2] OF BOOL", ""));
        var data = _parser.Parse(Xml, dutPath: named);
        Assert.Equal("GVL.Unit.ManulTime", Assert.Single(data.MatchedComments).FullPath);
        Assert.All(data.ExpandedVariables.Where(r => r.SourceSymbol.EndsWith("Other")), r => Assert.Empty(r.Comment));
    }

    [Fact]
    public void SpreadsheetDut_ConflictsAndTypeMismatchesNeverOverwriteXml()
    {
        var a = WriteDut("a.xlsx", "Zone", ("ManulTime", "BOOL", "A"), ("RunBtn", "INT", "类型错误"));
        var b = WriteDut("b.xlsx", "Zone", ("ManulTime", "BOOL", "B"));
        var data = _parser.ParseMany(Xml, [], [b, a]);
        Assert.Empty(data.MatchedComments);
        Assert.Equal(2, data.DutConflicts.Count);
        Assert.All(data.DutChecks, c => Assert.Equal("定义或注释冲突", c.Status));
        Assert.All(data.ExpandedVariables, v => Assert.Empty(v.Comment));
    }

    [Fact]
    public void SpreadsheetDut_HandlesNestedStructuresAndPreservesArrayIndices()
    {
        File.WriteAllText(Xml, File.ReadAllText(Xml).Replace("</TypeList>", """
            <TypeArray name="Zones" basetype="T_Zone" iecname="ARRAY [3..4] OF Zone" size="8"><ArrayDim minrange="3" maxrange="4"/></TypeArray>
            </TypeList>
            """).Replace("name=\"Other\" type=\"T_Zone\"", "name=\"Other\" type=\"Zones\""));
        var file = WriteDut("dut.xlsx", "Zone", ("ManulTime", "BOOL", "成员"));
        var data = _parser.Parse(Xml, dutPath: file);
        Assert.Equal(3, data.MatchedComments.Count);
        Assert.Contains(data.DutChecks, c => c.Path == "GVL.Other[4].ManulTime" && c.Address == "%MB204");
    }

    public void Dispose()
    {
        foreach (var file in Directory.EnumerateFiles(_dir)) File.Delete(file);
        Directory.Delete(_dir);
    }
}
