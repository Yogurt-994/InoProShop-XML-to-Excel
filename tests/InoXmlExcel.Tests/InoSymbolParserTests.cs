using ClosedXML.Excel;
using InoXmlExcel.Models;
using InoXmlExcel.Services;

namespace InoXmlExcel.Tests;

public sealed class InoSymbolParserTests
{
    [Fact]
    public void Parse_ReadsSymbolsAndExpandsMappedStructArray()
    {
        var path = CreateSampleXml();
        try
        {
            var result = new InoSymbolParser().Parse(path);

            Assert.Equal("测试项目", result.Metadata.ProjectName);
            Assert.Equal(3, result.Symbols.Count);
            Assert.Equal(2, result.MappedSymbolCount);
            Assert.Equal("G01_配方", result.Symbols[0].Group);
            Assert.Equal("测试 注释", result.Symbols[0].Comment);
            Assert.Equal(8, result.ExpandedVariables.Count);
            Assert.Contains(result.ExpandedVariables, x =>
                x.VariablePath.EndsWith("状态[2]", StringComparison.Ordinal) &&
                x.RelativeByteOffset == 4 &&
                x.BaseAddress == "%MB100");
            Assert.Contains(result.ExpandedVariables, x =>
                x.VariablePath.EndsWith("批次[2]", StringComparison.Ordinal) &&
                x.BaseAddress == "%MB200");
        }
        finally
        {
            File.Delete(path);
        }
    }

    [Theory]
    [InlineData("%MX100.2", 1, 3, "%MX101.5")]
    [InlineData("%MB100", 4, 0, "%MB104")]
    [InlineData("%MW100", 0, 0, "%MW100")]
    [InlineData("%MW43000", 52, 0, "%MW43026")]
    [InlineData("%MW43000", 3, 0, "%MB86003")]
    [InlineData("%ID15", 8, 0, "%ID17")]
    [InlineData("%QL10", 16, 0, "%QL12")]
    [InlineData("%MX3.7", 1, 2, "%MX5.1")]
    [InlineData("%MB200", 2, 3, "%MX202.3")]
    [InlineData("%I4.7", 0, 1, "%IX5.0")]
    [InlineData("", 10, 2, "")]
    [InlineData("unknown", 1, 0, "")]
    public void CalculateAddress_ProducesFinalAddress(string address, int bytes, int bits, string expected)
    {
        Assert.Equal(expected, InoSymbolParser.CalculateAddress(address, bytes, bits));
    }

    [Fact]
    public void Export_CreatesExpectedWorkbookSheetsAndRows()
    {
        var xmlPath = CreateSampleXml();
        var xlsxPath = Path.Combine(Path.GetTempPath(), $"ino-export-{Guid.NewGuid():N}.xlsx");
        try
        {
            var result = new InoSymbolParser().Parse(xmlPath);
            new ExcelExportService().Export(result, xlsxPath, new ExportOptions(false, true, false, LegacyFormat: true));

            using var workbook = new XLWorkbook(xlsxPath);
            Assert.Contains("导出摘要", workbook.Worksheets.Select(x => x.Name));
            Assert.Contains("全部符号", workbook.Worksheets.Select(x => x.Name));
            Assert.Contains("映射变量", workbook.Worksheets.Select(x => x.Name));
            Assert.Contains("展开变量", workbook.Worksheets.Select(x => x.Name));
            var symbols = workbook.Worksheet("全部符号");
            Assert.Equal(12, symbols.LastRowUsed()!.RowNumber());
            Assert.StartsWith("全局变量表：G01_配方", symbols.Cell(2, 1).GetString());
            Assert.Equal(1, symbols.Row(3).OutlineLevel);
            Assert.False(symbols.Row(3).IsHidden);
            Assert.Equal("顶层变量", symbols.Cell(3, 3).GetString());
            Assert.Equal("测试 注释", symbols.Cell(3, 16).GetString());
            Assert.Equal(2, symbols.Row(4).OutlineLevel);
            Assert.Equal("子变量", symbols.Cell(4, 3).GetString());
            Assert.Equal("测试 注释", symbols.Cell(4, 16).GetString());
            Assert.Contains(symbols.RowsUsed(), row => row.Cell(6).GetString().EndsWith("状态[2]", StringComparison.Ordinal));
            Assert.Contains(symbols.RowsUsed(), row => row.Cell(6).GetString().EndsWith("批次[2]", StringComparison.Ordinal));

            var mapped = workbook.Worksheet("映射变量");
            Assert.Equal(11, mapped.LastRowUsed()!.RowNumber());
            Assert.StartsWith("全局变量表：G01_配方", mapped.Cell(2, 1).GetString());
            Assert.Equal(1, mapped.Row(3).OutlineLevel);
            Assert.StartsWith("顶层变量：设备1", mapped.Cell(3, 1).GetString());
            Assert.Equal(2, mapped.Row(4).OutlineLevel);
            Assert.Equal("测试 注释", mapped.Cell(4, 13).GetString());
            Assert.Contains(mapped.RowsUsed(), row => row.Cell(5).GetString().EndsWith("状态[2]", StringComparison.Ordinal));
            Assert.Contains(mapped.RowsUsed(), row => row.Cell(5).GetString().EndsWith("批次[2]", StringComparison.Ordinal));

            var expanded = workbook.Worksheet("展开变量");
            Assert.Equal(13, expanded.LastRowUsed()!.RowNumber());
            Assert.StartsWith("全局变量表：G01_配方", expanded.Cell(2, 1).GetString());
            Assert.Equal(1, expanded.Row(3).OutlineLevel);
            Assert.Equal(2, expanded.Row(4).OutlineLevel);
            Assert.Equal("测试 注释", expanded.Cell(4, 14).GetString());
            Assert.Contains(expanded.RowsUsed(), row => row.Cell(5).GetString().EndsWith("状态[2]", StringComparison.Ordinal));
            Assert.Contains(expanded.RowsUsed(), row => row.Cell(5).GetString().EndsWith("批次[2]", StringComparison.Ordinal));
        }
        finally
        {
            File.Delete(xmlPath);
            File.Delete(xlsxPath);
        }
    }

    [Fact]
    public void Export_CollapsesLargeGroupsInAllThreeDetailSheets()
    {
        var xmlPath = CreateSampleXml();
        var xlsxPath = Path.Combine(Path.GetTempPath(), $"ino-outline-{Guid.NewGuid():N}.xlsx");
        try
        {
            var result = new InoSymbolParser().Parse(xmlPath);
            var templateSymbol = result.Symbols[0];
            var templateVariable = result.ExpandedVariables[0];
            result.Symbols.Clear();
            result.ExpandedVariables.Clear();
            for (var i = 1; i <= ExcelExportService.LargeGroupThreshold; i++)
            {
                result.Symbols.Add(templateSymbol with { Sequence = i, Name = $"变量{i}", FullPath = $"Application.G01_配方.变量{i}" });
                result.ExpandedVariables.Add(templateVariable with
                {
                    Sequence = i,
                    SourceSymbol = $"Application.G01_配方.变量{i}",
                    VariablePath = $"Application.G01_配方.变量{i}"
                });
            }

            new ExcelExportService().Export(result, xlsxPath, new ExportOptions(false, true, true, LegacyFormat: true));

            using var workbook = new XLWorkbook(xlsxPath);
            foreach (var sheetName in new[] { "全部符号", "映射变量", "展开变量" })
            {
                var sheet = workbook.Worksheet(sheetName);
                Assert.StartsWith("全局变量表：G01_配方", sheet.Cell(2, 1).GetString());
                Assert.Equal(1, sheet.Row(3).OutlineLevel);
                Assert.True(sheet.Row(3).IsHidden);
                Assert.True(sheet.Row(sheet.LastRowUsed()!.RowNumber()).IsHidden);
            }
        }
        finally
        {
            File.Delete(xmlPath);
            File.Delete(xlsxPath);
        }
    }

    [Fact]
    public void Parse_RejectsNonSymbolConfigurationXml()
    {
        var path = Path.Combine(Path.GetTempPath(), $"ino-invalid-{Guid.NewGuid():N}.xml");
        File.WriteAllText(path, "<root />");
        try
        {
            Assert.Throws<InvalidDataException>(() => new InoSymbolParser().Parse(path));
        }
        finally
        {
            File.Delete(path);
        }
    }

    [Fact]
    public void InterfaceSheet_PreservesMemberAndIndexCommentsAndUsesArrayStride()
    {
        var path = CreateSampleXml();
        var output = Path.ChangeExtension(path, ".xlsx");
        try
        {
            var xml = File.ReadAllText(path)
                .Replace("byteoffset=\"2\" vartype=\"VAR\" />",
                    "byteoffset=\"2\" vartype=\"VAR\"><Comment>运行状态</Comment><Comment index=\"1\">自动</Comment></UserDefElement>")
                .Replace("</TypeList>", """
                    <TypeArray name="T_EQUIP" size="16" nativesize="16" typeclass="Array" basetype="T_设备" iecname="ARRAY [1..2] OF 设备">
                      <ArrayDim minrange="1" maxrange="2" />
                    </TypeArray></TypeList>
                    """)
                .Replace("name=\"设备1\" type=\"T_设备\"", "name=\"设备1\" type=\"T_EQUIP\"");
            File.WriteAllText(path, xml);
            var data = new InoSymbolParser().Parse(path);
            Assert.True(data.HasComments);
            new ExcelExportService().Export(data, output, new ExportOptions());
            using (var doc = DocumentFormat.OpenXml.Packaging.SpreadsheetDocument.Open(output, false))
                Assert.Empty(new DocumentFormat.OpenXml.Validation.OpenXmlValidator()
                    .Validate(doc, TestContext.Current.CancellationToken).Select(e => e.Description));
            using var book = new XLWorkbook(output);
            var sheet = book.Worksheet("上位机对接");
            Assert.Single(book.Worksheets);
            Assert.Equal(new[] { "变量名", "数据类型", "类型归属", "注释", "完整路径", "地址" },
                sheet.Row(1).Cells(1, 6).Select(c => c.GetString()));
            Assert.True(sheet.AutoFilter.IsEnabled);
            Assert.Equal("G01_配方", sheet.Cell("A2").GetString());
            Assert.Equal("工程结构体", sheet.Cell("C3").GetString());
            Assert.Equal("测试 注释", sheet.Cell("D3").GetString());
            Assert.Equal("运行状态", sheet.Cell("D6").GetString());
            Assert.Equal("自动", sheet.Cell("D8").GetString());
            Assert.Equal(4, sheet.Row(8).OutlineLevel);
            Assert.Equal("G01_配方.设备1[2].状态[1]", sheet.Cell("E14").GetString());
            Assert.Equal("%MB111", sheet.Cell("F14").GetString());
            Assert.Equal("基本类型", sheet.Cell("C14").GetString());
            Assert.True(sheet.Cell("F20").IsEmpty());
        }
        finally
        {
            File.Delete(path);
            File.Delete(output);
        }
    }

    private static void WriteComments(string file, params (string Path, string Comment)[] entries)
    {
        using var book = new XLWorkbook();
        var sheet = book.AddWorksheet("Sheet1");
        sheet.Cell("A1").Value = "InoProshop Element Comments File";
        sheet.Cell("B1").Value = "名称";
        sheet.Cell("C1").Value = "注释";
        var row = 2;
        foreach (var entry in entries)
        {
            sheet.Cell(row, 2).Value = entry.Path;
            sheet.Cell(row++, 3).Value = entry.Comment;
        }
        book.SaveAs(file);
    }

    [Fact]
    public void ImportedComments_FollowPathsAndIndicesThroughExport()
    {
        var xml = CreateSampleXml();
        var comments = Path.ChangeExtension(xml, ".comments.xlsx");
        var output = Path.ChangeExtension(xml, ".xlsx");
        try
        {
            WriteComments(comments, ("设备1", ""), ("设备1.状态[2]", "停止"),
                ("Application.G01_配方.设备1.状态[0]", "启动"), ("设备1.状态", "设备状态"),
                ("批次", "批次标志"), ("批次[0]", "第一批"), ("批次[0]", "第一批"));
            var result = new InoSymbolParser().Parse(xml, comments);
            Assert.Equal(5, result.MatchedComments.Count);
            Assert.Empty(result.Warnings);
            Assert.Contains(result.MatchedComments, x => x.Comment == "停止" && x.DirectAddress == "%MB104");
            Assert.Equal("批次标志", result.Symbols[1].Comment);
            Assert.Contains(result.ExpandedVariables, x => x.VariablePath.EndsWith("批次[1]") && x.Comment == "");
            new ExcelExportService().Export(result, output, new ExportOptions());
            using var book = new XLWorkbook(output);
            var rows = book.Worksheet("上位机对接").RowsUsed().Skip(2)
                .ToDictionary(r => r.Cell(5).GetString(), r => r.Cell(4).GetString());
            Assert.Equal("测试 注释", rows["G01_配方.设备1"]);
            Assert.Equal("设备状态", rows["G01_配方.设备1.状态"]);
            Assert.Equal("启动", rows["G01_配方.设备1.状态[0]"]);
            Assert.Empty(rows["G01_配方.设备1.状态[1]"]);
            Assert.Equal("停止", rows["G01_配方.设备1.状态[2]"]);
            Assert.Equal("第一批", rows["G01_配方.批次[0]"]);
            Assert.Equal(6, rows.Values.Count(x => x.Length > 0));
        }
        finally
        {
            File.Delete(xml);
            File.Delete(comments);
            File.Delete(output);
        }
    }

    [Fact]
    public void ImportedComments_SkipAmbiguousPathsAndConflictsAndPreferQualifiedNames()
    {
        var xml = CreateSampleXml();
        var comments = Path.ChangeExtension(xml, ".comments.xlsx");
        try
        {
            File.WriteAllText(xml, File.ReadAllText(xml).Replace("<Node name=\"Application\">", """
                <Node name="Application">
                  <Node name="G02"><Node name="批次" type="T_ARRAY_BOOL" /></Node>
                """));
            WriteComments(comments, ("批次[0]", "同名"), ("g02.批次[1]", "第二组"),
                ("设备1", "简写"), ("G01_配方.设备1", "整机"), ("就绪", "冲突1"),
                ("就绪", "冲突2"), ("不存在", "未知"));
            var result = new InoSymbolParser().Parse(xml, comments);
            Assert.Equal(2, result.MatchedComments.Count);
            Assert.Equal("整机", result.Symbols.Single(x => x.Name == "设备1").Comment);
            Assert.Empty(result.Symbols.Single(x => x.Name == "就绪").Comment);
            Assert.Equal("Application.G02.批次[1]", Assert.Single(result.ExpandedVariables,
                x => x.Comment == "第二组").VariablePath);
            Assert.Contains("4 条注释未采用", result.CommentWarning);
        }
        finally
        {
            File.Delete(xml);
            File.Delete(comments);
        }
    }

    [Fact]
    public void ImportedComments_DistinguishEmptyTableFromMissingHeaders()
    {
        var xml = CreateSampleXml();
        var comments = Path.ChangeExtension(xml, ".comments.xlsx");
        try
        {
            WriteComments(comments, ("设备1", "  "));
            var result = new InoSymbolParser().Parse(xml, comments);
            Assert.Empty(result.MatchedComments);
            Assert.Contains("没有非空注释", result.CommentWarning);
            Assert.Equal("测试 注释", result.Symbols[0].Comment);
            using (var book = new XLWorkbook())
            {
                book.AddWorksheet("其他表").Cell("A1").Value = "无关列";
                book.SaveAs(comments);
            }
            Assert.Throws<InvalidDataException>(() => new InoSymbolParser().Parse(xml, comments));
        }
        finally
        {
            File.Delete(xml);
            File.Delete(comments);
        }
    }

    [Fact]
    public void GroupedComments_UseMemberKeysAndSparsePositionsWithoutLeakingBetweenInstances()
    {
        var xml = CreateSampleXml();
        var comments = Path.ChangeExtension(xml, ".comments.xlsx");
        var output = Path.ChangeExtension(xml, ".xlsx");
        try
        {
            File.WriteAllText(xml, File.ReadAllText(xml).Replace("<Node name=\"G01_配方\">", """
                <Node name="G01_配方">
                  <Node name="装置" type="T_设备" directaddress="%MB10">
                    <Comment>&lt;GrpComment&gt;
                      &lt;GrpComment_1&gt;其他分组&lt;Sub/&gt;{k:["状态"],s:{0:"不要混用"}}&lt;/GrpComment_1&gt;
                      &lt;GrpComment_zh-cn&gt;设备控制&lt;Sub/&gt;{k:["未导出","[[0,2]]","设定值","3","4","5","6","7","8","9","状态"],
                        s:{0:"不应错位",a:{v:"接收信号",t:"1",s:[1,"状态,1: \"正常\"","故障"]},2:"设定速度"}}&lt;/GrpComment_zh-cn&gt;
                    &lt;/GrpComment&gt;</Comment>
                    <Comment>设备控制</Comment>
                  </Node>
                """));
            WriteComments(comments, ("装置.状态[2]", "外部注释"), ("装置.状态[1]", ""));
            var result = new InoSymbolParser().Parse(xml, comments);
            Assert.Empty(result.Warnings);
            Assert.Equal("设备控制", result.Symbols[0].Comment);
            Assert.Contains(result.ExpandedVariables, x => x.VariablePath.EndsWith("装置.状态[0]") && x.Comment == "");
            new ExcelExportService().Export(result, output, new ExportOptions());
            using var book = new XLWorkbook(output);
            var rows = book.Worksheet(1).RowsUsed().Skip(2)
                .ToDictionary(r => r.Cell(5).GetString(), r => r.Cell(4).GetString());
            Assert.Equal("设定速度", rows["G01_配方.装置.设定值"]);
            Assert.Equal("接收信号", rows["G01_配方.装置.状态"]);
            Assert.Empty(rows["G01_配方.装置.状态[0]"]);
            Assert.Equal("状态,1: \"正常\"", rows["G01_配方.装置.状态[1]"]);
            Assert.Equal("外部注释", rows["G01_配方.装置.状态[2]"]);
            Assert.Empty(rows["G01_配方.设备1.状态[1]"]);
        }
        finally
        {
            File.Delete(xml);
            File.Delete(comments);
            File.Delete(output);
        }
    }

    [Fact]
    public void GroupedComments_HandleNestedArraysAndNonzeroBounds()
    {
        var xml = CreateSampleXml();
        try
        {
            File.WriteAllText(xml, File.ReadAllText(xml)
                .Replace("</TypeList>", """
                    <TypeArray name="T_单元" size="20" typeclass="Array" basetype="T_设备">
                      <ArrayDim minrange="1" maxrange="2" />
                      <ArrayDim minrange="-1" maxrange="0" />
                    </TypeArray></TypeList>
                    """)
                .Replace("<Node name=\"G01_配方\">", """
                    <Node name="G01_配方">
                      <Node name="单元" type="T_单元">
                        <Comment><![CDATA[<GrpComment><GrpComment_zh-cn><Sub/>{k:["[[1,2],[-1,0]]","状态","[[0,2]]"],t:"0",
                          s:[2,{v:"二号",s:{1:{t:"2",s:["正向",1,"反向"]}}}]}</GrpComment_zh-cn></GrpComment>]]></Comment>
                        <Comment>单元表</Comment>
                      </Node>
                    """));
            var result = new InoSymbolParser().Parse(xml);
            Assert.Empty(result.Warnings);
            Assert.Equal("单元表", result.Symbols[0].Comment);
            var values = result.ExpandedVariables.Where(x => x.SourceSymbol.EndsWith(".单元") && x.Comment.Length > 0).ToList();
            Assert.Equal(2, values.Count);
            Assert.EndsWith("单元[2,-1].状态[0]", values[0].VariablePath);
            Assert.Equal("正向", values[0].Comment);
            Assert.EndsWith("单元[2,-1].状态[2]", values[1].VariablePath);
            Assert.Equal("反向", values[1].Comment);
        }
        finally { File.Delete(xml); }
    }

    [Fact]
    public void GroupedComments_BrokenPayloadFallsBackToPlainText()
    {
        var xml = CreateSampleXml();
        try
        {
            File.WriteAllText(xml, File.ReadAllText(xml).Replace("access=\"ReadOnly\" />", """
                access="ReadOnly">
                  <Comment><![CDATA[<GrpComment><GrpComment_zh-cn><Sub/>{k:["损坏"</GrpComment_zh-cn></GrpComment>]]></Comment>
                  <Comment>可用</Comment>
                </Node>
                """));
            var result = new InoSymbolParser().Parse(xml);
            Assert.Equal("可用", result.Symbols.Last().Comment);
            Assert.Contains("就绪", Assert.Single(result.Warnings));
        }
        finally { File.Delete(xml); }
    }

    private static string CreateSampleXml()
    {
        var path = Path.Combine(Path.GetTempPath(), $"ino-sample-{Guid.NewGuid():N}.xml");
        File.WriteAllText(path, """
            <?xml version="1.0" encoding="utf-8"?>
            <Symbolconfiguration xmlns="http://www.3s-software.com/schemas/Symbolconfiguration.xsd">
              <Header>
                <Version>3.5.14.0</Version>
                <SymbolConfigObject runtimeid="3.5.11.50" profile="InoProShop(V1.6.2)" />
                <ProjectInfo name="测试项目" devicename="Device" appname="Application" />
              </Header>
              <TypeList>
                <TypeSimple name="T_BOOL" size="1" typeclass="Bool" iecname="BOOL" />
                <TypeSimple name="T_INT" size="2" typeclass="Int" iecname="INT" />
                <TypeArray name="T_ARRAY_BOOL" size="3" typeclass="Array" iecname="ARRAY [0..2] OF BOOL" basetype="T_BOOL">
                  <ArrayDim minrange="0" maxrange="2" />
                </TypeArray>
                <TypeUserDef name="T_设备" size="5" typeclass="Userdef" pouclass="STRUCTURE" iecname="设备">
                  <UserDefElement iecname="设定值" type="T_INT" byteoffset="0" vartype="VAR" />
                  <UserDefElement iecname="状态" type="T_ARRAY_BOOL" byteoffset="2" vartype="VAR" />
                </TypeUserDef>
              </TypeList>
              <NodeList>
                <Node name="Application">
                  <Node name="G01_配方">
                    <Node name="设备1" type="T_设备" access="ReadWrite" directaddress="%MB100"><Comment>测试
                    注释</Comment></Node>
                    <Node name="批次" type="T_ARRAY_BOOL" access="ReadWrite" directaddress="%MB200" />
                    <Node name="就绪" type="T_BOOL" access="ReadOnly" />
                  </Node>
                </Node>
              </NodeList>
            </Symbolconfiguration>
            """);
        return path;
    }
}
