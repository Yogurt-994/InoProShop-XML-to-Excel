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
    [InlineData("%MB100", 4, 0, "%MB100 + 4 byte")]
    [InlineData("%MW100", 0, 0, "%MW100")]
    public void CalculateAddress_ProducesAuditableOffsets(string address, int bytes, int bits, string expected)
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
            new ExcelExportService().Export(result, xlsxPath, new ExportOptions(false, true, false));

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

            new ExcelExportService().Export(result, xlsxPath, new ExportOptions(false, true, true));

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
