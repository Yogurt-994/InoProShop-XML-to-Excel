using InoXmlExcel.Services;

namespace InoXmlExcel.Tests;

public class HelpContentTests
{
    [Fact]
    public void EmbeddedHistoryCoversAllVersionsNewestFirst()
    {
        var topics = HelpContent.Changes;
        Assert.Equal(HelpContent.Version, topics.First().Title);
        Assert.Equal("v1.0.0", topics.Last().Title);
        var versions = topics.Select(t => Version.Parse(t.Title[1..])).ToArray();
        Assert.Equal(versions.Distinct().OrderDescending().ToArray(), versions);
        Assert.Contains(topics, t => t.Title == "v1.3.4" && t.Paragraphs.Any(p => p.Contains("DUT")));
        Assert.All(topics, t => { Assert.NotEmpty(t.Date); Assert.NotEmpty(t.Paragraphs); });
    }

    [Fact]
    public void OfflineGuideIncludesImportReviewAddressAndExportInstructions()
    {
        var topics = HelpContent.Guide.ToDictionary(t => t.Title, t => string.Join("\n", t.Paragraphs));
        Assert.Contains("F1", topics["使用步骤"]);
        Assert.Contains("完整路径", topics["注释匹配"]);
        Assert.Contains("DUT", topics["多文件导入"]);
        Assert.Contains("DataType", topics["Excel 结构体注释"]);
        Assert.Contains("撤销", topics["审阅未匹配注释"]);
        Assert.Contains("%MW102", topics["地址计算"]);
        Assert.Contains("折叠", topics["可选设置"]);
        Assert.Contains("地址", topics["上位机对接表"]);
        Assert.Contains("--comments", topics["命令行转换"]);
    }
}
