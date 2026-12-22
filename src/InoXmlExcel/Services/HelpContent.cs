namespace InoXmlExcel.Services;

internal sealed record HelpTopic(string Title, string Date, string[] Paragraphs);

internal static class HelpContent
{
    internal static string Version => "v" + typeof(HelpContent).Assembly.GetName().Version!.ToString(3);
    internal static IReadOnlyList<HelpTopic> Guide { get; } = Load("Help.Guide");
    internal static IReadOnlyList<HelpTopic> Changes { get; } = Load("Help.Changes");

    private static List<HelpTopic> Load(string resource)
    {
        using var stream = typeof(HelpContent).Assembly.GetManifestResourceStream(resource)
            ?? throw new InvalidDataException($"缺少内置帮助文件 {resource}");
        using var reader = new StreamReader(stream);
        var result = new List<HelpTopic>();
        var paragraphs = new List<string>();
        string[]? heading = null;
        void FinishSection()
        {
            if (heading != null && paragraphs.Count > 0)
                result.Add(new(heading[0], heading.Length > 1 ? heading[1] : "", paragraphs.ToArray()));
            paragraphs.Clear();
        }
        while (reader.ReadLine() is { } line)
        {
            line = line.Trim();
            if (line.StartsWith("## ", StringComparison.Ordinal))
            {
                FinishSection();
                heading = line[3..].Split(" - ", 2);
            }
            else if (heading != null && line.Length > 0 && !line.StartsWith("### ", StringComparison.Ordinal))
            {
                if (line.StartsWith("- ", StringComparison.Ordinal)) line = line[2..];
                paragraphs.Add(line.Replace("`", ""));
            }
        }
        FinishSection();
        return result;
    }
}
