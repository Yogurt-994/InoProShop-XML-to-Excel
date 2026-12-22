using System.Security.Cryptography;
using System.Text;
using System.Text.Json;
using InoXmlExcel.Models;

namespace InoXmlExcel.Services;

internal static class AliasStore
{
    // Store fingerprints only. PLC names, addresses and comments stay in the source files.
    private static string Hash(params string[] parts) =>
        Convert.ToHexString(SHA256.HashData(Encoding.UTF8.GetBytes(JsonSerializer.Serialize(parts))));

    private static string FileName(ParseResult data)
    {
        var m = data.Metadata;
        var id = Hash(m.SourceFile.ToUpperInvariant(), m.ProjectName, m.DeviceName, m.ApplicationName);
        return Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
            "InoXmlExcel", "Aliases", id + ".json");
    }

    private static string Key(ParseResult data, UnmatchedComment note) => Hash(
        note.FromXml ? "XML" : data.ExternalFile, note.SourcePath, note.Comment, note.CandidatePath,
        note.TargetType, note.Address, note.Target!.TypeName);

    private static HashSet<string> Read(string path) => File.Exists(path)
        ? JsonSerializer.Deserialize<HashSet<string>>(File.ReadAllText(path)) ?? [] : [];

    internal static void Restore(ParseResult data)
    {
        try
        {
            var saved = Read(FileName(data));
            foreach (var item in data.UnmatchedComments.Where(x => x.CanAccept).ToArray())
                if (saved.Contains(Key(data, item))) data.SetAccepted(item, true);
        }
        catch (Exception ex) when (ex is IOException or UnauthorizedAccessException or JsonException)
        {
            data.Warnings.Add("未能读取已确认的别名，已保留待确认状态。" + ex.Message);
        }
    }

    internal static void Save(ParseResult data, IReadOnlySet<UnmatchedComment> selected)
    {
        var add = data.UnmatchedComments.Where(n => n.CanAccept && selected.Contains(n)).ToArray();
        var remove = data.AcceptedComments.Where(n => !selected.Contains(n)).ToArray();
        if (add.Length + remove.Length == 0) return;
        var path = FileName(data);
        var saved = Read(path);
        foreach (var item in remove) saved.Remove(Key(data, item));
        foreach (var item in add) saved.Add(Key(data, item));
        Directory.CreateDirectory(Path.GetDirectoryName(path)!);
        var temp = path + Guid.NewGuid().ToString("N") + ".tmp";
        try
        {
            File.WriteAllText(temp, JsonSerializer.Serialize(saved));
            File.Move(temp, path, true);
        }
        finally { File.Delete(temp); }
        foreach (var item in remove) data.SetAccepted(item, false);
        foreach (var item in add) data.SetAccepted(item, true);
    }
}
