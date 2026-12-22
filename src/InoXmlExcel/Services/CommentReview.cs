using InoXmlExcel.Models;

namespace InoXmlExcel.Services;

internal static class CommentReview
{
    private static readonly StringComparer Names = StringComparer.OrdinalIgnoreCase;
    private sealed record Scope(PlcSymbol Symbol, string Path);
    private sealed record Candidate(PlcSymbol Symbol, VariableRow Row);

    internal static void Analyze(ParseResult data, string[] dutPaths)
    {
        var dut = dutPaths.Length == 0 ? null : DutCatalog.Load(dutPaths, data);
        var typeNotes = data.Types.Any(t => t.Grouped?.HasChildren == true || t.IndexComments != null ||
            t.Members.Any(m => m.Grouped?.HasChildren == true || m.IndexComments != null));
        foreach (var symbol in data.Symbols)
        {
            if (!typeNotes && symbol.Grouped?.HasChildren != true && symbol.IndexComments == null) continue;
            var pending = new Dictionary<string, string>(Names);
            foreach (var _ in data.Tree.Rows(symbol, pending)) { }
            foreach (var (path, comment) in pending)
                data.UnmatchedComments.Add(new(path, comment));
        }
        if (data.UnmatchedComments.Count == 0) return;

        var roots = new Dictionary<string, Scope?>(Names);
        var types = data.Types.ToDictionary(t => t.Name);
        foreach (var symbol in data.Symbols)
        {
            var path = VariableTree.DisplayPath(symbol);
            var scope = new Scope(symbol, path);
            if (!roots.TryAdd(path, scope)) roots[path] = null;
            if (!Names.Equals(path, symbol.Name) && !roots.TryAdd(symbol.Name, scope)) roots[symbol.Name] = null;
        }

        var requests = new Dictionary<string, List<(UnmatchedComment Note, string Leaf)>>(Names);
        var pendingNotes = data.UnmatchedComments.ToArray();
        data.UnmatchedComments.Clear();
        foreach (var note in pendingNotes)
        {
            if (note.Reason != "") { data.UnmatchedComments.Add(note); continue; }
            var path = note.SourcePath;
            Scope? scope = null;
            var rootLength = path.Length;
            while (rootLength > 0 && !roots.TryGetValue(path[..rootLength], out scope))
                rootLength = path.LastIndexOfAny(['.', '['], rootLength - 1);
            if (scope == null)
            {
                data.UnmatchedComments.Add(note with { Reason = "顶层路径缺失或不唯一" });
                continue;
            }
            var suffix = path[rootLength..];
            path = scope.Path + suffix;
            string? conflict = null;
            if (dut != null && dut.Resolve(scope.Symbol, suffix, out var dutType, out conflict))
            {
                data.UnmatchedComments.Add(note with { DutVerified = true, TargetType = dutType,
                    Reason = "DUT 有此成员，符号 XML 未导出", Action = "仅作参考；请在符号配置中导出此成员" });
                continue;
            }
            if (conflict != null)
            {
                data.UnmatchedComments.Add(note with { Reason = conflict, Action = "核对或移除冲突的 DUT 文件" });
                continue;
            }
            var dot = path.LastIndexOf('.');
            var parent = dot < 0 ? "" : path[..dot];
            var leaf = path[(dot + 1)..];
            var typeName = scope.Symbol.TypeName;
            if (types.TryGetValue(typeName, out var type) && type.BaseType != null) typeName = type.BaseType;
            var typeLabel = types.GetValueOrDefault(typeName)?.IecName ?? scope.Symbol.IecType;
            var item = note with { Reason = "XML 中没有对应成员或下标", Action = $"核对 {typeLabel} 定义及符号导出范围" };
            if (!requests.TryGetValue(parent, out var list)) requests[parent] = list = [];
            list.Add((item, leaf));
        }

        // Index only the requested parents and subscripts, not a whole expanded project.
        var buckets = new Dictionary<string, List<Candidate>>(Names);
        foreach (var (parent, list) in requests)
            foreach (var (_, leaf) in list) buckets.TryAdd(parent + "|" + Index(leaf), []);
        if (buckets.Count > 0)
        foreach (var symbol in data.Symbols)
        {
            foreach (var row in data.Tree.Rows(symbol))
            {
                var dot = row.Path.LastIndexOf('.');
                var parent = dot < 0 ? "" : row.Path[..dot];
                if (!requests.ContainsKey(parent)) continue;
                var key = parent + "|" + Index(row.Path[(dot + 1)..]);
                if (buckets.TryGetValue(key, out var list)) list.Add(new(symbol, row));
            }
        }
        foreach (var (parent, list) in requests)
        foreach (var (note, leaf) in list)
        {
            var candidates = buckets[parent + "|" + Index(leaf)];
            var options = candidates.Where(c => c.Row.Depth > 1 && Similar(leaf, c.Row.Path[(c.Row.Path.LastIndexOf('.') + 1)..]))
                .Take(2).ToArray();
            if (options.Length == 1 && options[0].Row is { Member: { } field } existing &&
                data.Tree.DutComments.ContainsKey(field) && existing.Comment == note.Comment)
            {
                data.UnmatchedComments.Add(note with
                {
                    CandidatePath = existing.Path, Address = existing.Address, TargetType = existing.Type,
                    Reason = "近似变量已由 DUT 写入相同注释", Action = "原路径不同，保留记录供核查"
                });
                continue;
            }
            if (options.Length != 1 || options[0].Row.Comment != "")
            {
                data.UnmatchedComments.Add(options.Length == 0 ? note : note with
                {
                    Reason = options.Length == 1 ? "近似变量已有注释" : "同级有多个近似变量",
                    Action = "请核对源工程，不自动覆盖"
                });
                continue;
            }
            var row = options[0].Row;
            var preview = options[0].Symbol with
            {
                Name = row.Name, FullPath = row.Path, Comment = note.Comment, IecType = row.Type,
                DirectAddress = row.Address, HasMapping = row.Address.Length > 0
            };
            data.UnmatchedComments.Add(note with
            {
                CandidatePath = row.Path, Target = preview, TargetType = row.Type, Address = row.Address,
                Reason = "同级名称相近，下标一致", Action = "请在程序中确认别名后重新导出"
            });
        }
        var collisions = data.UnmatchedComments.Where(n => n.CanAccept).GroupBy(n => n.CandidatePath, Names)
            .Where(g => g.Count() > 1).Select(g => g.Key).ToHashSet(Names);
        for (int i = 0; i < data.UnmatchedComments.Count; i++)
        {
            var note = data.UnmatchedComments[i];
            if (collisions.Contains(note.CandidatePath))
                data.UnmatchedComments[i] = note with { Target = null, Reason = "多条注释指向同一候选", Action = "请先消除冲突" };
        }
        data.UnmatchedComments.Sort((x, y) => y.CanAccept.CompareTo(x.CanAccept) is var order && order != 0
            ? order : Names.Compare(x.SourcePath, y.SourcePath));
        AliasStore.Restore(data);
    }

    private static string Index(string leaf)
    {
        var i = leaf.IndexOf('[');
        return i < 0 ? "" : leaf[i..];
    }

    private static bool Similar(string left, string right)
    {
        static string Fold(string name) => name.Split('[')[0].ToLowerInvariant().Replace("_", "").Replace("button", "btn");
        var a = Fold(left);
        var b = Fold(right);
        if (a == b) return true;
        if (Math.Min(a.Length, b.Length) < 4 || Math.Max(a.Length, b.Length) > 160 ||
            !a.Where(char.IsDigit).SequenceEqual(b.Where(char.IsDigit))) return false;
        int limit = Math.Max(a.Length, b.Length) >= 12 ? 2 : 1;
        if (Math.Abs(a.Length - b.Length) > limit) return false;
        var costs = Enumerable.Range(0, b.Length + 1).ToArray();
        for (int i = 1; i <= a.Length; i++)
        {
            int previous = costs[0];
            costs[0] = i;
            for (int j = 1; j <= b.Length; j++)
            {
                var diagonal = previous;
                previous = costs[j];
                costs[j] = Math.Min(1 + Math.Min(previous, costs[j - 1]), diagonal + (a[i - 1] == b[j - 1] ? 0 : 1));
            }
        }
        return costs[^1] <= limit;
    }
}
