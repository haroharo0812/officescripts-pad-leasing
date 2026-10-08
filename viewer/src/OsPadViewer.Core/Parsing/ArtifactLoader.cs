using System.Text.Json;
using System.Text.RegularExpressions;
using OsPadViewer.Core.Model;

namespace OsPadViewer.Core.Parsing;

/// <summary>scripts/ pad/ verification/ の成果物を読む。</summary>
public static class ArtifactLoader
{
    public static IReadOnlyList<ScriptArtifact> LoadScripts(string root)
    {
        var dir = Path.Combine(root, "scripts");
        if (!Directory.Exists(dir)) return Array.Empty<ScriptArtifact>();
        var list = new List<ScriptArtifact>();
        foreach (var path in Directory.GetFiles(dir, "*.ts").OrderBy(p => p, StringComparer.Ordinal))
        {
            var src = File.ReadAllText(path);
            var name = Path.GetFileName(path);
            var id = Regex.Match(name, @"^(\d{2})").Groups[1].Value;
            var (title, summary) = HeaderComment(src, @"/\*\*(.*?)\*/", line => line.TrimStart(' ', '*'));
            var pm = Regex.Match(src, @"function\s+main\s*\((.*?)\)\s*[:{]", RegexOptions.Singleline);
            var param = pm.Success ? Regex.Replace(pm.Groups[1].Value, @"\s+", " ").Trim() : string.Empty;
            list.Add(new ScriptArtifact
            {
                Id = id, FileName = name, Path = path, Title = title, Summary = summary, Source = src,
                LineCount = src.Split('\n').Length, ParameterText = param
            });
        }
        return list;
    }

    public static IReadOnlyList<FlowArtifact> LoadFlows(string root)
    {
        var dir = Path.Combine(root, "pad");
        if (!Directory.Exists(dir)) return Array.Empty<FlowArtifact>();
        var list = new List<FlowArtifact>();
        foreach (var path in Directory.GetFiles(dir, "*.txt").OrderBy(p => p, StringComparer.Ordinal))
        {
            var text = File.ReadAllText(path);
            var name = Path.GetFileName(path);
            var id = Regex.Match(name, @"^(PAD\d{2})").Groups[1].Value;
            var (title, summary) = HeaderComment(text, @"/#(.*?)#/", line => line.Trim());
            var body = Regex.Replace(text, @"/#.*?#/", string.Empty, RegexOptions.Singleline);
            body = Regex.Replace(body, @"\$'''.*?'''", "''", RegexOptions.Singleline);
            var actions = new List<string>();
            foreach (var line in body.Split('\n'))
            {
                var m = Regex.Match(line, @"^\s*(?:IF \()?([A-Z][A-Za-z]+\.[A-Z][A-Za-z0-9]+(?:\.[A-Z][A-Za-z0-9]+)?)\s");
                if (m.Success) actions.Add(m.Groups[1].Value);
            }
            list.Add(new FlowArtifact
            {
                Id = id, FileName = name, Path = path, Title = title, Summary = summary, Text = text,
                ActionLines = actions.Count, Actions = actions.Distinct().ToList()
            });
        }
        return list;
    }

    /// <summary>先頭のコメントブロックから「1 行目」と「全文」を取り出す。</summary>
    private static (string Title, string Summary) HeaderComment(string text, string pattern, Func<string, string> trimLine)
    {
        var m = Regex.Match(text, pattern, RegexOptions.Singleline);
        if (!m.Success) return (string.Empty, string.Empty);
        var lines = m.Groups[1].Value.Replace("\r", string.Empty).Split('\n').Select(trimLine).ToList();
        while (lines.Count > 0 && lines[0].Length == 0) lines.RemoveAt(0);
        while (lines.Count > 0 && lines[^1].Length == 0) lines.RemoveAt(lines.Count - 1);
        var title = lines.Count > 0 ? lines[0] : string.Empty;
        return (title, string.Join("\n", lines));
    }

    public static IReadOnlyList<CatalogEntry> LoadCatalog(string root)
    {
        var path = Path.Combine(root, "verification", "robin_catalog.txt");
        if (!File.Exists(path)) return Array.Empty<CatalogEntry>();
        var list = new List<CatalogEntry>();
        foreach (var line in File.ReadLines(path))
        {
            var m = Regex.Match(line, @"^(\w+)\.(\w+)(?:\.(\w+))? \| args: (.*?) \|(?: out: (.*?) \|)?(?: fixed: (.*?))?(?: \(no selector\))?\s*$");
            if (!m.Success) continue;
            list.Add(new CatalogEntry
            {
                Module = m.Groups[1].Value, Action = m.Groups[2].Value, Selector = m.Groups[3].Value,
                Args = m.Groups[4].Value.Trim(), Outputs = m.Groups[5].Value.Trim(), Fixed = m.Groups[6].Value.Trim()
            });
        }
        return list;
    }

    /// <summary>tsc_results.txt → (見出し行, ファイル名→OK)</summary>
    public static (string Header, Dictionary<string, bool> Results) LoadTypeCheck(string root)
    {
        var path = Path.Combine(root, "verification", "tsc_results.txt");
        var dict = new Dictionary<string, bool>(StringComparer.OrdinalIgnoreCase);
        if (!File.Exists(path)) return (string.Empty, dict);
        var lines = File.ReadAllLines(path);
        foreach (var line in lines)
        {
            var m = Regex.Match(line, @"^(OK|NG)\s+(\S+)");
            if (m.Success) dict[m.Groups[2].Value] = m.Groups[1].Value == "OK";
        }
        return (lines.Length > 0 ? lines[0] : string.Empty, dict);
    }

    public static IReadOnlyList<MockTest> LoadMockResults(string root)
    {
        var path = Path.Combine(root, "verification", "mock_results.json");
        if (!File.Exists(path)) return Array.Empty<MockTest>();
        using var doc = JsonDocument.Parse(File.ReadAllText(path));
        var list = new List<MockTest>();
        foreach (var e in doc.RootElement.EnumerateArray())
        {
            var info = e.TryGetProperty("info", out var iv) ? (iv.ValueKind == JsonValueKind.String ? iv.GetString() ?? string.Empty : iv.GetRawText()) : string.Empty;
            list.Add(new MockTest { Name = e.GetProperty("name").GetString() ?? string.Empty, Ok = e.GetProperty("ok").GetBoolean(), Info = info });
        }
        return list;
    }

    public static IReadOnlyList<FlowValidation> LoadFlowValidation(string root)
    {
        var path = Path.Combine(root, "verification", "robin_validation.json");
        if (!File.Exists(path)) return Array.Empty<FlowValidation>();
        using var doc = JsonDocument.Parse(File.ReadAllText(path));
        var list = new List<FlowValidation>();
        foreach (var e in doc.RootElement.EnumerateArray())
        {
            list.Add(new FlowValidation
            {
                File = e.GetProperty("file").GetString() ?? string.Empty,
                Syntax = e.GetProperty("syntax").GetString() ?? string.Empty,
                ActionsChecked = e.GetProperty("actions_checked").GetInt32(),
                Ok = e.GetProperty("ok").GetBoolean(),
                Errors = e.TryGetProperty("errors", out var er) ? er.EnumerateArray().Select(x => x.GetString() ?? string.Empty).ToList() : new List<string>(),
                Warnings = e.TryGetProperty("warnings", out var wr) ? wr.EnumerateArray().Select(x => x.GetString() ?? string.Empty).ToList() : new List<string>()
            });
        }
        return list;
    }

    public static IReadOnlyList<(string RelativePath, long Size)> ListFiles(string root)
    {
        var list = new List<(string, long)>();
        if (!Directory.Exists(root)) return list;
        foreach (var f in Directory.EnumerateFiles(root, "*", SearchOption.AllDirectories))
        {
            var rel = Path.GetRelativePath(root, f).Replace('\\', '/');
            if (rel.StartsWith("viewer/", StringComparison.OrdinalIgnoreCase) || rel.StartsWith(".git", StringComparison.OrdinalIgnoreCase)) continue;
            list.Add((rel, new FileInfo(f).Length));
        }
        list.Sort((a, b) => string.CompareOrdinal(a.Item1, b.Item1));
        return list;
    }
}
