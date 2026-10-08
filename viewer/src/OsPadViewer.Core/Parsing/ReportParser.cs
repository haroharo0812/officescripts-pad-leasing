using System.Text.RegularExpressions;
using OsPadViewer.Core.Model;

namespace OsPadViewer.Core.Parsing;

/// <summary>効率化例集(index.html)の章から、例一覧・連携方式・詳細カード・結論を取り出す。</summary>
public static class ReportParser
{
    /// <summary>詳細カード「例N」と第5章の行番号の対応（カード 12 は端末エミュレーター置換=表の 19 番）。</summary>
    private static readonly Dictionary<int, int> CardToRow = new() { { 12, 19 } };

    public static IReadOnlyList<ExampleRow> ParseExamples(IEnumerable<Section> sections)
    {
        var table = FindTable(sections, "c5", h => h.Contains("業務") && h.Contains("評価"));
        var list = new List<ExampleRow>();
        if (table == null) return list;
        int iNo = Col(table, "#"), iTask = Col(table, "業務"), iCur = Col(table, "現状"), iRoute = Col(table, "経路"),
            iOs = Col(table, "Office Scripts"), iPad = Col(table, "PAD"), iMode = Col(table, "形態"), iRate = Col(table, "評価"), iArt = Col(table, "成果物");
        foreach (var r in table.Rows)
        {
            if (!int.TryParse(Cell(r, iNo), out var no)) continue;
            var art = Cell(r, iArt);
            list.Add(new ExampleRow
            {
                No = no,
                Task = Cell(r, iTask),
                CurrentWork = Cell(r, iCur),
                Route = Cell(r, iRoute),
                ScriptRole = Cell(r, iOs),
                PadRole = Cell(r, iPad),
                Mode = Cell(r, iMode),
                Rating = Cell(r, iRate),
                Artifacts = art,
                ScriptIds = Regex.Matches(art, @"(?<![A-Za-z0-9])(0[1-9]|1[0-3])(?![0-9])").Select(m => m.Groups[1].Value).Distinct().ToList(),
                FlowIds = Regex.Matches(art, @"PAD\d{2}").Select(m => m.Value).Distinct().ToList()
            });
        }
        return list;
    }

    public static IReadOnlyList<RouteRow> ParseRoutes(IEnumerable<Section> sections)
    {
        var table = FindTable(sections, "c3", h => h.Contains("経路") && h.Contains("仕組み"));
        var list = new List<RouteRow>();
        if (table == null) return list;
        for (int i = 0; i < table.Rows.Count; i++)
        {
            var r = table.Rows[i];
            if (r.Count < 6) continue;
            list.Add(new RouteRow
            {
                Id = r[0].Trim(),
                Name = r[1].Trim(),
                Mechanism = r[2].Trim(),
                Mode = r[3].Trim(),
                Rating = r[4].Trim(),
                Evidence = r[5].Trim(),
                Links = i < table.RowLinks.Count ? table.RowLinks[i] : Array.Empty<string>()
            });
        }
        return list;
    }

    public static IReadOnlyList<ExampleCard> ParseCards(IEnumerable<Section> sections)
    {
        var sec = sections.FirstOrDefault(s => s.Id == "c6");
        var list = new List<ExampleCard>();
        if (sec == null) return list;
        foreach (var b in sec.Blocks.OfType<CardBlock>())
        {
            var m = Regex.Match(b.Title, @"^例(\d+)");
            int cardNo = m.Success ? int.Parse(m.Groups[1].Value) : 0;
            int rowNo = CardToRow.TryGetValue(cardNo, out var mapped) ? mapped : cardNo;
            list.Add(new ExampleCard { No = rowNo, Title = b.Title, Level = b.Level, Items = b.Items });
        }
        return list;
    }

    public static IReadOnlyList<(string Title, string Text)> ParseConclusions(IEnumerable<Section> sections)
    {
        var sec = sections.FirstOrDefault(s => s.Id == "c1");
        var kpi = sec?.Blocks.OfType<KpiBlock>().FirstOrDefault();
        return kpi?.Items ?? Array.Empty<(string, string)>();
    }

    private static TableBlock? FindTable(IEnumerable<Section> sections, string sectionId, Func<string, bool> headerMatch)
    {
        var sec = sections.FirstOrDefault(s => s.Id == sectionId);
        if (sec == null) return null;
        return sec.Blocks.OfType<TableBlock>().FirstOrDefault(t => headerMatch(string.Join(" ", t.Header)));
    }

    private static int Col(TableBlock t, string name)
    {
        for (int i = 0; i < t.Header.Count; i++)
            if (t.Header[i].Contains(name, StringComparison.OrdinalIgnoreCase)) return i;
        return -1;
    }

    private static string Cell(IReadOnlyList<string> row, int i) => i >= 0 && i < row.Count ? row[i].Trim() : string.Empty;
}
