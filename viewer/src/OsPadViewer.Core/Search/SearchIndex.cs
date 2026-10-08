using OsPadViewer.Core.Model;

namespace OsPadViewer.Core.Search;

/// <summary>横断検索の 1 件。Kind: 例 / 経路 / カード / スクリプト / フロー / 手順書 / 例集 / 定義</summary>
public sealed record SearchHit(string Kind, string Key, string Title, string Snippet, object Target);

public static class SearchIndex
{
    /// <summary>空白区切りの AND 検索（大文字小文字を区別しない）。</summary>
    public static IReadOnlyList<SearchHit> Search(Dataset ds, string query, int maxHits = 500)
    {
        var terms = (query ?? string.Empty).Split(new[] { ' ', '　', '\t' }, StringSplitOptions.RemoveEmptyEntries);
        var hits = new List<SearchHit>();
        if (terms.Length == 0) return hits;

        bool Match(string text) => terms.All(t => text.Contains(t, StringComparison.OrdinalIgnoreCase));

        foreach (var e in ds.Examples)
        {
            var text = string.Join("\n", e.No, e.Task, e.CurrentWork, e.Route, e.ScriptRole, e.PadRole, e.Mode, e.Rating, e.Artifacts);
            if (Match(text)) hits.Add(new SearchHit("効率化例", "#" + e.No, e.Task, Snippet(text, terms[0]), e));
        }
        foreach (var r in ds.Routes)
        {
            var text = string.Join("\n", r.Id, r.Name, r.Mechanism, r.Mode, r.Rating, r.Evidence);
            if (Match(text)) hits.Add(new SearchHit("連携方式", r.Id, r.Name, Snippet(text, terms[0]), r));
        }
        foreach (var c in ds.Cards)
        {
            var text = c.PlainText;
            if (Match(text)) hits.Add(new SearchHit("詳細カード", "例#" + c.No, c.Title, Snippet(text, terms[0]), c));
        }
        foreach (var s in ds.Scripts)
        {
            var text = s.FileName + "\n" + s.Summary + "\n" + s.Source;
            if (Match(text)) hits.Add(new SearchHit("Office Script", s.Id, s.FileName, Snippet(text, terms[0]), s));
        }
        foreach (var f in ds.Flows)
        {
            var text = f.FileName + "\n" + f.Summary + "\n" + f.Text;
            if (Match(text)) hits.Add(new SearchHit("PADフロー", f.Id, f.FileName, Snippet(text, terms[0]), f));
        }
        foreach (var sec in ds.ReportSections)
        {
            var text = sec.PlainText();
            if (Match(text)) hits.Add(new SearchHit("効率化例集", sec.Label, sec.Title, Snippet(text, terms[0]), sec));
        }
        foreach (var sec in ds.GuideSections)
        {
            var text = sec.PlainText();
            if (Match(text)) hits.Add(new SearchHit("構築手順書", sec.Label, sec.Title, Snippet(text, terms[0]), sec));
        }
        foreach (var c in ds.Catalog)
        {
            var text = c.Key + " " + c.Args + " " + c.Outputs + " " + c.Fixed;
            if (Match(text)) hits.Add(new SearchHit("PAD定義", c.Module, c.Key, Snippet(text, terms[0]), c));
            if (hits.Count >= maxHits) break;
        }
        return hits.Count > maxHits ? hits.Take(maxHits).ToList() : hits;
    }

    /// <summary>最初の一致位置の前後を切り出す。</summary>
    public static string Snippet(string text, string term, int width = 60)
    {
        var flat = text.Replace("\r", string.Empty).Replace('\n', ' ');
        int i = flat.IndexOf(term, StringComparison.OrdinalIgnoreCase);
        if (i < 0) return flat.Length <= width * 2 ? flat : flat[..(width * 2)] + "…";
        int start = Math.Max(0, i - width);
        int end = Math.Min(flat.Length, i + term.Length + width);
        return (start > 0 ? "…" : string.Empty) + flat[start..end] + (end < flat.Length ? "…" : string.Empty);
    }
}
