using System.Text.RegularExpressions;
using OsPadViewer.Core.Model;

namespace OsPadViewer.Core.Html;

/// <summary>成果物 HTML(index.html / build-guide.html)の section.ch を章とブロックに分解する。</summary>
public static class BlockParser
{
    private static readonly Regex SectionStart = new(@"<section\s+class=""ch""\s+id=""([^""]+)""\s*>", RegexOptions.IgnoreCase | RegexOptions.Compiled);
    private static readonly Regex ElementStart = new(@"<(h3|h4|p|ul|ol|div|pre|table)\b([^>]*)>", RegexOptions.IgnoreCase | RegexOptions.Compiled);

    public static IReadOnlyList<Section> ParseSections(string html)
    {
        var list = new List<Section>();
        foreach (Match m in SectionStart.Matches(html))
        {
            int start = m.Index + m.Length;
            int end = HtmlText.FindMatchingEnd(html, "section", start);
            if (end < 0) end = html.Length;
            string inner = html[start..end];
            var h2 = Regex.Match(inner, @"<h2>(.*?)</h2>", RegexOptions.Singleline);
            string label = string.Empty, title = string.Empty;
            if (h2.Success)
            {
                var num = Regex.Match(h2.Groups[1].Value, @"<span class=""num"">(.*?)</span>", RegexOptions.Singleline);
                label = num.Success ? HtmlText.Inline(num.Groups[1].Value) : string.Empty;
                title = HtmlText.Inline(num.Success ? h2.Groups[1].Value.Replace(num.Value, string.Empty) : h2.Groups[1].Value);
                inner = inner.Replace(h2.Value, string.Empty);
            }
            list.Add(new Section { Id = m.Groups[1].Value, Label = label, Title = title, Blocks = ParseBlocks(inner) });
        }
        return list;
    }

    /// <summary>章の内側 HTML を上から順にブロックへ。</summary>
    public static IReadOnlyList<Block> ParseBlocks(string html)
    {
        var blocks = new List<Block>();
        int pos = 0;
        while (pos < html.Length)
        {
            var m = ElementStart.Match(html, pos);
            if (!m.Success) break;
            string tag = m.Groups[1].Value.ToLowerInvariant();
            string attrs = m.Groups[2].Value;
            int contentStart = m.Index + m.Length;
            int end = HtmlText.FindMatchingEnd(html, tag, contentStart);
            if (end < 0) { pos = contentStart; continue; }
            string inner = html[contentStart..end];
            string cls = HtmlText.Attribute(attrs, "class");
            pos = end + tag.Length + 3;

            switch (tag)
            {
                case "h3": blocks.Add(new HeadingBlock(3, HtmlText.Inline(inner))); break;
                case "h4": blocks.Add(new HeadingBlock(4, HtmlText.Inline(inner))); break;
                case "p":
                    {
                        var text = HtmlText.Strip(inner);
                        if (text.Length > 0) blocks.Add(new ParagraphBlock(text, cls.Contains("lead") ? "lead" : cls.Contains("small") ? "small" : "p", HtmlText.Links(inner)));
                        break;
                    }
                case "ul":
                case "ol":
                    blocks.Add(new ListBlock(ParseListItems(inner), tag == "ol")); break;
                case "pre": blocks.Add(new CodeBlock(System.Net.WebUtility.HtmlDecode(Regex.Replace(inner, "<[^>]+>", string.Empty)).Trim())); break;
                case "table": blocks.Add(ParseTable(inner)); break;
                case "div":
                    ParseDiv(cls, inner, blocks);
                    break;
            }
        }
        return blocks;
    }

    private static void ParseDiv(string cls, string inner, List<Block> blocks)
    {
        if (cls.Contains("toc")) return; // 目次リンクは章一覧で代替
        if (cls.Contains("tblwrap"))
        {
            var t = Regex.Match(inner, @"<table\b[^>]*>(.*?)</table>", RegexOptions.Singleline | RegexOptions.IgnoreCase);
            if (t.Success) blocks.Add(ParseTable(t.Groups[1].Value));
            return;
        }
        if (cls.Contains("note"))
        {
            var kind = "note" + (cls.Contains("red") ? " red" : cls.Contains("green") ? " green" : cls.Contains("blue") ? " blue" : string.Empty);
            blocks.Add(new ParagraphBlock(HtmlText.Strip(inner), kind, HtmlText.Links(inner)));
            return;
        }
        if (cls.Contains("step"))
        {
            var n = Regex.Match(inner, @"<b class=""n"">(.*?)</b>", RegexOptions.Singleline);
            var body = n.Success ? inner.Replace(n.Value, string.Empty) : inner;
            var prefix = n.Success ? "手順 " + HtmlText.Inline(n.Groups[1].Value) + ": " : string.Empty;
            blocks.Add(new ParagraphBlock(prefix + HtmlText.Strip(body), "step", HtmlText.Links(inner)));
            return;
        }
        if (cls.Contains("flow"))
        {
            var steps = new List<(string, string)>();
            foreach (Match s in Regex.Matches(inner, @"<span class=""(?:step|s)([^""]*)"">(.*?)</span>", RegexOptions.Singleline))
            {
                var k = s.Groups[1].Value.Contains("os") ? "os" : s.Groups[1].Value.Contains("pad") ? "pad" : string.Empty;
                steps.Add((HtmlText.Inline(s.Groups[2].Value), k));
            }
            if (steps.Count > 0) blocks.Add(new FlowBlock(steps));
            return;
        }
        if (cls.Contains("excard"))
        {
            var hd = Regex.Match(inner, @"<div class=""hd"">(.*?)</div>", RegexOptions.Singleline);
            string title = string.Empty, level = string.Empty;
            if (hd.Success)
            {
                var lv = Regex.Match(hd.Groups[1].Value, @"<span class=""lv"">(.*?)</span>", RegexOptions.Singleline);
                level = lv.Success ? HtmlText.Inline(lv.Groups[1].Value) : string.Empty;
                title = HtmlText.Inline(lv.Success ? hd.Groups[1].Value.Replace(lv.Value, string.Empty) : hd.Groups[1].Value);
            }
            var items = new List<(string, string)>();
            foreach (Match d in Regex.Matches(inner, @"<dt>(.*?)</dt>\s*<dd>(.*?)</dd>", RegexOptions.Singleline))
                items.Add((HtmlText.Inline(d.Groups[1].Value), FlowAwareText(d.Groups[2].Value)));
            blocks.Add(new CardBlock(title, level, items));
            return;
        }
        if (cls.Contains("kpi-grid"))
        {
            var items = new List<(string, string)>();
            foreach (Match k in Regex.Matches(inner, @"<div class=""kpi""><div class=""t"">(.*?)</div><div class=""d"">(.*?)</div></div>", RegexOptions.Singleline))
                items.Add((HtmlText.Inline(k.Groups[1].Value), HtmlText.Strip(k.Groups[2].Value)));
            blocks.Add(new KpiBlock(items));
            return;
        }
        // その他の div は中身を再帰的に処理
        blocks.AddRange(ParseBlocks(inner));
    }

    /// <summary>dd の中に div.flow が入っている場合は「A → B → C」の形にする。</summary>
    private static string FlowAwareText(string html)
    {
        var flow = Regex.Match(html, @"<div class=""flow"">(.*?)</div>", RegexOptions.Singleline);
        if (!flow.Success) return HtmlText.Strip(html);
        var steps = Regex.Matches(flow.Groups[1].Value, @"<span class=""(?:step|s)[^""]*"">(.*?)</span>", RegexOptions.Singleline)
            .Select(s => HtmlText.Inline(s.Groups[1].Value));
        return string.Join(" → ", steps);
    }

    public static IReadOnlyList<string> ParseListItems(string inner)
    {
        var items = new List<string>();
        int pos = 0;
        while (true)
        {
            var m = Regex.Match(inner[pos..], @"<li\b[^>]*>", RegexOptions.IgnoreCase);
            if (!m.Success) break;
            int start = pos + m.Index + m.Length;
            int end = HtmlText.FindMatchingEnd(inner, "li", start);
            if (end < 0) end = inner.Length;
            items.Add(HtmlText.Strip(inner[start..end]));
            pos = end + 5;
            if (pos >= inner.Length) break;
        }
        return items;
    }

    public static TableBlock ParseTable(string inner)
    {
        var header = new List<string>();
        var rows = new List<IReadOnlyList<string>>();
        var links = new List<IReadOnlyList<string>>();
        foreach (Match tr in Regex.Matches(inner, @"<tr\b[^>]*>(.*?)</tr>", RegexOptions.Singleline | RegexOptions.IgnoreCase))
        {
            var cells = Regex.Matches(tr.Groups[1].Value, @"<(t[hd])\b[^>]*>(.*?)</\1>", RegexOptions.Singleline | RegexOptions.IgnoreCase);
            if (cells.Count == 0) continue;
            bool allTh = cells.Cast<Match>().All(c => c.Groups[1].Value.Equals("th", StringComparison.OrdinalIgnoreCase));
            var texts = cells.Cast<Match>().Select(c => HtmlText.Strip(c.Groups[2].Value)).ToList();
            if (allTh && header.Count == 0 && rows.Count == 0) { header.AddRange(texts); continue; }
            rows.Add(texts);
            links.Add(cells.Cast<Match>().SelectMany(c => HtmlText.Links(c.Groups[2].Value)).Distinct().ToList());
        }
        return new TableBlock(header, rows, links);
    }
}
