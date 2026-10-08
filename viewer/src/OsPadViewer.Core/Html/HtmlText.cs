using System.Net;
using System.Text.RegularExpressions;

namespace OsPadViewer.Core.Html;

/// <summary>HTML 断片をテキストに変換する小さな道具。外部パッケージは使わない。</summary>
public static class HtmlText
{
    private static readonly Regex TagRegex = new("<[^>]+>", RegexOptions.Compiled);

    /// <summary>タグを落として素のテキストにする。改行は &lt;br&gt;・&lt;/p&gt;・&lt;/li&gt; の位置に残す。</summary>
    public static string Strip(string html)
    {
        if (string.IsNullOrEmpty(html)) return string.Empty;
        var s = html;
        s = Regex.Replace(s, @"<br\s*/?>", "\n", RegexOptions.IgnoreCase);
        s = Regex.Replace(s, @"</(p|li|div|tr|h[1-6])\s*>", "\n", RegexOptions.IgnoreCase);
        s = Regex.Replace(s, @"</t[dh]\s*>", "\t", RegexOptions.IgnoreCase);
        s = TagRegex.Replace(s, string.Empty);
        s = WebUtility.HtmlDecode(s);
        s = s.Replace("\r\n", "\n").Replace('\r', '\n');
        s = Regex.Replace(s, @"[ \t　]+", " ");
        s = Regex.Replace(s, @" *\n *", "\n");
        s = Regex.Replace(s, @"\n{3,}", "\n\n");
        return s.Trim();
    }

    /// <summary>空白を 1 行に潰した表示用テキスト。</summary>
    public static string Inline(string html) => Regex.Replace(Strip(html), @"\s*\n\s*", " ").Trim();

    /// <summary>href 属性をすべて取り出す（重複は除く）。</summary>
    public static IReadOnlyList<string> Links(string html)
    {
        var list = new List<string>();
        foreach (Match m in Regex.Matches(html ?? string.Empty, @"href\s*=\s*""([^""]+)""", RegexOptions.IgnoreCase))
        {
            var url = WebUtility.HtmlDecode(m.Groups[1].Value);
            if (!list.Contains(url)) list.Add(url);
        }
        return list;
    }

    /// <summary>&lt;span class="badge b-xxx"&gt;…&lt;/span&gt; のラベル文字列を取り出す（公式／検証済 など）。</summary>
    public static IReadOnlyList<string> Badges(string html)
    {
        var list = new List<string>();
        foreach (Match m in Regex.Matches(html ?? string.Empty, @"<span[^>]*class=""[^""]*\bbadge\b[^""]*""[^>]*>(.*?)</span>", RegexOptions.Singleline | RegexOptions.IgnoreCase))
        {
            var t = Inline(m.Groups[1].Value);
            if (t.Length > 0 && !list.Contains(t)) list.Add(t);
        }
        return list;
    }

    /// <summary>開始タグの属性文字列から値を取り出す。</summary>
    public static string Attribute(string attrs, string name)
    {
        var m = Regex.Match(attrs ?? string.Empty, $@"\b{name}\s*=\s*""([^""]*)""", RegexOptions.IgnoreCase);
        return m.Success ? WebUtility.HtmlDecode(m.Groups[1].Value) : string.Empty;
    }

    /// <summary>入れ子を数えて、開始タグ直後の位置から対応する終了タグの位置を返す。見つからなければ -1。</summary>
    public static int FindMatchingEnd(string html, string tag, int contentStart)
    {
        var re = new Regex($@"<(/?){tag}\b[^>]*?(/?)>", RegexOptions.IgnoreCase);
        int depth = 1;
        int pos = contentStart;
        while (pos < html.Length)
        {
            var m = re.Match(html, pos);
            if (!m.Success) return -1;
            bool isClose = m.Groups[1].Value == "/";
            bool selfClose = m.Groups[2].Value == "/";
            if (isClose) depth--;
            else if (!selfClose) depth++;
            if (depth == 0) return m.Index;
            pos = m.Index + m.Length;
        }
        return -1;
    }
}
