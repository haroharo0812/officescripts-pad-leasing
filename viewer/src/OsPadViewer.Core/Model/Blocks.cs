namespace OsPadViewer.Core.Model;

/// <summary>HTML の章の中身を、画面で描き分ける単位に分解したもの。</summary>
public abstract record Block;

public sealed record HeadingBlock(int Level, string Text) : Block;

/// <summary>Kind: "p" / "lead" / "note" / "note red" / "note green" / "note blue" / "step" / "small"</summary>
public sealed record ParagraphBlock(string Text, string Kind, IReadOnlyList<string> Links) : Block;

public sealed record ListBlock(IReadOnlyList<string> Items, bool Ordered) : Block;

public sealed record TableBlock(IReadOnlyList<string> Header, IReadOnlyList<IReadOnlyList<string>> Rows, IReadOnlyList<IReadOnlyList<string>> RowLinks) : Block
{
    public int ColumnCount => Math.Max(Header.Count, Rows.Count == 0 ? 0 : Rows.Max(r => r.Count));
}

public sealed record CodeBlock(string Text) : Block;

/// <summary>矢印でつないだ手順の並び（div.flow）。Kind は "os"/"pad"/"" 。</summary>
public sealed record FlowBlock(IReadOnlyList<(string Text, string Kind)> Steps) : Block;

/// <summary>見出しつきカード（div.excard）。</summary>
public sealed record CardBlock(string Title, string Level, IReadOnlyList<(string Term, string Text)> Items) : Block;

/// <summary>要点カードの並び（div.kpi-grid）。</summary>
public sealed record KpiBlock(IReadOnlyList<(string Title, string Text)> Items) : Block;

/// <summary>章（section.ch）。</summary>
public sealed class Section
{
    public string Id { get; init; } = string.Empty;
    /// <summary>「第1章」「目次」「付録」など。</summary>
    public string Label { get; init; } = string.Empty;
    public string Title { get; init; } = string.Empty;
    public IReadOnlyList<Block> Blocks { get; init; } = Array.Empty<Block>();

    public string DisplayTitle => string.IsNullOrEmpty(Label) ? Title : $"{Label} {Title}";

    /// <summary>検索用の素のテキスト。</summary>
    public string PlainText()
    {
        var sb = new System.Text.StringBuilder();
        sb.AppendLine(DisplayTitle);
        foreach (var b in Blocks) sb.AppendLine(BlockText.Of(b));
        return sb.ToString();
    }
}

public static class BlockText
{
    public static string Of(Block b) => b switch
    {
        HeadingBlock h => h.Text,
        ParagraphBlock p => p.Text,
        ListBlock l => string.Join("\n", l.Items.Select((s, i) => (l.Ordered ? $"{i + 1}. " : "・") + s)),
        TableBlock t => string.Join("\n", new[] { string.Join(" | ", t.Header) }.Concat(t.Rows.Select(r => string.Join(" | ", r)))),
        CodeBlock c => c.Text,
        FlowBlock f => string.Join(" → ", f.Steps.Select(s => s.Text)),
        CardBlock c => c.Title + " " + c.Level + "\n" + string.Join("\n", c.Items.Select(i => i.Term + ": " + i.Text)),
        KpiBlock k => string.Join("\n", k.Items.Select(i => i.Title + " — " + i.Text)),
        _ => string.Empty
    };
}
