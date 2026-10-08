using OsPadViewer.Core.Model;

namespace OsPadViewer.App.Controls;

/// <summary>章のブロックを RichTextBox に描く。見出し・注記・手順・表・矢印手順・カードを描き分ける。</summary>
public static class BlockRenderer
{
    public static void Render(RichTextBox rtb, Section section, float fontSize)
    {
        rtb.SuspendLayout();
        rtb.Clear();
        var baseFont = new Font("Yu Gothic UI", fontSize);
        var monoFont = new Font("Consolas", fontSize);
        rtb.Font = baseFont;
        Append(rtb, section.DisplayTitle + "\n", new Font("Yu Gothic UI", fontSize + 5f, FontStyle.Bold), AppTheme.Accent);
        Append(rtb, "\n", baseFont, AppTheme.Ink);
        foreach (var b in section.Blocks) RenderBlock(rtb, b, fontSize, baseFont, monoFont);
        rtb.SelectionStart = 0;
        rtb.ScrollToCaret();
        rtb.ResumeLayout();
    }

    public static void RenderBlock(RichTextBox rtb, Block b, float fontSize, Font baseFont, Font monoFont)
    {
        switch (b)
        {
            case HeadingBlock h:
                Append(rtb, "\n" + h.Text + "\n", new Font("Yu Gothic UI", fontSize + (h.Level == 3 ? 2.5f : 1f), FontStyle.Bold), h.Level == 3 ? AppTheme.Accent : AppTheme.Ink);
                break;
            case ParagraphBlock p:
                {
                    var (prefix, color, back) = p.Kind switch
                    {
                        "lead" => ("", AppTheme.Ink, AppTheme.NoteBlue),
                        "note" => ("【注】", AppTheme.Ink, AppTheme.NoteBg),
                        "note red" => ("【注意】", AppTheme.Danger, AppTheme.NoteRed),
                        "note green" => ("【補足】", AppTheme.Ok, AppTheme.NoteGreen),
                        "note blue" => ("【参考】", AppTheme.Accent, AppTheme.NoteBlue),
                        "step" => ("", AppTheme.Ink, AppTheme.StepBg),
                        "small" => ("", AppTheme.Sub, Color.Empty),
                        _ => ("", AppTheme.Ink, Color.Empty)
                    };
                    var font = p.Kind == "small" ? new Font("Yu Gothic UI", fontSize - 1f) : baseFont;
                    if (prefix.Length > 0) Append(rtb, prefix + " ", new Font(baseFont, FontStyle.Bold), color, back);
                    Append(rtb, p.Text + "\n", font, color, back);
                    foreach (var l in p.Links.Where(l => l.StartsWith("http", StringComparison.OrdinalIgnoreCase)))
                        Append(rtb, "   出典: " + l + "\n", new Font("Yu Gothic UI", fontSize - 1f), AppTheme.Sub);
                    if (p.Kind != "p" && p.Kind != "small") Append(rtb, "\n", baseFont, AppTheme.Ink);
                    break;
                }
            case ListBlock l:
                for (int i = 0; i < l.Items.Count; i++)
                    Append(rtb, (l.Ordered ? $"  {i + 1}. " : "  ・ ") + l.Items[i].Replace("\n", "\n     ") + "\n", baseFont, AppTheme.Ink);
                Append(rtb, "\n", baseFont, AppTheme.Ink);
                break;
            case CodeBlock c:
                Append(rtb, c.Text + "\n\n", monoFont, AppTheme.Ink, Color.FromArgb(0xEE, 0xF2, 0xF6));
                break;
            case FlowBlock f:
                {
                    for (int i = 0; i < f.Steps.Count; i++)
                    {
                        var (text, kind) = f.Steps[i];
                        var back = kind == "os" ? Color.FromArgb(0xFF, 0xF3, 0xE0) : kind == "pad" ? AppTheme.NoteGreen : AppTheme.NoteBlue;
                        Append(rtb, " " + text + " ", new Font(baseFont, FontStyle.Bold), AppTheme.Ink, back);
                        if (i < f.Steps.Count - 1) Append(rtb, " → ", new Font(baseFont, FontStyle.Bold), AppTheme.Accent);
                    }
                    Append(rtb, "\n\n", baseFont, AppTheme.Ink);
                    break;
                }
            case TableBlock t:
                RenderTable(rtb, t, fontSize, baseFont);
                break;
            case CardBlock card:
                Append(rtb, "■ " + card.Title + (card.Level.Length > 0 ? "   [" + card.Level + "]" : string.Empty) + "\n", new Font("Yu Gothic UI", fontSize + 1f, FontStyle.Bold), Color.White, AppTheme.Accent);
                foreach (var (term, text) in card.Items)
                {
                    Append(rtb, term + ": ", new Font(baseFont, FontStyle.Bold), AppTheme.Accent);
                    Append(rtb, text + "\n", baseFont, AppTheme.Ink);
                }
                Append(rtb, "\n", baseFont, AppTheme.Ink);
                break;
            case KpiBlock k:
                foreach (var (title, text) in k.Items)
                {
                    Append(rtb, "◆ " + title + "\n", new Font(baseFont, FontStyle.Bold), AppTheme.Accent, AppTheme.NoteBlue);
                    Append(rtb, text + "\n\n", baseFont, AppTheme.Ink);
                }
                break;
        }
    }

    /// <summary>表は「列名: 値」を行ごとに並べる形で描く（横幅に依存しない）。</summary>
    private static void RenderTable(RichTextBox rtb, TableBlock t, float fontSize, Font baseFont)
    {
        var bold = new Font(baseFont, FontStyle.Bold);
        if (t.Header.Count > 0)
            Append(rtb, "[表] " + string.Join(" / ", t.Header) + "\n", bold, AppTheme.Ink, AppTheme.HeaderBg);
        for (int r = 0; r < t.Rows.Count; r++)
        {
            var row = t.Rows[r];
            // 先頭列が連番(#)の表では番号を二重に出さない
            if (!(row.Count > 0 && row[0].Trim() == (r + 1).ToString())) Append(rtb, $"{r + 1}. ", bold, AppTheme.Accent);
            for (int c = 0; c < row.Count; c++)
            {
                var name = c < t.Header.Count ? t.Header[c] : $"列{c + 1}";
                var val = row[c].Replace("\n", " ");
                if (c == 0) Append(rtb, val + "\n", bold, AppTheme.Ink);
                else
                {
                    Append(rtb, "    " + name + ": ", new Font("Yu Gothic UI", fontSize - 0.5f, FontStyle.Bold), AppTheme.Sub);
                    Append(rtb, val + "\n", baseFont, AppTheme.Ink);
                }
            }
            if (r < t.RowLinks.Count)
                foreach (var l in t.RowLinks[r].Where(l => l.StartsWith("http", StringComparison.OrdinalIgnoreCase)))
                    Append(rtb, "    出典: " + l + "\n", new Font("Yu Gothic UI", fontSize - 1f), AppTheme.Sub);
        }
        Append(rtb, "\n", baseFont, AppTheme.Ink);
    }

    public static void Append(RichTextBox rtb, string text, Font font, Color color, Color back = default)
    {
        int start = rtb.TextLength;
        rtb.AppendText(text);
        rtb.Select(start, text.Length);
        rtb.SelectionFont = font;
        rtb.SelectionColor = color;
        rtb.SelectionBackColor = back.IsEmpty ? rtb.BackColor : back;
        rtb.Select(rtb.TextLength, 0);
    }
}
