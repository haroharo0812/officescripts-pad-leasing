namespace OsPadViewer.App;

/// <summary>配色と共通スタイル（成果物 HTML の青緑系に合わせる）。</summary>
public static class AppTheme
{
    public static readonly Color Accent = Color.FromArgb(0x0B, 0x5D, 0x8A);
    public static readonly Color Accent2 = Color.FromArgb(0x0B, 0x7A, 0x5C);
    public static readonly Color Ink = Color.FromArgb(0x1F, 0x24, 0x30);
    public static readonly Color Sub = Color.FromArgb(0x5A, 0x62, 0x70);
    public static readonly Color Line = Color.FromArgb(0xDD, 0xE1, 0xE8);
    public static readonly Color Bg = Color.FromArgb(0xF2, 0xF4, 0xF7);
    public static readonly Color Card = Color.White;
    public static readonly Color HeaderBg = Color.FromArgb(0xE9, 0xF1, 0xF7);
    public static readonly Color NoteBg = Color.FromArgb(0xFF, 0xF8, 0xE6);
    public static readonly Color NoteRed = Color.FromArgb(0xFD, 0xF0, 0xEF);
    public static readonly Color NoteGreen = Color.FromArgb(0xEE, 0xF8, 0xF2);
    public static readonly Color NoteBlue = Color.FromArgb(0xEA, 0xF3, 0xF9);
    public static readonly Color StepBg = Color.FromArgb(0xF8, 0xFB, 0xF9);
    public static readonly Color Warn = Color.FromArgb(0xB4, 0x53, 0x09);
    public static readonly Color Danger = Color.FromArgb(0xB3, 0x26, 0x1E);
    public static readonly Color Ok = Color.FromArgb(0x15, 0x5E, 0x2F);

    public static Color RatingColor(string rating) => rating.Trim() switch
    {
        "◎" => Accent2,
        "○" => Accent,
        "△" => Warn,
        "×" => Danger,
        _ => Ink
    };

    public static void StyleGrid(DataGridView g)
    {
        g.BackgroundColor = Card;
        g.BorderStyle = BorderStyle.None;
        g.AllowUserToAddRows = false;
        g.AllowUserToDeleteRows = false;
        g.ReadOnly = true;
        g.RowHeadersVisible = false;
        g.SelectionMode = DataGridViewSelectionMode.FullRowSelect;
        g.MultiSelect = false;
        g.AutoSizeRowsMode = DataGridViewAutoSizeRowsMode.AllCells;
        g.ColumnHeadersDefaultCellStyle.BackColor = HeaderBg;
        g.ColumnHeadersDefaultCellStyle.ForeColor = Ink;
        g.ColumnHeadersDefaultCellStyle.Font = new Font(g.Font, FontStyle.Bold);
        g.EnableHeadersVisualStyles = false;
        g.ColumnHeadersHeightSizeMode = DataGridViewColumnHeadersHeightSizeMode.AutoSize;
        g.AlternatingRowsDefaultCellStyle.BackColor = Color.FromArgb(0xFA, 0xFB, 0xFD);
        g.DefaultCellStyle.WrapMode = DataGridViewTriState.True;
        g.DefaultCellStyle.SelectionBackColor = Color.FromArgb(0xD6, 0xE7, 0xF2);
        g.DefaultCellStyle.SelectionForeColor = Ink;
        g.GridColor = Line;
        g.CellBorderStyle = DataGridViewCellBorderStyle.SingleHorizontal;
    }

    public static Label Title(string text, float size = 13f)
    {
        return new Label
        {
            Text = text, AutoSize = true, ForeColor = Accent, Dock = DockStyle.Top, BackColor = Card,
            Font = new Font("Yu Gothic UI", size, FontStyle.Bold), Padding = new Padding(2, 6, 2, 4)
        };
    }

    public static Panel Card_(Control inner, int padding = 10)
    {
        var p = new Panel { BackColor = Card, Padding = new Padding(padding), Dock = DockStyle.Fill };
        inner.Dock = DockStyle.Fill;
        p.Controls.Add(inner);
        return p;
    }
}
