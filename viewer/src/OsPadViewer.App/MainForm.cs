using System.Diagnostics;
using OsPadViewer.App.Controls;
using OsPadViewer.Core.Model;
using OsPadViewer.Core.Parsing;
using OsPadViewer.Core.Search;

namespace OsPadViewer.App;

/// <summary>Office Scripts × PAD 調査結果ビューアーのメイン画面。成果物 HTML/ts/txt/json を直接読む。</summary>
public sealed class MainForm : Form
{
    private readonly AppSettings _settings = AppSettings.Load();
    private Dataset _ds = new();
    private float _fontSize;
    public string? ShotsDirectory { get; set; }
    public int ExitCode { get; private set; }

    private readonly TabControl _tabs = new() { Dock = DockStyle.Fill };
    private readonly ToolStripStatusLabel _status = new() { Spring = true, TextAlign = ContentAlignment.MiddleLeft };
    private readonly ToolStripStatusLabel _counts = new();

    // ① ホーム
    private readonly FlowLayoutPanel _kpiPanel = new() { Dock = DockStyle.Top, AutoSize = true, Padding = new Padding(6), BackColor = AppTheme.Bg };
    private readonly RichTextBox _homeText = new() { Dock = DockStyle.Fill, ReadOnly = true, BorderStyle = BorderStyle.None, DetectUrls = true };
    private readonly DataGridView _fileGrid = new() { Dock = DockStyle.Fill };
    private readonly Label _warnLabel = new() { Dock = DockStyle.Bottom, AutoSize = true, ForeColor = AppTheme.Danger, Padding = new Padding(6) };

    // ② 効率化例
    private readonly ComboBox _exRating = new() { DropDownStyle = ComboBoxStyle.DropDownList, Width = 90 };
    private readonly ComboBox _exMode = new() { DropDownStyle = ComboBoxStyle.DropDownList, Width = 150 };
    private readonly CheckBox _exHasArtifacts = new() { Text = "成果物ありのみ", AutoSize = true };
    private readonly TextBox _exKeyword = new() { Width = 220 };
    private readonly DataGridView _exGrid = new() { Dock = DockStyle.Fill };
    private readonly RichTextBox _exDetail = new() { Dock = DockStyle.Fill, ReadOnly = true, BorderStyle = BorderStyle.None, DetectUrls = true };
    private readonly FlowLayoutPanel _exLinks = new() { Dock = DockStyle.Top, AutoSize = true, Padding = new Padding(4), BackColor = AppTheme.HeaderBg };
    private List<ExampleRow> _exView = new();

    // ③ 連携方式
    private readonly DataGridView _routeGrid = new() { Dock = DockStyle.Fill };
    private readonly RichTextBox _routeDetail = new() { Dock = DockStyle.Fill, ReadOnly = true, BorderStyle = BorderStyle.None, DetectUrls = true };

    // ④ 効率化例集(全文) / ⑦ 構築手順書
    private readonly ListBox _reportList = new() { Dock = DockStyle.Fill, IntegralHeight = false };
    private readonly RichTextBox _reportText = new() { Dock = DockStyle.Fill, ReadOnly = true, BorderStyle = BorderStyle.None, DetectUrls = true };
    private readonly TreeView _guideTree = new() { Dock = DockStyle.Fill, HideSelection = false };
    private readonly RichTextBox _guideText = new() { Dock = DockStyle.Fill, ReadOnly = true, BorderStyle = BorderStyle.None, DetectUrls = true };

    // ⑤ Office Scripts
    private readonly ListBox _scriptList = new() { Dock = DockStyle.Fill, IntegralHeight = false };
    private readonly RichTextBox _scriptInfo = new() { Dock = DockStyle.Top, Height = 190, ReadOnly = true, BorderStyle = BorderStyle.None };
    private readonly TextBox _scriptSource = new() { Dock = DockStyle.Fill, Multiline = true, ReadOnly = true, ScrollBars = ScrollBars.Both, WordWrap = false, Font = new Font("Consolas", 9.5f) };

    // ⑥ PAD フロー
    private readonly ListBox _flowList = new() { Dock = DockStyle.Fill, IntegralHeight = false };
    private readonly RichTextBox _flowInfo = new() { Dock = DockStyle.Top, Height = 210, ReadOnly = true, BorderStyle = BorderStyle.None };
    private readonly TextBox _flowText = new() { Dock = DockStyle.Fill, Multiline = true, ReadOnly = true, ScrollBars = ScrollBars.Both, WordWrap = false, Font = new Font("Consolas", 9.5f) };
    private readonly ComboBox _catModule = new() { DropDownStyle = ComboBoxStyle.DropDownList, Width = 160 };
    private readonly TextBox _catKeyword = new() { Width = 260 };
    private readonly DataGridView _catGrid = new() { Dock = DockStyle.Fill };
    private readonly Label _catCount = new() { AutoSize = true, Padding = new Padding(8, 6, 0, 0), ForeColor = AppTheme.Sub };
    private readonly TabControl _flowTabs = new() { Dock = DockStyle.Fill };

    // ⑧ 横断検索
    private readonly TextBox _searchBox = new() { Width = 360 };
    private readonly DataGridView _searchGrid = new() { Dock = DockStyle.Fill };
    private readonly Label _searchCount = new() { AutoSize = true, Padding = new Padding(8, 6, 0, 0), ForeColor = AppTheme.Sub };
    private List<SearchHit> _hits = new();

    private TabPage _pHome = null!, _pExamples = null!, _pRoutes = null!, _pReport = null!, _pScripts = null!, _pFlows = null!, _pGuide = null!, _pSearch = null!;

    public MainForm(string? root)
    {
        _fontSize = _settings.FontSize;
        Text = "Office Scripts × PAD 調査結果ビューアー";
        Width = Math.Max(1000, _settings.WindowWidth);
        Height = Math.Max(700, _settings.WindowHeight);
        StartPosition = FormStartPosition.CenterScreen;
        BackColor = AppTheme.Bg;
        try { Icon = Icon.ExtractAssociatedIcon(Application.ExecutablePath); } catch { /* 無くても可 */ }

        BuildMenu();
        BuildTabs();
        var status = new StatusStrip();
        status.Items.Add(_status);
        status.Items.Add(_counts);
        Controls.Add(_tabs);
        Controls.Add(status);
        _tabs.BringToFront();

        var start = root ?? _settings.LastRoot;
        if (start == null || !DatasetLoader.LooksLikeDataset(start))
            start = DatasetLoader.FindDefaultRoot(AppContext.BaseDirectory);
        if (start != null) LoadDataset(start);
        else _status.Text = "成果物フォルダーが見つかりません。[ファイル]→[フォルダーを開く] で officescripts-pad-leasing を選んでください。";

        Shown += async (_, _) => { if (ShotsDirectory != null) await TakeShotsAsync(); };
        FormClosing += (_, _) => { _settings.WindowWidth = Width; _settings.WindowHeight = Height; _settings.FontSize = _fontSize; _settings.Save(); };
    }

    // ---------------------------------------------------------------- メニュー
    private void BuildMenu()
    {
        var menu = new MenuStrip();
        var file = new ToolStripMenuItem("ファイル(&F)");
        file.DropDownItems.Add("フォルダーを開く(&O)...", null, (_, _) => OpenFolderDialog());
        file.DropDownItems.Add(new ToolStripMenuItem("再読み込み(&R)", null, (_, _) => Reload()) { ShortcutKeys = Keys.F5 });
        file.DropDownItems.Add(new ToolStripSeparator());
        file.DropDownItems.Add("終了(&X)", null, (_, _) => Close());
        var view = new ToolStripMenuItem("表示(&V)");
        view.DropDownItems.Add(new ToolStripMenuItem("文字を大きく", null, (_, _) => ChangeFont(+1)) { ShortcutKeys = Keys.Control | Keys.Oemplus });
        view.DropDownItems.Add(new ToolStripMenuItem("文字を小さく", null, (_, _) => ChangeFont(-1)) { ShortcutKeys = Keys.Control | Keys.OemMinus });
        view.DropDownItems.Add(new ToolStripMenuItem("標準の大きさ", null, (_, _) => ChangeFont(0)) { ShortcutKeys = Keys.Control | Keys.D0 });
        view.DropDownItems.Add(new ToolStripSeparator());
        view.DropDownItems.Add("効率化例集をブラウザーで開く", null, (_, _) => OpenPath(Path.Combine(_ds.RootPath, DatasetLoader.ReportFile)));
        view.DropDownItems.Add("構築手順書をブラウザーで開く", null, (_, _) => OpenPath(Path.Combine(_ds.RootPath, DatasetLoader.GuideFile)));
        view.DropDownItems.Add("成果物フォルダーをエクスプローラーで開く", null, (_, _) => OpenPath(_ds.RootPath));
        var help = new ToolStripMenuItem("ヘルプ(&H)");
        help.DropDownItems.Add("バージョン情報", null, (_, _) => MessageBox.Show(this,
            "Office Scripts × PAD 調査結果ビューアー 1.0\n\n成果物フォルダー(index.html / build-guide.html / scripts / pad / verification)を直接読んで表示します。データベースは使いません。\n元の成果物を書き換えたら F5 で再読み込みしてください。",
            "バージョン情報", MessageBoxButtons.OK, MessageBoxIcon.Information));
        menu.Items.AddRange(new ToolStripItem[] { file, view, help });
        MainMenuStrip = menu;
        Controls.Add(menu);
    }

    private void OpenFolderDialog()
    {
        using var dlg = new FolderBrowserDialog { Description = "officescripts-pad-leasing フォルダー(index.html と build-guide.html があるフォルダー)を選んでください", UseDescriptionForTitle = true };
        if (Directory.Exists(_ds.RootPath)) dlg.InitialDirectory = _ds.RootPath;
        if (dlg.ShowDialog(this) != DialogResult.OK) return;
        if (!DatasetLoader.LooksLikeDataset(dlg.SelectedPath))
        {
            MessageBox.Show(this, "index.html と build-guide.html が見つかりません。", "読み込めません", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            return;
        }
        LoadDataset(dlg.SelectedPath);
    }

    private void Reload() { if (Directory.Exists(_ds.RootPath)) LoadDataset(_ds.RootPath); }

    private void ChangeFont(int delta)
    {
        _fontSize = delta == 0 ? 9.5f : Math.Clamp(_fontSize + delta, 7f, 18f);
        ApplyFontSize();
    }

    private static void OpenPath(string path)
    {
        if (string.IsNullOrEmpty(path)) return;
        try { Process.Start(new ProcessStartInfo(path) { UseShellExecute = true }); }
        catch (Exception ex) { MessageBox.Show(ex.Message, "開けません", MessageBoxButtons.OK, MessageBoxIcon.Warning); }
    }

    // ---------------------------------------------------------------- タブ構築
    private void BuildTabs()
    {
        _tabs.Padding = new Point(14, 6);
        _pHome = new TabPage("① ホーム");
        _pExamples = new TabPage("② 効率化例(20件)");
        _pRoutes = new TabPage("③ 連携方式(可否)");
        _pReport = new TabPage("④ 効率化例集(全文)");
        _pScripts = new TabPage("⑤ Office Scripts");
        _pFlows = new TabPage("⑥ PADフロー・定義");
        _pGuide = new TabPage("⑦ 構築手順書");
        _pSearch = new TabPage("⑧ 横断検索");
        foreach (var p in new[] { _pHome, _pExamples, _pRoutes, _pReport, _pScripts, _pFlows, _pGuide, _pSearch }) { p.BackColor = AppTheme.Bg; p.Padding = new Padding(6); }
        BuildHome(); BuildExamples(); BuildRoutes(); BuildReport(); BuildScripts(); BuildFlows(); BuildGuide(); BuildSearch();
        _tabs.TabPages.AddRange(new[] { _pHome, _pExamples, _pRoutes, _pReport, _pScripts, _pFlows, _pGuide, _pSearch });
    }

    private static SplitContainer Split(Orientation o, int distance)
    {
        var sc = new SplitContainer { Dock = DockStyle.Fill, Orientation = o, BackColor = AppTheme.Line, SplitterWidth = 6 };
        sc.Panel1.BackColor = AppTheme.Card; sc.Panel2.BackColor = AppTheme.Card;
        // SplitterDistance は表示後に設定する(生成直後の代入は例外になり得る)
        sc.HandleCreated += (_, _) => { try { sc.SplitterDistance = distance; } catch { /* 小さいウィンドウ */ } };
        return sc;
    }

    private static FlowLayoutPanel Toolbar(params Control[] items)
    {
        var p = new FlowLayoutPanel { Dock = DockStyle.Top, AutoSize = true, Padding = new Padding(4), BackColor = AppTheme.Card, WrapContents = true };
        foreach (var c in items) { c.Margin = new Padding(4, 6, 4, 4); p.Controls.Add(c); }
        return p;
    }

    private static Label L(string text) => new() { Text = text, AutoSize = true, Padding = new Padding(0, 4, 0, 0) };

    private void BuildHome()
    {
        var sc = Split(Orientation.Vertical, 760);
        var left = new Panel { Dock = DockStyle.Fill, BackColor = AppTheme.Card };
        left.Controls.Add(_homeText);
        left.Controls.Add(_kpiPanel);
        left.Controls.Add(_warnLabel);
        sc.Panel1.Controls.Add(left);
        AppTheme.StyleGrid(_fileGrid);
        _fileGrid.Columns.Add("path", "同梱ファイル(ダブルクリックで開く)");
        _fileGrid.Columns.Add("size", "サイズ");
        _fileGrid.Columns[0].AutoSizeMode = DataGridViewAutoSizeColumnMode.Fill;
        _fileGrid.Columns[1].Width = 90;
        _fileGrid.CellDoubleClick += (_, e) => { if (e.RowIndex >= 0) OpenPath(Path.Combine(_ds.RootPath, (string)_fileGrid.Rows[e.RowIndex].Cells[0].Value!)); };
        var right = new Panel { Dock = DockStyle.Fill, BackColor = AppTheme.Card };
        right.Controls.Add(_fileGrid);
        right.Controls.Add(AppTheme.Title("同梱ファイル", 11f));
        _fileGrid.BringToFront();
        sc.Panel2.Controls.Add(right);
        _pHome.Controls.Add(sc);
    }

    private void BuildExamples()
    {
        _exRating.Items.AddRange(new object[] { "評価: すべて", "◎", "○", "△", "×" }); _exRating.SelectedIndex = 0;
        _exMode.Items.Add("形態: すべて"); _exMode.SelectedIndex = 0;
        var clear = new Button { Text = "クリア", AutoSize = true };
        clear.Click += (_, _) => { _exRating.SelectedIndex = 0; _exMode.SelectedIndex = 0; _exHasArtifacts.Checked = false; _exKeyword.Text = string.Empty; };
        var bar = Toolbar(L("絞り込み:"), _exRating, _exMode, _exHasArtifacts, L("キーワード:"), _exKeyword, clear);
        _exRating.SelectedIndexChanged += (_, _) => FillExamples();
        _exMode.SelectedIndexChanged += (_, _) => FillExamples();
        _exHasArtifacts.CheckedChanged += (_, _) => FillExamples();
        _exKeyword.TextChanged += (_, _) => FillExamples();

        AppTheme.StyleGrid(_exGrid);
        AddCol(_exGrid, "no", "#", 40);
        AddCol(_exGrid, "task", "業務", 240);
        AddCol(_exGrid, "route", "経路", 70);
        AddCol(_exGrid, "os", "Office Scripts の役割", 260);
        AddCol(_exGrid, "pad", "PAD の役割", 260);
        AddCol(_exGrid, "mode", "形態", 90);
        AddCol(_exGrid, "rating", "評価", 50);
        AddCol(_exGrid, "art", "成果物", 120);
        _exGrid.SelectionChanged += (_, _) => ShowExampleDetail();
        _exGrid.CellFormatting += (_, e) =>
        {
            if (e.ColumnIndex == 6 && e.Value is string r) { e.CellStyle!.ForeColor = AppTheme.RatingColor(r); e.CellStyle.Font = new Font(_exGrid.Font, FontStyle.Bold); }
        };

        var sc = Split(Orientation.Horizontal, 300);
        var top = new Panel { Dock = DockStyle.Fill, BackColor = AppTheme.Card };
        top.Controls.Add(_exGrid); top.Controls.Add(bar); _exGrid.BringToFront();
        sc.Panel1.Controls.Add(top);
        var bottom = new Panel { Dock = DockStyle.Fill, BackColor = AppTheme.Card };
        bottom.Controls.Add(_exDetail); bottom.Controls.Add(_exLinks); _exDetail.BringToFront();
        sc.Panel2.Controls.Add(bottom);
        _pExamples.Controls.Add(sc);
    }

    private void BuildRoutes()
    {
        AppTheme.StyleGrid(_routeGrid);
        AddCol(_routeGrid, "id", "#", 44);
        AddCol(_routeGrid, "name", "経路", 260);
        AddCol(_routeGrid, "mech", "仕組み", 420);
        AddCol(_routeGrid, "mode", "実行形態", 120);
        AddCol(_routeGrid, "rating", "評価", 50);
        _routeGrid.CellFormatting += (_, e) =>
        {
            if (e.ColumnIndex == 4 && e.Value is string r) { e.CellStyle!.ForeColor = AppTheme.RatingColor(r); e.CellStyle.Font = new Font(_routeGrid.Font, FontStyle.Bold); }
        };
        _routeGrid.SelectionChanged += (_, _) => ShowRouteDetail();
        var sc = Split(Orientation.Horizontal, 330);
        var top = new Panel { Dock = DockStyle.Fill, BackColor = AppTheme.Card };
        top.Controls.Add(_routeGrid);
        top.Controls.Add(Toolbar(L("◎ 公式手順あり  ○ 成立するが条件付き/組合せの公式明記なし  △ 非推奨(UI依存・規約・有償)  × 成立しない。行を選ぶと根拠と出典URLを下に表示(URLはクリックで開く)")));
        _routeGrid.BringToFront();
        sc.Panel1.Controls.Add(top);
        sc.Panel2.Controls.Add(_routeDetail);
        _routeDetail.LinkClicked += (_, e) => OpenPath(e.LinkText ?? string.Empty);
        _pRoutes.Controls.Add(sc);
    }

    private void BuildReport()
    {
        var sc = Split(Orientation.Vertical, 300);
        var left = new Panel { Dock = DockStyle.Fill, BackColor = AppTheme.Card };
        left.Controls.Add(_reportList);
        left.Controls.Add(AppTheme.Title("章", 11f));
        _reportList.BringToFront();
        sc.Panel1.Controls.Add(left);
        var right = new Panel { Dock = DockStyle.Fill, BackColor = AppTheme.Card };
        var open = new Button { Text = "ブラウザーで開く", AutoSize = true };
        open.Click += (_, _) => OpenPath(Path.Combine(_ds.RootPath, DatasetLoader.ReportFile));
        var copy = new Button { Text = "章のテキストをコピー", AutoSize = true };
        copy.Click += (_, _) => { if (_reportText.TextLength > 0) Clipboard.SetText(_reportText.Text); };
        right.Controls.Add(_reportText); right.Controls.Add(Toolbar(open, copy)); _reportText.BringToFront();
        sc.Panel2.Controls.Add(right);
        _reportList.SelectedIndexChanged += (_, _) => { if (_reportList.SelectedItem is Section s) BlockRenderer.Render(_reportText, s, _fontSize); };
        _reportText.LinkClicked += (_, e) => OpenPath(e.LinkText ?? string.Empty);
        _pReport.Controls.Add(sc);
    }

    private void BuildScripts()
    {
        var sc = Split(Orientation.Vertical, 300);
        var left = new Panel { Dock = DockStyle.Fill, BackColor = AppTheme.Card };
        left.Controls.Add(_scriptList); left.Controls.Add(AppTheme.Title("Office Scripts(scripts/*.ts)", 11f)); _scriptList.BringToFront();
        sc.Panel1.Controls.Add(left);
        var right = new Panel { Dock = DockStyle.Fill, BackColor = AppTheme.Card };
        var open = new Button { Text = "ファイルを開く", AutoSize = true };
        open.Click += (_, _) => { if (_scriptList.SelectedItem is ScriptArtifact s) OpenPath(s.Path); };
        var copy = new Button { Text = "コードをコピー(Excel の自動化タブへ貼り付け用)", AutoSize = true };
        copy.Click += (_, _) => { if (_scriptList.SelectedItem is ScriptArtifact s) Clipboard.SetText(s.Source); };
        right.Controls.Add(_scriptSource); right.Controls.Add(_scriptInfo); right.Controls.Add(Toolbar(open, copy));
        _scriptSource.BringToFront();
        sc.Panel2.Controls.Add(right);
        _scriptList.SelectedIndexChanged += (_, _) => ShowScript();
        _pScripts.Controls.Add(sc);
    }

    private void BuildFlows()
    {
        var pFlows = new TabPage("フロー本文と検証結果") { BackColor = AppTheme.Bg, Padding = new Padding(4) };
        var pCat = new TabPage("PAD 実機アクション定義(833件)") { BackColor = AppTheme.Bg, Padding = new Padding(4) };
        var sc = Split(Orientation.Vertical, 300);
        var left = new Panel { Dock = DockStyle.Fill, BackColor = AppTheme.Card };
        left.Controls.Add(_flowList); left.Controls.Add(AppTheme.Title("PAD 貼り付け用テキスト(pad/*.txt)", 11f)); _flowList.BringToFront();
        sc.Panel1.Controls.Add(left);
        var right = new Panel { Dock = DockStyle.Fill, BackColor = AppTheme.Card };
        var open = new Button { Text = "ファイルを開く", AutoSize = true };
        open.Click += (_, _) => { if (_flowList.SelectedItem is FlowArtifact f) OpenPath(f.Path); };
        var copy = new Button { Text = "本文をコピー(PAD デザイナーへ貼り付け用)", AutoSize = true };
        copy.Click += (_, _) => { if (_flowList.SelectedItem is FlowArtifact f) Clipboard.SetText(f.Text); };
        right.Controls.Add(_flowText); right.Controls.Add(_flowInfo); right.Controls.Add(Toolbar(open, copy));
        _flowText.BringToFront();
        sc.Panel2.Controls.Add(right);
        _flowList.SelectedIndexChanged += (_, _) => ShowFlow();
        pFlows.Controls.Add(sc);

        _catModule.Items.Add("モジュール: すべて"); _catModule.SelectedIndex = 0;
        _catModule.SelectedIndexChanged += (_, _) => FillCatalog();
        _catKeyword.TextChanged += (_, _) => FillCatalog();
        AppTheme.StyleGrid(_catGrid);
        AddCol(_catGrid, "key", "貼り付け表記(Module.Action.Selector)", 320);
        AddCol(_catGrid, "args", "引数", 420);
        AddCol(_catGrid, "out", "出力", 160);
        AddCol(_catGrid, "fixed", "固定値(セレクター)", 200);
        var catPanel = new Panel { Dock = DockStyle.Fill, BackColor = AppTheme.Card };
        catPanel.Controls.Add(_catGrid);
        catPanel.Controls.Add(Toolbar(L("絞り込み:"), _catModule, L("キーワード:"), _catKeyword, _catCount));
        _catGrid.BringToFront();
        pCat.Controls.Add(catPanel);

        _flowTabs.TabPages.Add(pFlows); _flowTabs.TabPages.Add(pCat);
        _pFlows.Controls.Add(_flowTabs);
    }

    private void BuildGuide()
    {
        var sc = Split(Orientation.Vertical, 320);
        var left = new Panel { Dock = DockStyle.Fill, BackColor = AppTheme.Card };
        left.Controls.Add(_guideTree); left.Controls.Add(AppTheme.Title("章と節", 11f)); _guideTree.BringToFront();
        sc.Panel1.Controls.Add(left);
        var right = new Panel { Dock = DockStyle.Fill, BackColor = AppTheme.Card };
        var open = new Button { Text = "ブラウザーで開く", AutoSize = true };
        open.Click += (_, _) => OpenPath(Path.Combine(_ds.RootPath, DatasetLoader.GuideFile));
        var copy = new Button { Text = "章のテキストをコピー", AutoSize = true };
        copy.Click += (_, _) => { if (_guideText.TextLength > 0) Clipboard.SetText(_guideText.Text); };
        right.Controls.Add(_guideText); right.Controls.Add(Toolbar(open, copy)); _guideText.BringToFront();
        sc.Panel2.Controls.Add(right);
        _guideTree.AfterSelect += (_, e) => ShowGuideNode(e.Node);
        _guideText.LinkClicked += (_, e) => OpenPath(e.LinkText ?? string.Empty);
        _pGuide.Controls.Add(sc);
    }

    private void BuildSearch()
    {
        var run = new Button { Text = "検索", AutoSize = true };
        run.Click += (_, _) => RunSearch();
        _searchBox.KeyDown += (_, e) => { if (e.KeyCode == Keys.Enter) { RunSearch(); e.SuppressKeyPress = true; } };
        AppTheme.StyleGrid(_searchGrid);
        AddCol(_searchGrid, "kind", "種別", 110);
        AddCol(_searchGrid, "key", "キー", 80);
        AddCol(_searchGrid, "title", "見出し", 320);
        AddCol(_searchGrid, "snip", "抜粋(ダブルクリックで移動)", 600);
        _searchGrid.CellDoubleClick += (_, e) => { if (e.RowIndex >= 0 && e.RowIndex < _hits.Count) Navigate(_hits[e.RowIndex]); };
        var panel = new Panel { Dock = DockStyle.Fill, BackColor = AppTheme.Card };
        panel.Controls.Add(_searchGrid);
        panel.Controls.Add(Toolbar(L("検索語(空白区切りで AND):"), _searchBox, run, _searchCount));
        _searchGrid.BringToFront();
        _pSearch.Controls.Add(panel);
    }

    private static void AddCol(DataGridView g, string name, string header, int width)
    {
        var c = new DataGridViewTextBoxColumn { Name = name, HeaderText = header, Width = width, SortMode = DataGridViewColumnSortMode.NotSortable };
        g.Columns.Add(c);
    }

    // ---------------------------------------------------------------- 読み込みと各タブの表示
    private void LoadDataset(string root)
    {
        try
        {
            _ds = DatasetLoader.Load(root);
        }
        catch (Exception ex)
        {
            MessageBox.Show(this, ex.Message, "読み込みに失敗しました", MessageBoxButtons.OK, MessageBoxIcon.Error);
            return;
        }
        _settings.LastRoot = root; _settings.Save();
        Text = $"Office Scripts × PAD 調査結果ビューアー — {Path.GetFileName(root)}";
        _status.Text = root;
        var v = _ds.Verification;
        _counts.Text = $"例 {_ds.Examples.Count} / 経路 {_ds.Routes.Count} / スクリプト {_ds.Scripts.Count} / フロー {_ds.Flows.Count} / PAD定義 {v.CatalogEntries}";
        FillHome(); FillExamples();
        FillRoutes(); FillReportList(); FillScripts(); FillFlows(); FillCatalog(); FillGuide();
    }

    private void FillHome()
    {
        _kpiPanel.Controls.Clear();
        var v = _ds.Verification;
        foreach (var (title, value, sub) in new[]
        {
            ("効率化例", _ds.Examples.Count.ToString(), $"◎ {_ds.Examples.Count(e => e.Rating == "◎")} / ○ {_ds.Examples.Count(e => e.Rating == "○")} / △ {_ds.Examples.Count(e => e.Rating == "△")}"),
            ("連携方式", _ds.Routes.Count.ToString(), $"◎ {_ds.Routes.Count(r => r.Rating == "◎")} / × {_ds.Routes.Count(r => r.Rating == "×")}"),
            ("Office Scripts", _ds.Scripts.Count.ToString(), $"型検査 {v.TypeCheckOk}/{v.TypeCheckTotal}・モック実行 {v.MockOk}/{v.MockTotal}"),
            ("PAD フロー", _ds.Flows.Count.ToString(), $"パーサ {v.FlowOk}/{v.FlowTotal}・定義突合 {v.FlowActionsChecked} 箇所・{v.FlowStatements} 文"),
            ("PAD 実機定義", v.CatalogEntries.ToString(), "アクション/セレクター/引数/列挙"),
            ("同梱ファイル", _ds.Files.Count.ToString(), FormatSize(_ds.Files.Sum(f => f.Size)))
        })
        {
            // Dock=Fill は最初に Add しないと Top/Bottom の裏に隠れる
            var card = new Panel { Width = 200, Height = 92, BackColor = AppTheme.Card, Margin = new Padding(6), Padding = new Padding(8) };
            card.Controls.Add(new Label { Text = value, Dock = DockStyle.Fill, ForeColor = AppTheme.Accent, Font = new Font("Yu Gothic UI", 20f, FontStyle.Bold), TextAlign = ContentAlignment.MiddleLeft });
            card.Controls.Add(new Label { Text = title, Dock = DockStyle.Top, ForeColor = AppTheme.Ink, Font = new Font("Yu Gothic UI", 9f, FontStyle.Bold), Height = 18 });
            card.Controls.Add(new Label { Text = sub, Dock = DockStyle.Bottom, ForeColor = AppTheme.Sub, Font = new Font("Yu Gothic UI", 8f), AutoEllipsis = true, Height = 20 });
            _kpiPanel.Controls.Add(card);
        }

        _homeText.Clear();
        var baseFont = new Font("Yu Gothic UI", _fontSize);
        BlockRenderer.Append(_homeText, _ds.ReportTitle + "\n", new Font("Yu Gothic UI", _fontSize + 3f, FontStyle.Bold), AppTheme.Accent);
        BlockRenderer.Append(_homeText, "姉妹編: " + _ds.GuideTitle + "\n\n", new Font("Yu Gothic UI", _fontSize - 0.5f), AppTheme.Sub);
        BlockRenderer.Append(_homeText, "要旨 — 3 つの結論\n", new Font("Yu Gothic UI", _fontSize + 1.5f, FontStyle.Bold), AppTheme.Ink);
        foreach (var (t, d) in _ds.Conclusions)
        {
            BlockRenderer.Append(_homeText, t + "\n", new Font(baseFont, FontStyle.Bold), AppTheme.Accent, AppTheme.NoteBlue);
            BlockRenderer.Append(_homeText, d + "\n\n", baseFont, AppTheme.Ink);
        }
        BlockRenderer.Append(_homeText, "検証の状況\n", new Font("Yu Gothic UI", _fontSize + 1.5f, FontStyle.Bold), AppTheme.Ink);
        BlockRenderer.Append(_homeText, v.TypeCheckHeader + "\n", new Font("Yu Gothic UI", _fontSize - 0.5f), AppTheme.Sub);
        BlockRenderer.Append(_homeText,
            $"・Office Scripts: 型検査 {v.TypeCheckOk}/{v.TypeCheckTotal}、モック実行 {v.MockOk}/{v.MockTotal}\n" +
            $"・PAD フロー: PAD 本体パーサ {v.FlowOk}/{v.FlowTotal}(全 {v.FlowStatements} 文)、実機定義との突合 {v.FlowActionsChecked} 箇所\n" +
            "・未実施: テナント上での実行(Excel「自動化」タブ / Power Automate / PAD デザイナー)。構築手順書 第8章の受入テストで確認する\n\n", baseFont, AppTheme.Ink);
        BlockRenderer.Append(_homeText, "使い方\n", new Font("Yu Gothic UI", _fontSize + 1.5f, FontStyle.Bold), AppTheme.Ink);
        BlockRenderer.Append(_homeText, "② で業務例を絞り込み、行を選ぶと下に詳細と関連するスクリプト/フローへのボタンが出ます。⑤⑥ はコードをコピーして Excel の「自動化」タブ / PAD デザイナーへ貼り付けられます。⑧ は全資料を串刺し検索し、ダブルクリックで該当箇所へ移動します。F5 で成果物を再読み込みします。\n", baseFont, AppTheme.Ink);
        _homeText.SelectionStart = 0; _homeText.ScrollToCaret();

        _fileGrid.Rows.Clear();
        foreach (var f in _ds.Files) _fileGrid.Rows.Add(f.RelativePath, FormatSize(f.Size));
        _warnLabel.Text = _ds.Warnings.Count == 0 ? string.Empty : "注意: " + string.Join(" / ", _ds.Warnings);
        _warnLabel.Visible = _ds.Warnings.Count > 0;
    }

    private static string FormatSize(long bytes) => bytes >= 1024 * 1024 ? $"{bytes / 1024.0 / 1024.0:0.0} MB" : bytes >= 1024 ? $"{bytes / 1024.0:0} KB" : $"{bytes} B";

    private void FillExamples()
    {
        if (_exMode.Items.Count == 1)
            foreach (var m in _ds.Examples.Select(e => e.Mode).Where(m => m.Length > 0).Distinct()) _exMode.Items.Add(m);
        string rating = _exRating.SelectedIndex <= 0 ? string.Empty : (string)_exRating.SelectedItem!;
        string mode = _exMode.SelectedIndex <= 0 ? string.Empty : (string)_exMode.SelectedItem!;
        string kw = _exKeyword.Text.Trim();
        _exView = _ds.Examples.Where(e =>
            (rating.Length == 0 || e.Rating == rating) &&
            (mode.Length == 0 || e.Mode == mode) &&
            (!_exHasArtifacts.Checked || e.HasArtifacts) &&
            (kw.Length == 0 || string.Join(" ", e.Task, e.CurrentWork, e.ScriptRole, e.PadRole, e.Route, e.Artifacts).Contains(kw, StringComparison.OrdinalIgnoreCase)))
            .ToList();
        _exGrid.SuspendLayout();
        _exGrid.Rows.Clear();
        foreach (var e in _exView) _exGrid.Rows.Add(e.No, e.Task, e.Route, e.ScriptRole, e.PadRole, e.Mode, e.Rating, e.Artifacts);
        _exGrid.ResumeLayout();
        _pExamples.Text = $"② 効率化例({_exView.Count}/{_ds.Examples.Count}件)";
        ShowExampleDetail();
    }

    private void ShowExampleDetail()
    {
        _exDetail.Clear();
        _exLinks.Controls.Clear();
        if (_exGrid.CurrentRow == null || _exGrid.CurrentRow.Index >= _exView.Count) return;
        var e = _exView[_exGrid.CurrentRow.Index];
        var baseFont = new Font("Yu Gothic UI", _fontSize);
        var bold = new Font(baseFont, FontStyle.Bold);
        BlockRenderer.Append(_exDetail, $"#{e.No} {e.Task}   評価 {e.Rating}\n", new Font("Yu Gothic UI", _fontSize + 3f, FontStyle.Bold), AppTheme.RatingColor(e.Rating));
        foreach (var (k, val) in new[] { ("現状で想定される手作業", e.CurrentWork), ("経路", e.Route), ("Office Scripts の役割", e.ScriptRole), ("PAD の役割", e.PadRole), ("実行形態", e.Mode), ("成果物", e.Artifacts) })
        {
            BlockRenderer.Append(_exDetail, k + ": ", bold, AppTheme.Accent);
            BlockRenderer.Append(_exDetail, val + "\n", baseFont, AppTheme.Ink);
        }
        var card = _ds.CardFor(e.No);
        if (card != null)
        {
            BlockRenderer.Append(_exDetail, "\n■ 詳細カード " + card.Title + "   [" + card.Level + "]\n", new Font("Yu Gothic UI", _fontSize + 1f, FontStyle.Bold), Color.White, AppTheme.Accent);
            foreach (var (term, text) in card.Items)
            {
                BlockRenderer.Append(_exDetail, term + ": ", bold, AppTheme.Accent);
                BlockRenderer.Append(_exDetail, text + "\n", baseFont, AppTheme.Ink);
            }
        }
        else
        {
            BlockRenderer.Append(_exDetail, "\nこの例には詳細カード(第6章)がありません。成果物は派生元(成果物欄)を参照してください。\n", baseFont, AppTheme.Sub);
        }
        _exDetail.SelectionStart = 0; _exDetail.ScrollToCaret();

        _exLinks.Controls.Add(new Label { Text = "関連:", AutoSize = true, Padding = new Padding(4, 6, 0, 0), ForeColor = AppTheme.Sub });
        foreach (var id in e.ScriptIds)
        {
            var s = _ds.Scripts.FirstOrDefault(x => x.Id == id);
            if (s == null) continue;
            var b = new Button { Text = "スクリプト " + s.FileName, AutoSize = true, Margin = new Padding(3) };
            b.Click += (_, _) => { _tabs.SelectedTab = _pScripts; _scriptList.SelectedItem = s; };
            _exLinks.Controls.Add(b);
        }
        foreach (var id in e.FlowIds)
        {
            var f = _ds.Flows.FirstOrDefault(x => x.Id == id);
            if (f == null) continue;
            var b = new Button { Text = "フロー " + f.FileName, AutoSize = true, Margin = new Padding(3) };
            b.Click += (_, _) => { _tabs.SelectedTab = _pFlows; _flowTabs.SelectedIndex = 0; _flowList.SelectedItem = f; };
            _exLinks.Controls.Add(b);
        }
        if (_exLinks.Controls.Count == 1) _exLinks.Controls.Add(new Label { Text = "(同梱の成果物なし)", AutoSize = true, Padding = new Padding(4, 6, 0, 0), ForeColor = AppTheme.Sub });
    }

    private void FillRoutes()
    {
        _routeGrid.Rows.Clear();
        foreach (var r in _ds.Routes) _routeGrid.Rows.Add(r.Id, r.Name, r.Mechanism, r.Mode, r.Rating);
        ShowRouteDetail();
    }

    private void ShowRouteDetail()
    {
        _routeDetail.Clear();
        if (_routeGrid.CurrentRow == null || _routeGrid.CurrentRow.Index >= _ds.Routes.Count) return;
        var r = _ds.Routes[_routeGrid.CurrentRow.Index];
        var baseFont = new Font("Yu Gothic UI", _fontSize);
        var bold = new Font(baseFont, FontStyle.Bold);
        BlockRenderer.Append(_routeDetail, $"{r.Id} {r.Name}   評価 {r.Rating}\n", new Font("Yu Gothic UI", _fontSize + 3f, FontStyle.Bold), AppTheme.RatingColor(r.Rating));
        BlockRenderer.Append(_routeDetail, "仕組み: ", bold, AppTheme.Accent); BlockRenderer.Append(_routeDetail, r.Mechanism + "\n", baseFont, AppTheme.Ink);
        BlockRenderer.Append(_routeDetail, "実行形態: ", bold, AppTheme.Accent); BlockRenderer.Append(_routeDetail, r.Mode + "\n", baseFont, AppTheme.Ink);
        BlockRenderer.Append(_routeDetail, "根拠: ", bold, AppTheme.Accent); BlockRenderer.Append(_routeDetail, r.Evidence + "\n", baseFont, AppTheme.Ink);
        if (r.Links.Count > 0)
        {
            BlockRenderer.Append(_routeDetail, "出典 URL:\n", bold, AppTheme.Accent);
            foreach (var l in r.Links) BlockRenderer.Append(_routeDetail, "  " + l + "\n", baseFont, AppTheme.Ink);
        }
        _routeDetail.SelectionStart = 0; _routeDetail.ScrollToCaret();
    }

    private void FillReportList()
    {
        _reportList.Items.Clear();
        _reportList.DisplayMember = nameof(Section.DisplayTitle);
        foreach (var s in _ds.ReportSections.Where(s => s.Id != "toc")) _reportList.Items.Add(s);
        if (_reportList.Items.Count > 0) _reportList.SelectedIndex = 0;
    }

    private void FillScripts()
    {
        _scriptList.Items.Clear();
        _scriptList.DisplayMember = nameof(ScriptArtifact.FileName);
        foreach (var s in _ds.Scripts) _scriptList.Items.Add(s);
        if (_scriptList.Items.Count > 0) _scriptList.SelectedIndex = 0;
    }

    private void ShowScript()
    {
        _scriptInfo.Clear();
        _scriptSource.Text = string.Empty;
        if (_scriptList.SelectedItem is not ScriptArtifact s) return;
        var baseFont = new Font("Yu Gothic UI", _fontSize);
        var bold = new Font(baseFont, FontStyle.Bold);
        BlockRenderer.Append(_scriptInfo, s.Title + "\n", new Font("Yu Gothic UI", _fontSize + 2f, FontStyle.Bold), AppTheme.Accent);
        BlockRenderer.Append(_scriptInfo, "main(" + s.ParameterText + ")   " + s.LineCount + " 行\n", new Font("Consolas", _fontSize), AppTheme.Sub);
        BlockRenderer.Append(_scriptInfo, "型検査: ", bold, AppTheme.Ink);
        BlockRenderer.Append(_scriptInfo, s.TypeCheckOk == true ? "合格(公式 excelscript.d.ts・--strict)" : s.TypeCheckOk == false ? "不合格" : "記録なし", baseFont, s.TypeCheckOk == true ? AppTheme.Ok : AppTheme.Danger);
        BlockRenderer.Append(_scriptInfo, "   モック実行: ", bold, AppTheme.Ink);
        if (s.Mock != null)
        {
            BlockRenderer.Append(_scriptInfo, (s.Mock.Ok ? "合格 " : "不合格 ") + s.Mock.Name + "\n", baseFont, s.Mock.Ok ? AppTheme.Ok : AppTheme.Danger);
            BlockRenderer.Append(_scriptInfo, "  結果: " + s.Mock.Info + "\n", new Font("Consolas", _fontSize - 0.5f), AppTheme.Sub);
        }
        else BlockRenderer.Append(_scriptInfo, "記録なし\n", baseFont, AppTheme.Sub);
        BlockRenderer.Append(_scriptInfo, s.Summary.Split('\n').Skip(1).Aggregate(string.Empty, (a, b) => a + b + "\n"), baseFont, AppTheme.Ink);
        _scriptInfo.SelectionStart = 0; _scriptInfo.ScrollToCaret();
        _scriptSource.Text = s.Source.Replace("\r\n", "\n").Replace("\n", "\r\n");
        _scriptSource.SelectionStart = 0; _scriptSource.ScrollToCaret();
    }

    private void FillFlows()
    {
        _flowList.Items.Clear();
        _flowList.DisplayMember = nameof(FlowArtifact.FileName);
        foreach (var f in _ds.Flows) _flowList.Items.Add(f);
        if (_flowList.Items.Count > 0) _flowList.SelectedIndex = 0;
        if (_catModule.Items.Count == 1)
            foreach (var m in _ds.Catalog.Select(c => c.Module).Distinct().OrderBy(m => m, StringComparer.Ordinal)) _catModule.Items.Add(m);
    }

    private void ShowFlow()
    {
        _flowInfo.Clear();
        _flowText.Text = string.Empty;
        if (_flowList.SelectedItem is not FlowArtifact f) return;
        var baseFont = new Font("Yu Gothic UI", _fontSize);
        var bold = new Font(baseFont, FontStyle.Bold);
        BlockRenderer.Append(_flowInfo, f.Title + "\n", new Font("Yu Gothic UI", _fontSize + 2f, FontStyle.Bold), AppTheme.Accent);
        var v = f.Validation;
        BlockRenderer.Append(_flowInfo, "PAD 本体パーサ: ", bold, AppTheme.Ink);
        if (v != null)
        {
            BlockRenderer.Append(_flowInfo, (v.Ok ? "合格" : "不合格") + $"({v.Statements} 文)   実機定義との突合: {v.ActionsChecked} 箇所\n", baseFont, v.Ok ? AppTheme.Ok : AppTheme.Danger);
            foreach (var e in v.Errors) BlockRenderer.Append(_flowInfo, "  誤り: " + e + "\n", baseFont, AppTheme.Danger);
            foreach (var w in v.Warnings) BlockRenderer.Append(_flowInfo, "  注意: " + w + "\n", baseFont, AppTheme.Warn);
        }
        else BlockRenderer.Append(_flowInfo, "記録なし\n", baseFont, AppTheme.Sub);
        BlockRenderer.Append(_flowInfo, "使用アクション(" + f.Actions.Count + " 種): ", bold, AppTheme.Ink);
        BlockRenderer.Append(_flowInfo, string.Join(", ", f.Actions) + "\n", new Font("Consolas", _fontSize - 0.5f), AppTheme.Sub);
        BlockRenderer.Append(_flowInfo, f.Summary.Split('\n').Skip(1).Aggregate(string.Empty, (a, b) => a + b + "\n"), baseFont, AppTheme.Ink);
        _flowInfo.SelectionStart = 0; _flowInfo.ScrollToCaret();
        _flowText.Text = f.Text.Replace("\r\n", "\n").Replace("\n", "\r\n");
        _flowText.SelectionStart = 0; _flowText.ScrollToCaret();
    }

    private void FillCatalog()
    {
        string mod = _catModule.SelectedIndex <= 0 ? string.Empty : (string)_catModule.SelectedItem!;
        string kw = _catKeyword.Text.Trim();
        var rows = _ds.Catalog.Where(c => (mod.Length == 0 || c.Module == mod) &&
                                          (kw.Length == 0 || (c.Key + " " + c.Args + " " + c.Outputs + " " + c.Fixed).Contains(kw, StringComparison.OrdinalIgnoreCase))).ToList();
        _catGrid.SuspendLayout();
        _catGrid.Rows.Clear();
        foreach (var c in rows) _catGrid.Rows.Add(c.Key, c.Args, c.Outputs, c.Fixed);
        _catGrid.ResumeLayout();
        _catCount.Text = $"{rows.Count} / {_ds.Catalog.Count} 件";
    }

    private void FillGuide()
    {
        _guideTree.Nodes.Clear();
        foreach (var s in _ds.GuideSections.Where(s => s.Id != "toc"))
        {
            var node = new TreeNode(s.DisplayTitle) { Tag = s };
            foreach (var h in s.Blocks.OfType<HeadingBlock>().Where(h => h.Level == 3))
                node.Nodes.Add(new TreeNode(h.Text) { Tag = h });
            _guideTree.Nodes.Add(node);
        }
        if (_guideTree.Nodes.Count > 0) _guideTree.SelectedNode = _guideTree.Nodes[0];
    }

    private void ShowGuideNode(TreeNode? node)
    {
        if (node == null) return;
        var secNode = node.Tag is Section ? node : node.Parent;
        if (secNode?.Tag is not Section s) return;
        if (_guideText.Tag != s) { BlockRenderer.Render(_guideText, s, _fontSize); _guideText.Tag = s; }
        if (node.Tag is HeadingBlock h)
        {
            int i = _guideText.Find(h.Text, RichTextBoxFinds.None);
            if (i >= 0) { _guideText.Select(i, 0); _guideText.ScrollToCaret(); }
        }
        else { _guideText.SelectionStart = 0; _guideText.ScrollToCaret(); }
    }

    private void RunSearch()
    {
        _hits = SearchIndex.Search(_ds, _searchBox.Text).ToList();
        _searchGrid.SuspendLayout();
        _searchGrid.Rows.Clear();
        foreach (var h in _hits) _searchGrid.Rows.Add(h.Kind, h.Key, h.Title, h.Snippet);
        _searchGrid.ResumeLayout();
        _searchCount.Text = _searchBox.Text.Trim().Length == 0 ? "検索語を入力してください" : $"{_hits.Count} 件";
    }

    private void Navigate(SearchHit hit)
    {
        switch (hit.Target)
        {
            case ExampleRow e:
                _tabs.SelectedTab = _pExamples;
                _exRating.SelectedIndex = 0; _exMode.SelectedIndex = 0; _exHasArtifacts.Checked = false; _exKeyword.Text = string.Empty;
                SelectGridRow(_exGrid, _exView.IndexOf(e));
                break;
            case ExampleCard c:
                _tabs.SelectedTab = _pExamples;
                _exRating.SelectedIndex = 0; _exMode.SelectedIndex = 0; _exHasArtifacts.Checked = false; _exKeyword.Text = string.Empty;
                SelectGridRow(_exGrid, _exView.FindIndex(x => x.No == c.No));
                break;
            case RouteRow r:
                _tabs.SelectedTab = _pRoutes;
                SelectGridRow(_routeGrid, _ds.Routes.ToList().IndexOf(r));
                break;
            case ScriptArtifact s:
                _tabs.SelectedTab = _pScripts; _scriptList.SelectedItem = s; break;
            case FlowArtifact f:
                _tabs.SelectedTab = _pFlows; _flowTabs.SelectedIndex = 0; _flowList.SelectedItem = f; break;
            case CatalogEntry c:
                _tabs.SelectedTab = _pFlows; _flowTabs.SelectedIndex = 1; _catModule.SelectedIndex = 0; _catKeyword.Text = c.Key; break;
            case Section sec when _ds.ReportSections.Contains(sec):
                _tabs.SelectedTab = _pReport; _reportList.SelectedItem = sec; break;
            case Section sec:
                _tabs.SelectedTab = _pGuide;
                foreach (TreeNode n in _guideTree.Nodes) if (n.Tag == sec) { _guideTree.SelectedNode = n; break; }
                break;
        }
    }

    private static void SelectGridRow(DataGridView g, int index)
    {
        if (index < 0 || index >= g.Rows.Count) return;
        g.ClearSelection();
        g.Rows[index].Selected = true;
        g.CurrentCell = g.Rows[index].Cells[0];
        g.FirstDisplayedScrollingRowIndex = Math.Max(0, index - 2);
    }

    private void ApplyFontSize()
    {
        var f = new Font("Yu Gothic UI", _fontSize);
        foreach (var g in new[] { _exGrid, _routeGrid, _catGrid, _searchGrid, _fileGrid }) { g.Font = f; g.DefaultCellStyle.Font = f; g.AutoResizeRows(); }
        foreach (var lb in new[] { _reportList, _scriptList, _flowList }) lb.Font = f;
        _guideTree.Font = f;
        _scriptSource.Font = new Font("Consolas", _fontSize);
        _flowText.Font = new Font("Consolas", _fontSize);
        FillHome(); ShowExampleDetail(); ShowRouteDetail(); ShowScript(); ShowFlow();
        if (_reportList.SelectedItem is Section rs) BlockRenderer.Render(_reportText, rs, _fontSize);
        _guideText.Tag = null; ShowGuideNode(_guideTree.SelectedNode);
    }

    // ---------------------------------------------------------------- 画面確認用の自動撮影
    private async Task TakeShotsAsync()
    {
        try
        {
            Directory.CreateDirectory(ShotsDirectory!);
            await Task.Delay(600);
            int n = 0;
            async Task Shot(string name)
            {
                await Task.Delay(350);
                Application.DoEvents();
                using var bmp = new Bitmap(Width, Height);
                DrawToBitmap(bmp, new Rectangle(0, 0, Width, Height));
                bmp.Save(Path.Combine(ShotsDirectory!, $"{++n:00}_{name}.png"), System.Drawing.Imaging.ImageFormat.Png);
            }
            _tabs.SelectedTab = _pHome; await Shot("ホーム");
            _tabs.SelectedTab = _pExamples; SelectGridRow(_exGrid, 0); await Shot("効率化例_例1");
            _exRating.SelectedIndex = 3; await Shot("効率化例_△のみ"); _exRating.SelectedIndex = 0;
            _tabs.SelectedTab = _pRoutes; SelectGridRow(_routeGrid, 3); await Shot("連携方式_B1");
            _tabs.SelectedTab = _pReport; _reportList.SelectedIndex = Math.Min(2, _reportList.Items.Count - 1); await Shot("効率化例集_第3章");
            _tabs.SelectedTab = _pScripts; _scriptList.SelectedIndex = Math.Min(4, _scriptList.Items.Count - 1); await Shot("OfficeScripts_05");
            _tabs.SelectedTab = _pFlows; _flowTabs.SelectedIndex = 0; _flowList.SelectedIndex = 0; await Shot("PADフロー_PAD01");
            _flowTabs.SelectedIndex = 1; _catKeyword.Text = "LaunchExcel"; await Shot("PAD定義_LaunchExcel"); _catKeyword.Text = string.Empty;
            _tabs.SelectedTab = _pGuide;
            if (_guideTree.Nodes.Count > 5) { _guideTree.Nodes[5].Expand(); _guideTree.SelectedNode = _guideTree.Nodes[5]; }
            await Shot("構築手順書_第5章");
            _tabs.SelectedTab = _pSearch; _searchBox.Text = "全銀 120"; RunSearch(); await Shot("横断検索_全銀120");
            ExitCode = 0;
        }
        catch (Exception ex)
        {
            File.WriteAllText(Path.Combine(ShotsDirectory ?? ".", "error.txt"), ex.ToString());
            ExitCode = 1;
        }
        Close();
    }
}
