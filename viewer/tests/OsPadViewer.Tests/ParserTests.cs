using OsPadViewer.Core.Html;
using OsPadViewer.Core.Model;
using OsPadViewer.Core.Parsing;
using OsPadViewer.Core.Search;

namespace OsPadViewer.Tests;

/// <summary>HTML 断片に対する単体テスト（成果物に依存しない）。</summary>
public class HtmlLayerTests
{
    [Fact]
    public void Strip_removes_tags_and_decodes_entities()
    {
        Assert.Equal("A & B\nC", HtmlText.Strip("<p>A &amp; <b>B</b></p>C"));
        Assert.Equal("x y", HtmlText.Inline("<span>x</span>\n  <span>y</span>"));
    }

    [Fact]
    public void Links_and_badges_are_extracted()
    {
        var html = "<a href=\"https://a.example/1\">A</a> <span class=\"badge b-official\">公式</span><a href=\"https://a.example/1\">dup</a>";
        Assert.Equal(new[] { "https://a.example/1" }, HtmlText.Links(html));
        Assert.Equal(new[] { "公式" }, HtmlText.Badges(html));
    }

    [Fact]
    public void FindMatchingEnd_handles_nesting()
    {
        var html = "<div>a<div>b</div>c</div>tail";
        int end = HtmlText.FindMatchingEnd(html, "div", 5);
        Assert.Equal(html.LastIndexOf("</div>", StringComparison.Ordinal), end);
    }

    [Fact]
    public void ParseSections_reads_label_title_and_blocks()
    {
        var html = @"<section class=""ch"" id=""c1""><h2><span class=""num"">第1章</span>要旨</h2>
<p class=""lead"">先頭</p><h3>3-1. 見出し</h3><ul><li>一<br>二</li><li>三</li></ul>
<div class=""tblwrap""><table><tr><th>#</th><th>名前</th></tr><tr><td>1</td><td><a href=""https://x.example"">リンク</a></td></tr></table></div>
<div class=""note red"">危険</div><div class=""step""><b class=""n"">2</b>実行する</div>
<div class=""flow""><span class=""step os"">A</span><span class=""arr"">→</span><span class=""step pad"">B</span></div>
<div class=""excard""><div class=""hd"">例1 タイトル <span class=""lv"">A1 / 01</span></div><div class=""bd""><dl><dt>構成</dt><dd><div class=""flow""><span class=""step"">X</span><span class=""step"">Y</span></div></dd><dt>検証</dt><dd>済</dd></dl></div></div>
<pre>code</pre></section>";
        var secs = BlockParser.ParseSections(html);
        var s = Assert.Single(secs);
        Assert.Equal("c1", s.Id);
        Assert.Equal("第1章", s.Label);
        Assert.Equal("要旨", s.Title);
        Assert.Equal("lead", Assert.IsType<ParagraphBlock>(s.Blocks[0]).Kind);
        Assert.Equal(3, Assert.IsType<HeadingBlock>(s.Blocks[1]).Level);
        var list = Assert.IsType<ListBlock>(s.Blocks[2]);
        Assert.Equal(new[] { "一\n二", "三" }, list.Items);
        var table = Assert.IsType<TableBlock>(s.Blocks[3]);
        Assert.Equal(new[] { "#", "名前" }, table.Header);
        Assert.Equal("リンク", table.Rows[0][1]);
        Assert.Equal("https://x.example", table.RowLinks[0][0]);
        Assert.Equal("note red", Assert.IsType<ParagraphBlock>(s.Blocks[4]).Kind);
        Assert.StartsWith("手順 2: 実行する", Assert.IsType<ParagraphBlock>(s.Blocks[5]).Text);
        var flow = Assert.IsType<FlowBlock>(s.Blocks[6]);
        Assert.Equal(("A", "os"), flow.Steps[0]);
        Assert.Equal(("B", "pad"), flow.Steps[1]);
        var card = Assert.IsType<CardBlock>(s.Blocks[7]);
        Assert.Equal("例1 タイトル", card.Title);
        Assert.Equal("A1 / 01", card.Level);
        Assert.Equal("X → Y", card.Items[0].Text);
        Assert.Equal("code", Assert.IsType<CodeBlock>(s.Blocks[8]).Text);
    }

    [Fact]
    public void Snippet_centers_on_term()
    {
        var s = SearchIndex.Snippet(new string('a', 200) + "TERM" + new string('b', 200), "term", 10);
        Assert.Contains("TERM", s);
        Assert.StartsWith("…", s);
        Assert.EndsWith("…", s);
    }
}

/// <summary>実際の成果物フォルダーを読んで件数と内容を確かめる。</summary>
public class RealDataTests
{
    private static readonly Lazy<Dataset> Data = new(() =>
    {
        var root = DatasetLoader.FindDefaultRoot(AppContext.BaseDirectory)
                   ?? throw new InvalidOperationException("成果物フォルダーが見つかりません");
        return DatasetLoader.Load(root);
    });

    [Fact]
    public void Root_is_found_and_has_no_warnings()
    {
        Assert.True(DatasetLoader.LooksLikeDataset(Data.Value.RootPath));
        Assert.Empty(Data.Value.Warnings);
        Assert.Contains("効率化例集", Data.Value.ReportTitle);
        Assert.Contains("構築手順書", Data.Value.GuideTitle);
    }

    [Fact]
    public void Report_has_ten_chapters_plus_toc()
    {
        var ids = Data.Value.ReportSections.Select(s => s.Id).ToList();
        Assert.Equal(new[] { "toc", "c1", "c2", "c3", "c4", "c5", "c6", "c7", "c8", "c9", "c10" }, ids);
        Assert.Equal("第3章", Data.Value.ReportSection("c3")!.Label);
    }

    [Fact]
    public void Guide_has_chapters_and_appendix()
    {
        var ids = Data.Value.GuideSections.Select(s => s.Id).ToList();
        Assert.Contains("c0", ids);
        Assert.Contains("c8", ids);
        Assert.Contains("apx", ids);
        Assert.True(Data.Value.GuideSections.Count >= 11);
        var steps = Data.Value.GuideSections.First(s => s.Id == "c3").Blocks.OfType<ParagraphBlock>().Count(p => p.Kind == "step");
        Assert.True(steps >= 6, "第3章に手順が 6 つ以上ある");
    }

    [Fact]
    public void Examples_are_twenty_with_ratings_and_artifacts()
    {
        var ex = Data.Value.Examples;
        Assert.Equal(20, ex.Count);
        Assert.Equal(Enumerable.Range(1, 20), ex.Select(e => e.No));
        Assert.All(ex, e => Assert.Contains(e.Rating, new[] { "◎", "○", "△", "×" }));
        var first = ex[0];
        Assert.Equal(new[] { "01", "02" }, first.ScriptIds);
        Assert.Equal(new[] { "PAD01" }, first.FlowIds);
        Assert.Equal(17, ex.Count(e => e.HasArtifacts));
        Assert.All(new[] { 14, 15, 20 }, no => Assert.False(ex[no - 1].HasArtifacts, $"#{no} は成果物なし"));
        Assert.Equal(new[] { "PAD01" }, ex[18].FlowIds);
    }

    [Fact]
    public void Routes_cover_A1_to_E2()
    {
        var ids = Data.Value.Routes.Select(r => r.Id).ToList();
        Assert.Equal(13, ids.Count);
        Assert.Equal(new[] { "A1", "A2", "A3", "B1", "B2", "B3", "C1", "C2", "D1", "D2", "D3", "E1", "E2" }, ids);
        Assert.Equal("A1", ids[0]);
        Assert.Equal("E2", ids[^1]);
        Assert.Contains(Data.Value.Routes, r => r.Id == "D2" && r.Rating == "×");
        Assert.Contains(Data.Value.Routes.First(r => r.Id == "A1").Links, l => l.Contains("learn.microsoft.com"));
    }

    [Fact]
    public void Cards_are_twelve_and_mapped_to_rows()
    {
        var cards = Data.Value.Cards;
        Assert.Equal(12, cards.Count);
        Assert.Equal(1, cards[0].No);
        Assert.Equal(19, cards[^1].No);
        Assert.Contains(cards[0].Items, i => i.Term == "検証");
        Assert.NotNull(Data.Value.CardFor(19));
        Assert.Null(Data.Value.CardFor(12));
    }

    [Fact]
    public void Conclusions_are_three()
    {
        Assert.Equal(3, Data.Value.Conclusions.Count);
        Assert.StartsWith("①", Data.Value.Conclusions[0].Title);
    }

    [Fact]
    public void Scripts_are_thirteen_with_verification()
    {
        var s = Data.Value.Scripts;
        Assert.Equal(13, s.Count);
        Assert.Equal("01", s[0].Id);
        Assert.All(s, x => Assert.True(x.TypeCheckOk == true, x.FileName + " の型検査"));
        Assert.All(s, x => Assert.True(x.Mock?.Ok == true, x.FileName + " のモック実行"));
        Assert.Contains("workbook: ExcelScript.Workbook", s[0].ParameterText);
        Assert.StartsWith("01 ベンダー", s[0].Title);
    }

    [Fact]
    public void Flows_are_seven_with_validation_and_actions()
    {
        var f = Data.Value.Flows;
        Assert.Equal(7, f.Count);
        Assert.Equal("PAD01", f[0].Id);
        Assert.All(f, x => Assert.True(x.Validation?.Ok == true, x.FileName + " の検証"));
        Assert.Equal(73, f.Sum(x => x.Validation!.ActionsChecked));
        Assert.Contains("WebAutomation.LaunchEdge.LaunchEdge", f[0].Actions);
        Assert.Contains("Variables.ConvertJsonToCustomObject", f[0].Actions);
        Assert.StartsWith("PAD01", f[0].Title);
    }

    [Fact]
    public void Catalog_has_833_entries_and_known_actions()
    {
        var c = Data.Value.Catalog;
        Assert.Equal(833, c.Count);
        var launch = c.First(x => x.Key == "Excel.LaunchExcel.LaunchAndOpen");
        Assert.Contains("Path", launch.Args);
        Assert.Contains("LaunchExcelMode=1", launch.Fixed);
        var add = c.First(x => x.Key == "Excel.AddWorksheet");
        Assert.Equal(string.Empty, add.Selector);
    }

    [Fact]
    public void Verification_summary_matches()
    {
        var v = Data.Value.Verification;
        Assert.Equal((13, 13), (v.TypeCheckOk, v.TypeCheckTotal));
        Assert.Equal((13, 13), (v.MockOk, v.MockTotal));
        Assert.Equal((7, 7), (v.FlowOk, v.FlowTotal));
        Assert.Equal(171, v.FlowStatements);
        Assert.Contains("TypeScript", v.TypeCheckHeader);
    }

    [Fact]
    public void Files_exclude_viewer_folder()
    {
        var files = Data.Value.Files;
        Assert.Contains(files, f => f.RelativePath == "index.html");
        Assert.DoesNotContain(files, f => f.RelativePath.StartsWith("viewer/"));
    }

    [Fact]
    public void Search_is_and_and_case_insensitive()
    {
        var hits = SearchIndex.Search(Data.Value, "全銀 120");
        Assert.Contains(hits, h => h.Kind == "効率化例");
        Assert.Contains(hits, h => h.Kind == "Office Script" && h.Key == "05");
        var catalogHits = SearchIndex.Search(Data.Value, "launchexcel");
        Assert.Contains(catalogHits, h => h.Kind == "PAD定義");
        Assert.Empty(SearchIndex.Search(Data.Value, "   "));
    }
}
