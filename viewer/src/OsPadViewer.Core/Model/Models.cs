namespace OsPadViewer.Core.Model;

/// <summary>効率化例（index.html 第5章の表の 1 行）。</summary>
public sealed class ExampleRow
{
    public int No { get; init; }
    public string Task { get; init; } = string.Empty;
    public string CurrentWork { get; init; } = string.Empty;
    public string Route { get; init; } = string.Empty;
    public string ScriptRole { get; init; } = string.Empty;
    public string PadRole { get; init; } = string.Empty;
    public string Mode { get; init; } = string.Empty;
    public string Rating { get; init; } = string.Empty;
    public string Artifacts { get; init; } = string.Empty;

    /// <summary>成果物欄から拾ったスクリプト番号（"01" 等）。</summary>
    public IReadOnlyList<string> ScriptIds { get; init; } = Array.Empty<string>();
    /// <summary>成果物欄から拾ったフロー ID（"PAD01" 等）。</summary>
    public IReadOnlyList<string> FlowIds { get; init; } = Array.Empty<string>();
    public bool HasArtifacts => ScriptIds.Count > 0 || FlowIds.Count > 0;
}

/// <summary>連携方式（index.html 第3章の表の 1 行）。</summary>
public sealed class RouteRow
{
    public string Id { get; init; } = string.Empty;
    public string Name { get; init; } = string.Empty;
    public string Mechanism { get; init; } = string.Empty;
    public string Mode { get; init; } = string.Empty;
    public string Rating { get; init; } = string.Empty;
    public string Evidence { get; init; } = string.Empty;
    public IReadOnlyList<string> Links { get; init; } = Array.Empty<string>();
}

/// <summary>検証済み例の詳細カード（index.html 第6章）。</summary>
public sealed class ExampleCard
{
    public int No { get; init; }
    public string Title { get; init; } = string.Empty;
    public string Level { get; init; } = string.Empty;
    public IReadOnlyList<(string Term, string Text)> Items { get; init; } = Array.Empty<(string, string)>();
    public string PlainText => Title + "\n" + string.Join("\n", Items.Select(i => i.Term + ": " + i.Text));
}

/// <summary>Office Script（scripts/*.ts）。</summary>
public sealed class ScriptArtifact
{
    public string Id { get; init; } = string.Empty;          // "01"
    public string FileName { get; init; } = string.Empty;
    public string Path { get; init; } = string.Empty;
    public string Title { get; init; } = string.Empty;       // 先頭コメントの 1 行目
    public string Summary { get; init; } = string.Empty;     // 先頭コメント全体
    public string Source { get; init; } = string.Empty;
    public int LineCount { get; init; }
    public bool? TypeCheckOk { get; set; }
    public MockTest? Mock { get; set; }
    public string ParameterText { get; init; } = string.Empty; // main(...) の引数
}

public sealed class MockTest
{
    public string Name { get; init; } = string.Empty;
    public bool Ok { get; init; }
    public string Info { get; init; } = string.Empty;
}

/// <summary>PAD 貼り付け用テキスト（pad/*.robin.txt）。</summary>
public sealed class FlowArtifact
{
    public string Id { get; init; } = string.Empty;          // "PAD01"
    public string FileName { get; init; } = string.Empty;
    public string Path { get; init; } = string.Empty;
    public string Title { get; init; } = string.Empty;
    public string Summary { get; init; } = string.Empty;
    public string Text { get; init; } = string.Empty;
    public int ActionLines { get; init; }
    public FlowValidation? Validation { get; set; }
    /// <summary>本文中で使っているアクション（Module.Action[.Selector]）。</summary>
    public IReadOnlyList<string> Actions { get; init; } = Array.Empty<string>();
}

public sealed class FlowValidation
{
    public string File { get; init; } = string.Empty;
    public string Syntax { get; init; } = string.Empty;
    public int ActionsChecked { get; init; }
    public bool Ok { get; init; }
    public IReadOnlyList<string> Errors { get; init; } = Array.Empty<string>();
    public IReadOnlyList<string> Warnings { get; init; } = Array.Empty<string>();
    public int Statements
    {
        get
        {
            var m = System.Text.RegularExpressions.Regex.Match(Syntax, @"statements=(\d+)");
            return m.Success ? int.Parse(m.Groups[1].Value) : 0;
        }
    }
}

/// <summary>PAD 実機から抽出したアクション定義（verification/robin_catalog.txt の 1 行）。</summary>
public sealed class CatalogEntry
{
    public string Module { get; init; } = string.Empty;
    public string Action { get; init; } = string.Empty;
    public string Selector { get; init; } = string.Empty;
    public string Args { get; init; } = string.Empty;
    public string Outputs { get; init; } = string.Empty;
    public string Fixed { get; init; } = string.Empty;
    public string Key => Selector.Length > 0 ? $"{Module}.{Action}.{Selector}" : $"{Module}.{Action}";
}

/// <summary>検証結果のまとめ。</summary>
public sealed class VerificationSummary
{
    public string TypeCheckHeader { get; init; } = string.Empty;
    public int TypeCheckOk { get; init; }
    public int TypeCheckTotal { get; init; }
    public int MockOk { get; init; }
    public int MockTotal { get; init; }
    public int FlowOk { get; init; }
    public int FlowTotal { get; init; }
    public int FlowActionsChecked { get; init; }
    public int FlowStatements { get; init; }
    public int CatalogEntries { get; init; }
}

public sealed class Dataset
{
    public string RootPath { get; init; } = string.Empty;
    public string ReportTitle { get; init; } = string.Empty;
    public string GuideTitle { get; init; } = string.Empty;
    public IReadOnlyList<Section> ReportSections { get; init; } = Array.Empty<Section>();
    public IReadOnlyList<Section> GuideSections { get; init; } = Array.Empty<Section>();
    public IReadOnlyList<ExampleRow> Examples { get; init; } = Array.Empty<ExampleRow>();
    public IReadOnlyList<RouteRow> Routes { get; init; } = Array.Empty<RouteRow>();
    public IReadOnlyList<ExampleCard> Cards { get; init; } = Array.Empty<ExampleCard>();
    public IReadOnlyList<(string Title, string Text)> Conclusions { get; init; } = Array.Empty<(string, string)>();
    public IReadOnlyList<ScriptArtifact> Scripts { get; init; } = Array.Empty<ScriptArtifact>();
    public IReadOnlyList<FlowArtifact> Flows { get; init; } = Array.Empty<FlowArtifact>();
    public IReadOnlyList<CatalogEntry> Catalog { get; init; } = Array.Empty<CatalogEntry>();
    public VerificationSummary Verification { get; init; } = new();
    public IReadOnlyList<(string RelativePath, long Size)> Files { get; init; } = Array.Empty<(string, long)>();
    public IReadOnlyList<string> Warnings { get; init; } = Array.Empty<string>();

    public Section? ReportSection(string id) => ReportSections.FirstOrDefault(s => s.Id == id);
    public ExampleCard? CardFor(int exampleNo) => Cards.FirstOrDefault(c => c.No == exampleNo);
}
