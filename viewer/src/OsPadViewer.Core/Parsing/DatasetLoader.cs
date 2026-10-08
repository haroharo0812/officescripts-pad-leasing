using System.Text.RegularExpressions;
using OsPadViewer.Core.Html;
using OsPadViewer.Core.Model;

namespace OsPadViewer.Core.Parsing;

/// <summary>officescripts-pad-leasing フォルダーを丸ごと読んで Dataset にする。データベースは使わない。</summary>
public static class DatasetLoader
{
    public const string ReportFile = "index.html";
    public const string GuideFile = "build-guide.html";

    /// <summary>このフォルダーが読める形か（index.html と build-guide.html があるか）。</summary>
    public static bool LooksLikeDataset(string root) =>
        Directory.Exists(root) && File.Exists(Path.Combine(root, ReportFile)) && File.Exists(Path.Combine(root, GuideFile));

    /// <summary>実行ファイルの場所から上へ辿って成果物フォルダーを探す。</summary>
    public static string? FindDefaultRoot(string startDir)
    {
        var dir = new DirectoryInfo(startDir);
        for (int i = 0; i < 8 && dir != null; i++)
        {
            if (LooksLikeDataset(dir.FullName)) return dir.FullName;
            var candidate = Path.Combine(dir.FullName, "officescripts-pad-leasing");
            if (LooksLikeDataset(candidate)) return candidate;
            dir = dir.Parent;
        }
        return null;
    }

    public static Dataset Load(string root)
    {
        var warnings = new List<string>();
        var reportHtml = ReadOrEmpty(Path.Combine(root, ReportFile), warnings);
        var guideHtml = ReadOrEmpty(Path.Combine(root, GuideFile), warnings);
        var reportSections = BlockParser.ParseSections(reportHtml);
        var guideSections = BlockParser.ParseSections(guideHtml);

        var scripts = ArtifactLoader.LoadScripts(root);
        var flows = ArtifactLoader.LoadFlows(root);
        var (tscHeader, tsc) = ArtifactLoader.LoadTypeCheck(root);
        var mocks = ArtifactLoader.LoadMockResults(root);
        var validations = ArtifactLoader.LoadFlowValidation(root);
        var catalog = ArtifactLoader.LoadCatalog(root);

        foreach (var s in scripts)
        {
            if (tsc.TryGetValue(s.FileName, out var ok)) s.TypeCheckOk = ok;
            s.Mock = mocks.FirstOrDefault(m => m.Name.StartsWith(s.Id + " ", StringComparison.Ordinal));
        }
        foreach (var f in flows)
            f.Validation = validations.FirstOrDefault(v => v.File.Equals(f.FileName, StringComparison.OrdinalIgnoreCase));

        if (reportSections.Count == 0) warnings.Add("index.html から章を読み取れませんでした。");
        if (guideSections.Count == 0) warnings.Add("build-guide.html から章を読み取れませんでした。");
        if (scripts.Count == 0) warnings.Add("scripts/ に .ts がありません。");
        if (flows.Count == 0) warnings.Add("pad/ に .txt がありません。");

        return new Dataset
        {
            RootPath = root,
            ReportTitle = TitleOf(reportHtml),
            GuideTitle = TitleOf(guideHtml),
            ReportSections = reportSections,
            GuideSections = guideSections,
            Examples = ReportParser.ParseExamples(reportSections),
            Routes = ReportParser.ParseRoutes(reportSections),
            Cards = ReportParser.ParseCards(reportSections),
            Conclusions = ReportParser.ParseConclusions(reportSections),
            Scripts = scripts,
            Flows = flows,
            Catalog = catalog,
            Verification = new VerificationSummary
            {
                TypeCheckHeader = tscHeader,
                TypeCheckOk = tsc.Count(kv => kv.Value),
                TypeCheckTotal = tsc.Count,
                MockOk = mocks.Count(m => m.Ok),
                MockTotal = mocks.Count,
                FlowOk = validations.Count(v => v.Ok),
                FlowTotal = validations.Count,
                FlowActionsChecked = validations.Sum(v => v.ActionsChecked),
                FlowStatements = validations.Sum(v => v.Statements),
                CatalogEntries = catalog.Count
            },
            Files = ArtifactLoader.ListFiles(root),
            Warnings = warnings
        };
    }

    private static string ReadOrEmpty(string path, List<string> warnings)
    {
        if (File.Exists(path)) return File.ReadAllText(path);
        warnings.Add("ファイルがありません: " + path);
        return string.Empty;
    }

    private static string TitleOf(string html)
    {
        var m = Regex.Match(html, @"<title>(.*?)</title>", RegexOptions.Singleline | RegexOptions.IgnoreCase);
        return m.Success ? HtmlText.Inline(m.Groups[1].Value) : string.Empty;
    }
}
