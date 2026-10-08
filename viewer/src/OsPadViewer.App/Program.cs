namespace OsPadViewer.App;

internal static class Program
{
    /// <summary>
    /// 使い方:
    ///   OsPadViewer.App.exe [フォルダー]              … 成果物フォルダーを指定して起動（省略時は自動検出）
    ///   OsPadViewer.App.exe --shots 出力先 [フォルダー] … 各タブを描画して PNG 保存し終了（画面確認用）
    /// </summary>
    [STAThread]
    static int Main(string[] args)
    {
        ApplicationConfiguration.Initialize();
        string? shotsDir = null;
        string? root = null;
        for (int i = 0; i < args.Length; i++)
        {
            if (args[i] == "--shots" && i + 1 < args.Length) { shotsDir = args[++i]; continue; }
            root = args[i];
        }
        var form = new MainForm(root);
        if (shotsDir != null)
        {
            form.ShotsDirectory = shotsDir;
        }
        Application.Run(form);
        return form.ExitCode;
    }
}
