using System.Text.Json;

namespace OsPadViewer.App;

/// <summary>最後に開いたフォルダーと文字サイズ。%LOCALAPPDATA%\OsPadViewer\settings.json に保存する。</summary>
public sealed class AppSettings
{
    public string? LastRoot { get; set; }
    public float FontSize { get; set; } = 9.5f;
    public int WindowWidth { get; set; } = 1360;
    public int WindowHeight { get; set; } = 860;

    public static string FilePath => Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "OsPadViewer", "settings.json");

    public static AppSettings Load()
    {
        try
        {
            if (File.Exists(FilePath))
                return JsonSerializer.Deserialize<AppSettings>(File.ReadAllText(FilePath)) ?? new AppSettings();
        }
        catch { /* 壊れていれば既定値 */ }
        return new AppSettings();
    }

    public void Save()
    {
        try
        {
            Directory.CreateDirectory(Path.GetDirectoryName(FilePath)!);
            File.WriteAllText(FilePath, JsonSerializer.Serialize(this, new JsonSerializerOptions { WriteIndented = true }));
        }
        catch { /* 保存できなくても動作に支障なし */ }
    }
}
