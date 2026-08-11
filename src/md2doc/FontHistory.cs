using System.Text;
using System.Text.Json;

namespace Md2Doc;

internal static class FontHistory
{
    private static readonly string FilePath = Path.Combine(
        Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
        "md2doc", "font_history.json");

    private const int MaxCount = 5;

    public static IReadOnlyList<string> Load()
    {
        try
        {
            if (!File.Exists(FilePath)) return [];
            var json = File.ReadAllText(FilePath, Encoding.UTF8);
            return JsonSerializer.Deserialize<List<string>>(json) ?? [];
        }
        catch
        {
            return [];
        }
    }

    /// <summary>直近で使ったフォントを履歴の先頭へ移動し、更新後の履歴を返す。</summary>
    public static IReadOnlyList<string> Update(string fontName)
    {
        var history = Load().ToList();
        history.RemoveAll(f => f == fontName);
        history.Insert(0, fontName);

        var result = history.Take(MaxCount).ToList();
        Save(result);
        return result;
    }

    private static void Save(IReadOnlyList<string> history)
    {
        try
        {
            Directory.CreateDirectory(Path.GetDirectoryName(FilePath)!);
            File.WriteAllText(FilePath, JsonSerializer.Serialize(history), Encoding.UTF8);
        }
        catch
        {
            // 履歴の保存失敗は変換結果に影響しない
        }
    }
}
