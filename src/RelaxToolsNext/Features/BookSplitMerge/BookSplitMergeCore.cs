using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;

namespace RelaxToolsNext.Features.BookSplitMerge;

/// <summary>
/// F1-05 ブック分割マージのテスト可能なロジック。
/// シート名のサニタイズと衝突回避、ファイル名生成、ファイル列挙を担う。
/// </summary>
public static class BookSplitMergeCore
{
    /// <summary>
    /// シート名を Excel 制約に合わせて整える: 31 文字以内、<c>/\?*[]:</c> 不可。
    /// </summary>
    public static string SanitizeSheetName(string name)
    {
        if (string.IsNullOrWhiteSpace(name)) return "Sheet";
        foreach (var bad in new[] { '/', '\\', '?', '*', '[', ']', ':' })
            name = name.Replace(bad, '_');
        return name.Length > 31 ? name.Substring(0, 31) : name;
    }

    /// <summary>
    /// 既存シート名一覧と衝突しないよう、必要なら <c>_2</c>, <c>_3</c>… を末尾に付ける。
    /// </summary>
    public static string MakeUniqueSheetName(string baseName, IReadOnlyCollection<string> existing)
    {
        ArgumentNullException.ThrowIfNull(existing);
        var sanitized = SanitizeSheetName(baseName);
        if (!ContainsIgnoreCase(existing, sanitized)) return sanitized;
        var stem = sanitized.Length > 28 ? sanitized.Substring(0, 28) : sanitized;
        for (int i = 2; i <= 999; i++)
        {
            var candidate = $"{stem}_{i}";
            if (!ContainsIgnoreCase(existing, candidate)) return candidate;
        }
        throw new InvalidOperationException($"シート名の重複解消に失敗しました: {baseName}");
    }

    /// <summary>
    /// 既存ファイル名と衝突しない出力パスを生成する。
    /// <paramref name="folder"/> 配下に <c>{baseName}.{ext}</c> が無ければそのまま、
    /// あれば <c>{baseName}_2.{ext}</c>, <c>{baseName}_3.{ext}</c> ... の連番で逃がす。
    /// </summary>
    /// <param name="folder">出力先フォルダ。</param>
    /// <param name="baseName">サニタイズ済の基底名 (拡張子なし)。</param>
    /// <param name="extension">拡張子 (例: ".xlsx")。先頭ドット有無は問わない。</param>
    /// <param name="taken">同一実行内で既に使用済みのファイル名 (大小無視)。</param>
    public static string MakeUniqueFilePath(string folder, string baseName, string extension, ISet<string> taken)
    {
        if (string.IsNullOrWhiteSpace(folder)) throw new ArgumentException("フォルダパスが空です。", nameof(folder));
        ArgumentNullException.ThrowIfNull(extension);
        ArgumentNullException.ThrowIfNull(taken);
        if (!extension.StartsWith(".", StringComparison.Ordinal)) extension = "." + extension;

        var candidate = baseName + extension;
        if (!Exists(folder, candidate, taken))
        {
            taken.Add(candidate);
            return Path.Combine(folder, candidate);
        }

        for (int i = 2; i <= 9999; i++)
        {
            candidate = $"{baseName}_{i}{extension}";
            if (!Exists(folder, candidate, taken))
            {
                taken.Add(candidate);
                return Path.Combine(folder, candidate);
            }
        }
        throw new InvalidOperationException($"ファイル名の重複解消に失敗しました: {baseName}{extension}");
    }

    private static bool Exists(string folder, string fileName, ISet<string> taken)
    {
        if (taken.Contains(fileName)) return true;
        return File.Exists(Path.Combine(folder, fileName));
    }

    /// <summary>
    /// マージ対象として、フォルダ内の .xlsx / .xls ファイル一覧を返す (再帰なし)。
    /// </summary>
    public static IReadOnlyList<string> EnumerateMergeSources(string folder)
    {
        if (string.IsNullOrWhiteSpace(folder)) throw new ArgumentException("フォルダパスが空です。", nameof(folder));
        if (!Directory.Exists(folder)) throw new DirectoryNotFoundException($"フォルダが見つかりません: {folder}");
        return Directory.EnumerateFiles(folder, "*.xlsx", SearchOption.TopDirectoryOnly)
            .Concat(Directory.EnumerateFiles(folder, "*.xls", SearchOption.TopDirectoryOnly))
            .OrderBy(p => p, StringComparer.OrdinalIgnoreCase)
            .ToList();
    }

    private static bool ContainsIgnoreCase(IReadOnlyCollection<string> col, string s)
    {
        foreach (var x in col)
            if (string.Equals(x, s, StringComparison.OrdinalIgnoreCase)) return true;
        return false;
    }
}
