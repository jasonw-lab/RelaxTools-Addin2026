using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;

namespace RelaxToolsNext.Features.FileList;

/// <summary>
/// F1-06 ファイル一覧のテスト可能なロジック。
/// ファイル走査と拡張子フィルタリングを担う (System.IO 経由でファイルシステム依存だが COM 非依存)。
/// </summary>
public static class FileListCore
{
    /// <summary>
    /// 指定フォルダ配下のファイル情報を列挙する。
    /// </summary>
    /// <param name="folder">対象フォルダ。</param>
    /// <param name="recursive">サブフォルダ再帰</param>
    /// <param name="extensions">拡張子フィルタ (例: ".xlsx", ".docx")。空配列なら全ファイル。</param>
    public static IReadOnlyList<FileEntry> Enumerate(string folder, bool recursive, IReadOnlyList<string> extensions)
    {
        if (string.IsNullOrWhiteSpace(folder)) throw new ArgumentException("フォルダパスが空です。", nameof(folder));
        if (!Directory.Exists(folder)) throw new DirectoryNotFoundException($"フォルダが見つかりません: {folder}");
        ArgumentNullException.ThrowIfNull(extensions);

        var option = recursive ? SearchOption.AllDirectories : SearchOption.TopDirectoryOnly;
        var allFiles = Directory.EnumerateFiles(folder, "*", option);
        var filtered = extensions.Count == 0
            ? allFiles
            : allFiles.Where(p => MatchesExtension(p, extensions));

        return filtered
            .Select(p => new FileInfo(p))
            .Select(fi => new FileEntry(fi.Name, fi.FullName, fi.LastWriteTime, fi.Length))
            .ToList();
    }

    /// <summary>
    /// 拡張子フィルタ文字列を `.xxx` 形式の正規化リストに変換する。
    /// 入力: <c>"xlsx,docx,*.pdf"</c> など → <c>[".xlsx", ".docx", ".pdf"]</c>。
    /// </summary>
    public static IReadOnlyList<string> NormalizeExtensions(string? input)
    {
        if (string.IsNullOrWhiteSpace(input)) return Array.Empty<string>();
        return input
            .Split(new[] { ',', ';', ' ' }, StringSplitOptions.RemoveEmptyEntries)
            .Select(s => s.TrimStart('*').Trim())
            .Where(s => s.Length > 0)
            .Select(s => s.StartsWith('.') ? s : "." + s)
            .Select(s => s.ToLowerInvariant())
            .Distinct()
            .ToList();
    }

    private static bool MatchesExtension(string path, IReadOnlyList<string> extensions)
    {
        var ext = Path.GetExtension(path).ToLowerInvariant();
        foreach (var e in extensions)
            if (ext == e) return true;
        return false;
    }
}

/// <summary>1 ファイル分の情報 POCO。</summary>
public sealed record FileEntry(string Name, string FullPath, DateTime LastWriteTime, long Size);
