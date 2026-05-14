using System;
using System.Collections.Generic;

namespace RelaxToolsNext.Features.NameCopy;

/// <summary>
/// F1-02 名前コピーのテスト可能なロジック。
/// Excel COM 非依存で、文字列整形と UNC 変換アルゴリズムのみを担う。
/// </summary>
public static class NameCopyCore
{
    /// <summary>
    /// シート名一覧を改行 (CRLF) 区切りで結合する。末尾は CRLF を残さない。
    /// </summary>
    public static string FormatSheetList(IReadOnlyList<string> sheetNames)
    {
        ArgumentNullException.ThrowIfNull(sheetNames);
        return string.Join("\r\n", sheetNames);
    }

    /// <summary>
    /// フルパスのドライブレターを UNC に変換する。
    /// driveResolver は <c>"C"</c> 等のドライブレター 1 文字を受け取り、
    /// マップ先 UNC ルート (例: <c>\\server\share</c>) を返す。ローカル/未マップなら null を返す。
    /// </summary>
    /// <remarks>
    /// driveResolver を引数で受けることで、本ロジックは P/Invoke 等の Windows 依存から切り離されテスト可能になる。
    /// 入力が UNC パス (\\ で始まる) や相対パス、空、null の場合はそのまま (null は空文字) 返す。
    /// </remarks>
    public static string ToUncPath(string fullPath, Func<string, string?> driveResolver)
    {
        ArgumentNullException.ThrowIfNull(driveResolver);
        if (string.IsNullOrEmpty(fullPath)) return string.Empty;

        // すでに UNC
        if (fullPath.StartsWith(@"\\", StringComparison.Ordinal)) return fullPath;

        // ドライブレター形式 X:\... を期待
        if (fullPath.Length < 3 || fullPath[1] != ':' || (fullPath[2] != '\\' && fullPath[2] != '/'))
        {
            return fullPath;
        }

        var driveLetter = fullPath[0].ToString();
        var uncRoot = driveResolver(driveLetter);
        if (string.IsNullOrEmpty(uncRoot)) return fullPath;

        var remainder = fullPath.Substring(2); // "\folder\file.xlsx"
        return uncRoot + remainder;
    }
}
