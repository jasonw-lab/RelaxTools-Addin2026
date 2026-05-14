using System;
using System.Collections.Generic;
using System.Text.RegularExpressions;

namespace RelaxToolsNext.Features.GrepSearch;

/// <summary>
/// F1-03 拡張検索のテスト可能なロジック。
/// マッチング判定とパターン構築を担う。Excel COM 走査は <see cref="GrepSearchCommand"/> 側。
/// </summary>
public static class GrepSearchCore
{
    /// <summary>
    /// オプションから <see cref="Regex"/> インスタンスを構築する。
    /// UseRegex=false の場合は文字列としてエスケープして使う。
    /// </summary>
    public static Regex BuildRegex(GrepOptions options)
    {
        ArgumentNullException.ThrowIfNull(options);
        if (string.IsNullOrEmpty(options.Keyword))
            throw new ArgumentException("検索キーワードが空です。", nameof(options));

        var pattern = options.UseRegex ? options.Keyword : Regex.Escape(options.Keyword);
        var regexOptions = RegexOptions.Compiled;
        if (!options.CaseSensitive) regexOptions |= RegexOptions.IgnoreCase;
        return new Regex(pattern, regexOptions);
    }

    /// <summary>
    /// テキストがパターンにマッチするか。null・空は false。
    /// </summary>
    public static bool IsMatch(string? text, Regex regex)
    {
        ArgumentNullException.ThrowIfNull(regex);
        if (string.IsNullOrEmpty(text)) return false;
        return regex.IsMatch(text);
    }
}

/// <summary>
/// 検索結果 1 件。シート名・セル参照 (またはシェイプ名)・マッチ文字列を保持。
/// </summary>
public sealed record GrepResult(string SheetName, string Location, string MatchedText, GrepResultKind Kind);

/// <summary>マッチ箇所の種別。</summary>
public enum GrepResultKind
{
    /// <summary>セル内テキスト。</summary>
    Cell,
    /// <summary>シェイプ内テキスト。</summary>
    Shape,
}
