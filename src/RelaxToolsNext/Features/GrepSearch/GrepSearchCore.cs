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
    /// 1 マッチあたりの Regex 評価タイムアウト。catastrophic backtracking で
    /// UI スレッドが固まらないよう短く設定する。
    /// </summary>
    public static readonly TimeSpan MatchTimeout = TimeSpan.FromSeconds(1);

    /// <summary>
    /// オプションから <see cref="Regex"/> インスタンスを構築する。
    /// UseRegex=false の場合は文字列としてエスケープして使う。
    /// 評価タイムアウト (<see cref="MatchTimeout"/>) を必ず付与する。
    /// </summary>
    public static Regex BuildRegex(GrepOptions options)
    {
        ArgumentNullException.ThrowIfNull(options);
        if (string.IsNullOrEmpty(options.Keyword))
            throw new ArgumentException("検索キーワードが空です。", nameof(options));

        var pattern = options.UseRegex ? options.Keyword : Regex.Escape(options.Keyword);
        var regexOptions = RegexOptions.Compiled;
        if (!options.CaseSensitive) regexOptions |= RegexOptions.IgnoreCase;
        return new Regex(pattern, regexOptions, MatchTimeout);
    }

    /// <summary>
    /// テキストがパターンにマッチするか。null・空は false。
    /// catastrophic backtracking などでタイムアウトした場合は false を返し、呼出側で
    /// <c>timedOut</c> を確認できるようにする。
    /// </summary>
    public static bool IsMatch(string? text, Regex regex, out bool timedOut)
    {
        ArgumentNullException.ThrowIfNull(regex);
        timedOut = false;
        if (string.IsNullOrEmpty(text)) return false;
        try
        {
            return regex.IsMatch(text);
        }
        catch (RegexMatchTimeoutException)
        {
            timedOut = true;
            return false;
        }
    }

    /// <summary>
    /// 後方互換: タイムアウト状態を呼出側で気にしない用途。
    /// </summary>
    public static bool IsMatch(string? text, Regex regex) => IsMatch(text, regex, out _);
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
