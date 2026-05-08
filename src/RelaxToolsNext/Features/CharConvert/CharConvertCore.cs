using System;
using System.Text;

namespace RelaxToolsNext.Features.CharConvert;

/// <summary>
/// F-MVP-03: 文字種変換のテスト可能なロジック。Excel COM 非依存の純粋関数群。
/// 半角/全角 ASCII と大小文字変換を実装。Hiragana ⇔ Katakana は Phase 0 では未実装 (Q-003)。
/// </summary>
public static class CharConvertCore
{
    /// <summary>全角 ASCII を半角 ASCII に変換する（全角スペースは半角スペースに）。</summary>
    public static string ToHalfWidthAscii(string input)
    {
        ArgumentNullException.ThrowIfNull(input);

        var sb = new StringBuilder(input.Length);
        foreach (var ch in input)
        {
            if (ch == '　')                 // 全角スペース
                sb.Append(' ');
            else if (ch >= '！' && ch <= '～')  // ！(U+FF01) 〜 ～(U+FF5E)
                sb.Append((char)(ch - '！' + '!'));
            else
                sb.Append(ch);
        }
        return sb.ToString();
    }

    /// <summary>半角 ASCII を全角 ASCII に変換する（半角スペースは全角スペースに）。</summary>
    public static string ToFullWidthAscii(string input)
    {
        ArgumentNullException.ThrowIfNull(input);

        var sb = new StringBuilder(input.Length);
        foreach (var ch in input)
        {
            if (ch == ' ')
                sb.Append('　');
            else if (ch >= '!' && ch <= '~')
                sb.Append((char)(ch - '!' + '！'));
            else
                sb.Append(ch);
        }
        return sb.ToString();
    }

    /// <summary>大文字に変換する（カルチャ非依存）。</summary>
    public static string ToUpperInvariant(string input)
    {
        ArgumentNullException.ThrowIfNull(input);
        return input.ToUpperInvariant();
    }

    /// <summary>小文字に変換する（カルチャ非依存）。</summary>
    public static string ToLowerInvariant(string input)
    {
        ArgumentNullException.ThrowIfNull(input);
        return input.ToLowerInvariant();
    }

    /// <summary>カタカナ → ひらがな変換 (Phase 0 では未実装 Q-003)。</summary>
    public static string ToHiragana(string input)
        => throw new NotImplementedException("Hiragana 変換は Phase 0 では未実装です (docs/questions.md Q-003)。");

    /// <summary>ひらがな → カタカナ変換 (Phase 0 では未実装 Q-003)。</summary>
    public static string ToKatakana(string input)
        => throw new NotImplementedException("Katakana 変換は Phase 0 では未実装です (docs/questions.md Q-003)。");
}

/// <summary>
/// 文字変換モード。リボンの onAction から Command に渡される。
/// </summary>
public enum CharConvertMode
{
    ToHalfWidthAscii,
    ToFullWidthAscii,
    ToUpper,
    ToLower,
}
