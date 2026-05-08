using System;
using System.Text;

namespace RelaxToolsNext.Features.CharConvert;

/// <summary>
/// F-MVP-03: 文字種変換のテスト可能なロジック。Excel COM 非依存の純粋関数群。
/// 半角/全角 ASCII、大小文字、ひらがな ⇔ カタカナを実装 (Q-003 解決済)。
/// 半角カナ (U+FF66 〜 U+FF9D) は対象外（Phase 1 検討、Q-012）。
/// </summary>
public static class CharConvertCore
{
    // ひらがな・カタカナの Unicode 範囲
    // ひらがな: U+3041 (ぁ) 〜 U+3096 (ゖ)
    // カタカナ: U+30A1 (ァ) 〜 U+30F6 (ヶ)
    // ひらがな + 0x60 = 対応するカタカナ
    private const char HiraganaStart = 'ぁ'; // ぁ
    private const char HiraganaEnd = 'ゖ';   // ゖ
    private const char KatakanaStart = 'ァ'; // ァ
    private const char KatakanaEnd = 'ヶ';   // ヶ
    private const int KanaShift = 0x60;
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

    /// <summary>カタカナ → ひらがな変換 (U+30A1 〜 U+30F6 を U+3041 〜 U+3096 へシフト)。</summary>
    public static string ToHiragana(string input)
    {
        ArgumentNullException.ThrowIfNull(input);

        var sb = new StringBuilder(input.Length);
        foreach (var ch in input)
        {
            if (ch >= KatakanaStart && ch <= KatakanaEnd)
                sb.Append((char)(ch - KanaShift));
            else
                sb.Append(ch);
        }
        return sb.ToString();
    }

    /// <summary>ひらがな → カタカナ変換 (U+3041 〜 U+3096 を U+30A1 〜 U+30F6 へシフト)。</summary>
    public static string ToKatakana(string input)
    {
        ArgumentNullException.ThrowIfNull(input);

        var sb = new StringBuilder(input.Length);
        foreach (var ch in input)
        {
            if (ch >= HiraganaStart && ch <= HiraganaEnd)
                sb.Append((char)(ch + KanaShift));
            else
                sb.Append(ch);
        }
        return sb.ToString();
    }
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
    ToHiragana,
    ToKatakana,
}
