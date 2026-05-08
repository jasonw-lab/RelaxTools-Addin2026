using System;

namespace RelaxToolsNext.Features.Hanko;

/// <summary>
/// F-MVP-05 認め印: 入力名のバリデーションなど、Excel COM 非依存の純粋ロジック。
/// 図形描画・色設定は <see cref="HankoCommand"/> に分離 (Excel COM 依存)。
/// </summary>
public static class HankoCore
{
    /// <summary>
    /// 認め印に表示できる最大文字数（Phase 0 仕様、Q-004）。
    /// </summary>
    public const int MaxNameLength = 4;

    /// <summary>
    /// 1cm をポイント単位に変換した値（円形シェイプの直径用、Q-004 解決方針）。
    /// 1 inch = 72 points、1 inch = 2.54 cm なので 1cm = 72/2.54 ≒ 28.346 pt。
    /// </summary>
    public const float OneCentimeterInPoints = 28.346f;

    /// <summary>
    /// 認め印の色 (赤、OLE color)。Phase 0 では固定。
    /// Phase 1 で <see cref="HankoOptions"/> 等のカスタマイズ機構を導入予定。
    /// </summary>
    public const int RedColorOle = 0x000000FF;

    /// <summary>
    /// 入力名を正規化して返す。Trim 済の文字列で <see cref="MaxNameLength"/> 文字以下なら通過。
    /// 空 / 文字数超過は <see cref="ArgumentException"/>、null は <see cref="ArgumentNullException"/>。
    /// </summary>
    public static string ValidateName(string? input)
    {
        if (input == null)
            throw new ArgumentNullException(nameof(input));

        var trimmed = input.Trim();
        if (string.IsNullOrEmpty(trimmed))
            throw new ArgumentException("名前が空です。", nameof(input));

        if (trimmed.Length > MaxNameLength)
            throw new ArgumentException(
                $"名前は{MaxNameLength}文字以内にしてください (実際: {trimmed.Length}文字)。",
                nameof(input));

        return trimmed;
    }
}
