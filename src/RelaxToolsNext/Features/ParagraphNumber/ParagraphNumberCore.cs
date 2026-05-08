using System;
using System.Collections.Generic;
using System.Text.RegularExpressions;

namespace RelaxToolsNext.Features.ParagraphNumber;

/// <summary>
/// F-MVP-06: 段落番号 (1, 1.1, 1.1.1...) の生成ロジック。Excel COM 非依存。
/// </summary>
public static class ParagraphNumberCore
{
    /// <summary>
    /// 既存セルテキスト先頭の段落番号パターン (`^\d+(\.\d+)*\s*`) を取り除いた残り部分を返す。
    /// 段落番号の再付与時に「番号部分だけ更新する」ために使う。
    /// </summary>
    public static string StripExistingNumber(string text)
    {
        ArgumentNullException.ThrowIfNull(text);
        return Regex.Replace(text, @"^\d+(?:\.\d+)*\s*", "");
    }

    /// <summary>
    /// 段落番号と元テキストを結合して 1 行の最終テキストを組み立てる。
    /// 元テキストに既存の段落番号があれば <see cref="StripExistingNumber"/> で剥がしてから結合する (idempotent)。
    /// </summary>
    public static string FormatRow(string number, string text)
    {
        ArgumentNullException.ThrowIfNull(number);
        ArgumentNullException.ThrowIfNull(text);

        var stripped = StripExistingNumber(text);
        return string.IsNullOrEmpty(stripped) ? number : $"{number} {stripped}";
    }

    /// <summary>
    /// 各行の階層レベル (1 始まり) から、対応する段落番号文字列を生成する。
    ///
    /// 例: levels = [1, 2, 2, 1, 2] → ["1", "1.1", "1.2", "2", "2.1"]
    /// 階層が深く飛んだ場合、間の階層を 1 から自動で埋める。
    /// 浅い階層に戻ると、それより深いカウンタはリセットされる。
    /// </summary>
    /// <param name="levels">各行の階層レベル (1 以上の整数)</param>
    /// <returns>各行の段落番号文字列</returns>
    public static IReadOnlyList<string> Generate(IReadOnlyList<int> levels)
    {
        ArgumentNullException.ThrowIfNull(levels);

        var counters = new List<int>(); // 1-indexed: counters[0] = レベル 1 のカウンタ
        var result = new List<string>(levels.Count);

        for (var row = 0; row < levels.Count; row++)
        {
            var level = levels[row];
            if (level < 1)
                throw new ArgumentException($"levels[{row}] = {level} は 1 以上である必要があります。", nameof(levels));

            // 不足分を 0 で埋める
            while (counters.Count < level)
                counters.Add(0);

            // 当該レベルのカウンタをインクリメント
            counters[level - 1]++;

            // それより深いレベルのカウンタはリセット (戻った場合)
            for (var i = level; i < counters.Count; i++)
                counters[i] = 0;

            // 出力組立: レベル 1 〜 level のカウンタを . 連結
            var parts = new string[level];
            for (var i = 0; i < level; i++)
                parts[i] = counters[i].ToString();
            result.Add(string.Join(".", parts));
        }

        return result;
    }
}
