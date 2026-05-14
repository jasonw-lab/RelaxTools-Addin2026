using System;
using System.Collections.Generic;
using System.Text;

namespace RelaxToolsNext.Features.MergedCellPaste;

/// <summary>
/// F1-01 結合セル安全コピペのテスト可能なロジック。
/// 振る舞いは元 VBA <c>basGodPaste.copyMergeCellVal</c> /
/// <c>pasteMergeCell</c> をクリーンルーム実装で踏襲: 結合セルは
/// アンカー (左上) のみが論理セル、他は読み書きスキップ。
/// </summary>
public static class MergedCellPasteCore
{
    /// <summary>
    /// 2 次元の値配列と結合アンカー判定から TSV 形式のクリップボード文字列を生成する。
    /// アンカーでないセルは空文字として出力 (元 VBA は完全スキップだが、
    /// 矩形整合性を保つため空セルで埋める)。
    /// </summary>
    /// <param name="values">値の 2 次元配列 [row, col]。</param>
    /// <param name="isAnchor">[row, col] が結合アンカー (or 非結合セル) なら true。</param>
    public static string Serialize(string[,] values, bool[,] isAnchor)
    {
        ArgumentNullException.ThrowIfNull(values);
        ArgumentNullException.ThrowIfNull(isAnchor);
        var rows = values.GetLength(0);
        var cols = values.GetLength(1);
        if (isAnchor.GetLength(0) != rows || isAnchor.GetLength(1) != cols)
        {
            throw new ArgumentException("values と isAnchor の次元が一致しません。");
        }

        var sb = new StringBuilder();
        for (int r = 0; r < rows; r++)
        {
            for (int c = 0; c < cols; c++)
            {
                if (c > 0) sb.Append('\t');
                var v = isAnchor[r, c] ? (values[r, c] ?? string.Empty) : string.Empty;
                sb.Append(EscapeIfNeeded(v));
            }
            if (r < rows - 1) sb.Append("\r\n");
        }
        return sb.ToString();
    }

    /// <summary>
    /// TSV テキストを 2 次元配列に分解する。
    /// タブ・CRLF/LF 区切り、ダブルクォート囲み + <c>""</c> エスケープに対応。
    /// </summary>
    public static IReadOnlyList<IReadOnlyList<string>> Parse(string tsv)
    {
        ArgumentNullException.ThrowIfNull(tsv);
        // CSV パーサと同じロジックを TSV 限定で。委譲して再利用。
        return CsvPaste.CsvPasteCore.Parse(tsv, '\t');
    }

    /// <summary>
    /// ペースト処理で「書き込むべきセル」のインデックス一覧を返す。
    /// 結合アンカーまたは非結合セルに限る。
    /// </summary>
    /// <param name="rows">対象範囲の行数。</param>
    /// <param name="cols">対象範囲の列数。</param>
    /// <param name="isAnchor">対象範囲の結合アンカー判定 [row, col]。</param>
    public static IEnumerable<(int Row, int Col)> WritableCells(int rows, int cols, bool[,] isAnchor)
    {
        ArgumentNullException.ThrowIfNull(isAnchor);
        for (int r = 0; r < rows; r++)
        {
            for (int c = 0; c < cols; c++)
            {
                if (isAnchor[r, c]) yield return (r, c);
            }
        }
    }

    private static string EscapeIfNeeded(string s)
    {
        // タブ・CR・LF・ダブルクォートを含む場合は引用符で囲む
        if (s.IndexOfAny(new[] { '\t', '\r', '\n', '"' }) < 0) return s;
        return "\"" + s.Replace("\"", "\"\"") + "\"";
    }
}
