using System;
using System.Collections.Generic;
using System.Text;

namespace RelaxToolsNext.Features.SheetDiff;

/// <summary>
/// F1-04 シート比較のテスト可能なロジック。
/// 2 つのシート領域を絶対座標ベースで比較し、差分を検出する。Excel COM 非依存。
/// 性能要求 (10K セル × 2 シートを 5 秒以内) は O(rows*cols) のシンプルな
/// 走査で達成 — COM 往復を <see cref="SheetDiffCommand"/> 側で削減することが鍵。
/// </summary>
public static class SheetDiffCore
{
    /// <summary>
    /// 2 つのシート領域を絶対座標ベースで比較する。
    /// UsedRange の開始位置 (StartRow / StartCol) を保持し、両領域の和集合を走査するため、
    /// UsedRange が A1 始まりでないシートでも実セル位置と一致した差分を返す。
    /// </summary>
    public static IReadOnlyList<DiffEntry> CompareSheets(SheetRegion a, SheetRegion b)
    {
        ArgumentNullException.ThrowIfNull(a);
        ArgumentNullException.ThrowIfNull(b);

        // 両領域とも空なら差分なし
        if (a.Rows == 0 && b.Rows == 0) return Array.Empty<DiffEntry>();

        var minRow = a.Rows == 0 ? b.StartRow : (b.Rows == 0 ? a.StartRow : Math.Min(a.StartRow, b.StartRow));
        var maxRow = a.Rows == 0 ? b.EndRow : (b.Rows == 0 ? a.EndRow : Math.Max(a.EndRow, b.EndRow));
        var minCol = a.Rows == 0 ? b.StartCol : (b.Rows == 0 ? a.StartCol : Math.Min(a.StartCol, b.StartCol));
        var maxCol = a.Rows == 0 ? b.EndCol : (b.Rows == 0 ? a.EndCol : Math.Max(a.EndCol, b.EndCol));

        var diffs = new List<DiffEntry>();
        for (int row = minRow; row <= maxRow; row++)
        {
            for (int col = minCol; col <= maxCol; col++)
            {
                var va = a.GetAbsolute(row, col);
                var vb = b.GetAbsolute(row, col);
                if (!StringEquals(va, vb))
                {
                    diffs.Add(new DiffEntry(row, col, va ?? string.Empty, vb ?? string.Empty));
                }
            }
        }
        return diffs;
    }

    /// <summary>
    /// 後方互換シム: 2 つの値配列を A1 起点で比較する。
    /// 新規呼び出しは <see cref="CompareSheets"/> を使うこと。
    /// </summary>
    public static IReadOnlyList<DiffEntry> CompareValues(string?[,] a, string?[,] b)
    {
        ArgumentNullException.ThrowIfNull(a);
        ArgumentNullException.ThrowIfNull(b);
        return CompareSheets(new SheetRegion(1, 1, a), new SheetRegion(1, 1, b));
    }

    /// <summary>
    /// 差分を HTML レポートに整形する。位置は絶対座標 (R{Row}C{Col}) で表示。
    /// </summary>
    public static string BuildHtmlReport(string titleA, string titleB, IReadOnlyList<DiffEntry> diffs)
    {
        ArgumentNullException.ThrowIfNull(diffs);
        var sb = new StringBuilder();
        sb.AppendLine("<!DOCTYPE html><html><head><meta charset=\"utf-8\">");
        sb.AppendLine("<title>RelaxToolsNext シート比較レポート</title>");
        sb.AppendLine("<style>body{font-family:sans-serif;}table{border-collapse:collapse;}td,th{border:1px solid #ccc;padding:4px 8px;}.diff{background:#fff2b3;}</style>");
        sb.AppendLine("</head><body>");
        sb.AppendLine($"<h1>シート比較: {HtmlEscape(titleA)} ↔ {HtmlEscape(titleB)}</h1>");
        sb.AppendLine($"<p>差分件数: {diffs.Count}</p>");
        if (diffs.Count > 0)
        {
            sb.AppendLine("<table><thead><tr><th>位置</th><th>A の値</th><th>B の値</th></tr></thead><tbody>");
            foreach (var d in diffs)
            {
                sb.AppendLine($"<tr><td>R{d.Row}C{d.Col}</td><td class=\"diff\">{HtmlEscape(d.ValueA)}</td><td class=\"diff\">{HtmlEscape(d.ValueB)}</td></tr>");
            }
            sb.AppendLine("</tbody></table>");
        }
        sb.AppendLine("</body></html>");
        return sb.ToString();
    }

    private static bool StringEquals(string? a, string? b)
    {
        // null と "" は同等扱い
        var sa = a ?? string.Empty;
        var sb = b ?? string.Empty;
        return string.Equals(sa, sb, StringComparison.Ordinal);
    }

    private static string HtmlEscape(string s)
    {
        return s.Replace("&", "&amp;")
                .Replace("<", "&lt;")
                .Replace(">", "&gt;")
                .Replace("\"", "&quot;");
    }
}

/// <summary>
/// シートの矩形領域。UsedRange の開始位置 (StartRow / StartCol、1-based 絶対座標) と
/// 値の 2 次元配列を保持し、絶対座標での比較を可能にする。
/// </summary>
public sealed class SheetRegion
{
    public SheetRegion(int startRow, int startCol, string?[,] values)
    {
        if (startRow < 1) throw new ArgumentOutOfRangeException(nameof(startRow));
        if (startCol < 1) throw new ArgumentOutOfRangeException(nameof(startCol));
        ArgumentNullException.ThrowIfNull(values);
        StartRow = startRow;
        StartCol = startCol;
        Values = values;
    }

    public int StartRow { get; }
    public int StartCol { get; }
    public string?[,] Values { get; }

    public int Rows => Values.GetLength(0);
    public int Cols => Values.GetLength(1);
    public int EndRow => Rows == 0 ? StartRow - 1 : StartRow + Rows - 1;
    public int EndCol => Cols == 0 ? StartCol - 1 : StartCol + Cols - 1;

    /// <summary>
    /// 絶対 (row, col) の値を返す。領域外なら null。
    /// </summary>
    public string? GetAbsolute(int absRow, int absCol)
    {
        var r = absRow - StartRow;
        var c = absCol - StartCol;
        if (r < 0 || r >= Rows || c < 0 || c >= Cols) return null;
        return Values[r, c];
    }
}

/// <summary>1 件の差分。Row / Col は **1-based 絶対座標** (Excel の行列番号と一致)。</summary>
public sealed record DiffEntry(int Row, int Col, string ValueA, string ValueB);
