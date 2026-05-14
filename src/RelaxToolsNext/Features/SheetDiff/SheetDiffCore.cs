using System;
using System.Collections.Generic;
using System.Text;

namespace RelaxToolsNext.Features.SheetDiff;

/// <summary>
/// F1-04 シート比較のテスト可能なロジック。
/// 2 つの 2 次元値配列を受け取り差分を検出する。Excel COM 非依存。
/// 性能要求 (10K セル × 2 シートを 5 秒以内) は O(rows*cols) のシンプルな
/// 走査で達成 — COM 往復を <see cref="SheetDiffCommand"/> 側で削減することが鍵。
/// </summary>
public static class SheetDiffCore
{
    /// <summary>
    /// 2 つの 2D 値配列の差分を検出する。
    /// 同じ位置のセルの値文字列表現を比較し、相違があれば <see cref="DiffEntry"/> として返す。
    /// 配列サイズが異なる場合は重複領域のみ比較し、はみ出した側を空 vs 値で扱う。
    /// </summary>
    public static IReadOnlyList<DiffEntry> CompareValues(string?[,] a, string?[,] b)
    {
        ArgumentNullException.ThrowIfNull(a);
        ArgumentNullException.ThrowIfNull(b);

        var rowsA = a.GetLength(0);
        var colsA = a.GetLength(1);
        var rowsB = b.GetLength(0);
        var colsB = b.GetLength(1);

        var rows = Math.Max(rowsA, rowsB);
        var cols = Math.Max(colsA, colsB);

        var diffs = new List<DiffEntry>();
        for (int r = 0; r < rows; r++)
        {
            for (int c = 0; c < cols; c++)
            {
                var va = (r < rowsA && c < colsA) ? a[r, c] : null;
                var vb = (r < rowsB && c < colsB) ? b[r, c] : null;
                if (!StringEquals(va, vb))
                {
                    diffs.Add(new DiffEntry(r, c, va ?? string.Empty, vb ?? string.Empty));
                }
            }
        }
        return diffs;
    }

    /// <summary>
    /// 差分を Markdown 風の HTML レポートに整形する (S11 品質磨き)。
    /// 簡易: 差分行をテーブルで列挙、相違箇所をハイライト。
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
                sb.AppendLine($"<tr><td>R{d.Row + 1}C{d.Col + 1}</td><td class=\"diff\">{HtmlEscape(d.ValueA)}</td><td class=\"diff\">{HtmlEscape(d.ValueB)}</td></tr>");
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

/// <summary>1 件の差分: (Row, Col) は 0-based の配列インデックス。</summary>
public sealed record DiffEntry(int Row, int Col, string ValueA, string ValueB);
