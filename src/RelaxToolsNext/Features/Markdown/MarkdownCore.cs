using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;

namespace RelaxToolsNext.Features.Markdown;

/// <summary>
/// F1-10 Markdown 変換のテスト可能なロジック。
/// 2 次元値配列 ↔ Markdown テーブル文字列の双方向変換。
/// </summary>
public static class MarkdownCore
{
    /// <summary>
    /// 2 次元の値配列を Markdown テーブル文字列に変換する。
    /// 先頭行をヘッダ、続く行をデータ行として扱う。改行は <c>&lt;br&gt;</c> に置換。
    /// </summary>
    public static string Serialize(string[,] values)
    {
        ArgumentNullException.ThrowIfNull(values);
        var rows = values.GetLength(0);
        var cols = values.GetLength(1);
        if (rows == 0 || cols == 0) return string.Empty;

        var sb = new StringBuilder();
        // ヘッダ行
        sb.Append('|');
        for (int c = 0; c < cols; c++) { sb.Append(' ').Append(EscapeCell(values[0, c])).Append(" |"); }
        sb.Append('\n');
        // 区切り行 (デフォルト左寄せ)
        sb.Append('|');
        for (int c = 0; c < cols; c++) sb.Append(" --- |");
        sb.Append('\n');
        // データ行
        for (int r = 1; r < rows; r++)
        {
            sb.Append('|');
            for (int c = 0; c < cols; c++) { sb.Append(' ').Append(EscapeCell(values[r, c])).Append(" |"); }
            sb.Append('\n');
        }
        return sb.ToString();
    }

    /// <summary>
    /// Markdown テーブル文字列を 2 次元配列に解析する。
    /// 区切り行 (`| --- |`) は捨て、ヘッダとデータ行を返す。
    /// </summary>
    public static IReadOnlyList<IReadOnlyList<string>> Parse(string markdown)
    {
        ArgumentNullException.ThrowIfNull(markdown);
        var lines = markdown.Split(new[] { "\r\n", "\n", "\r" }, StringSplitOptions.None)
            .Where(l => !string.IsNullOrWhiteSpace(l))
            .ToList();

        var rows = new List<IReadOnlyList<string>>();
        foreach (var line in lines)
        {
            if (IsSeparatorLine(line)) continue;
            var cells = SplitRow(line);
            rows.Add(cells);
        }
        return rows;
    }

    private static bool IsSeparatorLine(string line)
    {
        // |--- | :--- | :-: | ---: | のパターン: 各セルが `-` `:` 空白 のみで構成され `-` を含む
        var cells = SplitRow(line);
        if (cells.Count == 0) return false;
        foreach (var c in cells)
        {
            var trimmed = c.Trim();
            if (trimmed.Length == 0) return false;
            foreach (var ch in trimmed) if (ch != '-' && ch != ':') return false;
            if (!trimmed.Contains('-')) return false;
        }
        return true;
    }

    private static IReadOnlyList<string> SplitRow(string line)
    {
        var trimmed = line.Trim();
        // 先頭・末尾の '|' を剥がす (バックスラッシュエスケープは保持)
        if (trimmed.StartsWith('|')) trimmed = trimmed.Substring(1);
        if (trimmed.EndsWith('|') && !EndsWithEscapedPipe(trimmed))
            trimmed = trimmed.Substring(0, trimmed.Length - 1);

        // バックスラッシュエスケープ (\\, \|) を考慮した手書きスキャナで分割
        var cells = new List<string>();
        var current = new StringBuilder();
        for (int i = 0; i < trimmed.Length; i++)
        {
            var c = trimmed[i];
            if (c == '\\' && i + 1 < trimmed.Length)
            {
                // エスケープシーケンスはそのまま追記、後続文字も取り込む
                current.Append(c);
                current.Append(trimmed[i + 1]);
                i++;
                continue;
            }
            if (c == '|')
            {
                cells.Add(UnescapeCell(current.ToString().Trim()));
                current.Clear();
                continue;
            }
            current.Append(c);
        }
        cells.Add(UnescapeCell(current.ToString().Trim()));
        return cells;
    }

    private static bool EndsWithEscapedPipe(string s)
    {
        // 末尾 '|' の直前がバックスラッシュ (かつ偶数個でない) ならエスケープ済み
        if (s.Length < 2 || s[s.Length - 1] != '|') return false;
        int backslashes = 0;
        for (int i = s.Length - 2; i >= 0 && s[i] == '\\'; i--) backslashes++;
        return backslashes % 2 == 1;
    }

    private static string EscapeCell(string? v)
    {
        if (v == null) return string.Empty;
        // `|` をエスケープ、CR/LF を <br> に置換
        return v.Replace("\\", "\\\\")
                .Replace("|", "\\|")
                .Replace("\r\n", "<br>")
                .Replace("\n", "<br>")
                .Replace("\r", "<br>");
    }

    private static string UnescapeCell(string v)
    {
        return v.Replace("<br>", "\n")
                .Replace("\\|", "|")
                .Replace("\\\\", "\\");
    }
}
