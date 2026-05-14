using System;
using System.Collections.Generic;
using System.Text;

namespace RelaxToolsNext.Features.CsvPaste;

/// <summary>
/// F1-09 CSV ペースト。クリップボードテキストを CSV/TSV として解析する。
/// 区切り文字は自動判定 (タブ優先、続いてカンマ)。
/// </summary>
public static class CsvPasteCore
{
    /// <summary>
    /// テキストの 1 行目を見て区切り文字を判定する。
    /// タブを 1 つでも含めばタブ、そうでなければカンマを返す。
    /// </summary>
    public static char DetectDelimiter(string text)
    {
        ArgumentNullException.ThrowIfNull(text);
        var firstLineEnd = text.IndexOfAny(new[] { '\r', '\n' });
        var firstLine = firstLineEnd < 0 ? text : text.Substring(0, firstLineEnd);
        return firstLine.Contains('\t') ? '\t' : ',';
    }

    /// <summary>
    /// CSV/TSV テキストを 2 次元配列に解析する。
    /// RFC 4180 に準じてダブルクォート囲み・<c>""</c> エスケープ・引用符内改行を処理する。
    /// </summary>
    /// <param name="text">入力テキスト。</param>
    /// <param name="delimiter">区切り文字。null なら自動判定。</param>
    public static IReadOnlyList<IReadOnlyList<string>> Parse(string text, char? delimiter = null)
    {
        ArgumentNullException.ThrowIfNull(text);
        if (text.Length == 0) return Array.Empty<IReadOnlyList<string>>();

        var delim = delimiter ?? DetectDelimiter(text);
        var rows = new List<IReadOnlyList<string>>();
        var currentRow = new List<string>();
        var field = new StringBuilder();
        bool inQuotes = false;

        for (int i = 0; i < text.Length; i++)
        {
            char c = text[i];

            if (inQuotes)
            {
                if (c == '"')
                {
                    // エスケープ ("") or 引用符終了
                    if (i + 1 < text.Length && text[i + 1] == '"')
                    {
                        field.Append('"');
                        i++;
                    }
                    else
                    {
                        inQuotes = false;
                    }
                }
                else
                {
                    field.Append(c);
                }
                continue;
            }

            if (c == '"')
            {
                inQuotes = true;
                continue;
            }
            if (c == delim)
            {
                currentRow.Add(field.ToString());
                field.Clear();
                continue;
            }
            if (c == '\r')
            {
                // CRLF の場合は次の \n をスキップ
                if (i + 1 < text.Length && text[i + 1] == '\n') i++;
                currentRow.Add(field.ToString());
                field.Clear();
                rows.Add(currentRow);
                currentRow = new List<string>();
                continue;
            }
            if (c == '\n')
            {
                currentRow.Add(field.ToString());
                field.Clear();
                rows.Add(currentRow);
                currentRow = new List<string>();
                continue;
            }
            field.Append(c);
        }

        // 最後のフィールド/行を確定
        currentRow.Add(field.ToString());
        rows.Add(currentRow);

        // 末尾の空行 (テキスト末尾が改行で終わる場合に発生) を 1 つだけ除去
        if (rows.Count > 0 && rows[rows.Count - 1].Count == 1 && rows[rows.Count - 1][0].Length == 0)
        {
            rows.RemoveAt(rows.Count - 1);
        }

        return rows;
    }
}
