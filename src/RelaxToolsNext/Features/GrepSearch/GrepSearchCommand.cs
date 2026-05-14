using System;
using System.Collections.Generic;
using System.Linq;
using System.Text.RegularExpressions;
using System.Windows.Forms;
using ExcelDna.Integration;
using Excel = Microsoft.Office.Interop.Excel;

namespace RelaxToolsNext.Features.GrepSearch;

/// <summary>
/// F1-03 拡張検索。ダイアログでキーワードを受け取り、全シート (またはアクティブ) のセル + シェイプ内テキストを走査。
/// 結果は新規シートに「シート名 / 位置 / 種別 / マッチ文字列」を出力する。
/// </summary>
public sealed class GrepSearchCommand
{
    public void Execute()
    {
        var app = (Excel.Application)ExcelDnaUtil.Application;
        var workbook = app.ActiveWorkbook
            ?? throw new InvalidOperationException("アクティブブックがありません。");

        var options = PromptForOptions();
        if (options is null) return;

        var regex = GrepSearchCore.BuildRegex(options);
        var results = new List<GrepResult>();
        var timeoutCount = 0;

        var screen = app.ScreenUpdating;
        try
        {
            app.ScreenUpdating = false;
            var sheets = options.AllSheets
                ? workbook.Worksheets.Cast<Excel.Worksheet>()
                : new[] { (Excel.Worksheet)workbook.ActiveSheet };

            foreach (var ws in sheets)
            {
                SearchCells(ws, regex, results, ref timeoutCount);
                if (options.IncludeShapes) SearchShapes(ws, regex, results, ref timeoutCount);
            }
        }
        finally
        {
            app.ScreenUpdating = screen;
        }

        if (timeoutCount > 0)
        {
            MessageBox.Show(
                $"パターンが複雑で {timeoutCount} 件のセル/シェイプを評価タイムアウトしました " +
                $"(各 {GrepSearchCore.MatchTimeout.TotalSeconds:F0} 秒上限)。\n" +
                "正規表現を見直してください (例: (a+)+ のようなネスト量化子を避ける)。",
                "RelaxToolsNext - 検索タイムアウト",
                MessageBoxButtons.OK, MessageBoxIcon.Warning);
        }

        if (results.Count == 0)
        {
            MessageBox.Show("該当するセル / シェイプはありません。", "RelaxToolsNext",
                MessageBoxButtons.OK, MessageBoxIcon.Information);
            return;
        }

        OutputResultsSheet(workbook, results, options);
    }

    private static GrepOptions? PromptForOptions()
    {
        var keyword = Microsoft.VisualBasic.Interaction.InputBox(
            "検索キーワードを入力してください。\n正規表現を使う場合は先頭に `re:` を付ける (例: re:^Total)",
            "RelaxToolsNext - 拡張検索",
            "");
        if (string.IsNullOrEmpty(keyword)) return null;

        var useRegex = keyword.StartsWith("re:", StringComparison.Ordinal);
        if (useRegex) keyword = keyword.Substring(3);

        var caseSensitive = MessageBox.Show(
            "大文字小文字を区別しますか？",
            "RelaxToolsNext - 拡張検索",
            MessageBoxButtons.YesNo,
            MessageBoxIcon.Question) == DialogResult.Yes;

        var allSheets = MessageBox.Show(
            "全シートを検索対象にしますか？\n(いいえ = アクティブシートのみ)",
            "RelaxToolsNext - 拡張検索",
            MessageBoxButtons.YesNo,
            MessageBoxIcon.Question) == DialogResult.Yes;

        var includeShapes = MessageBox.Show(
            "シェイプ内テキストも検索対象にしますか？",
            "RelaxToolsNext - 拡張検索",
            MessageBoxButtons.YesNo,
            MessageBoxIcon.Question) == DialogResult.Yes;

        return new GrepOptions(keyword, useRegex, caseSensitive, allSheets, includeShapes);
    }

    private static void SearchCells(Excel.Worksheet ws, Regex regex, List<GrepResult> results, ref int timeoutCount)
    {
        var used = ws.UsedRange;
        if (used is null) return;
        var rows = used.Rows.Count;
        var cols = used.Columns.Count;
        if (rows == 0 || cols == 0) return;

        // 一括取得で COM 往復削減
        object? raw = used.Value2;
        if (raw is null) return;

        if (rows == 1 && cols == 1)
        {
            // 単一セルは object[,] にならない
            var text = raw.ToString();
            if (GrepSearchCore.IsMatch(text, regex, out var to))
            {
                results.Add(new GrepResult(ws.Name, $"R{used.Row}C{used.Column}", text ?? "", GrepResultKind.Cell));
            }
            if (to) timeoutCount++;
            return;
        }

        var arr = (object[,])raw;
        var firstRow = used.Row;
        var firstCol = used.Column;
        for (int r = 1; r <= rows; r++)
        {
            for (int c = 1; c <= cols; c++)
            {
                var v = arr[r, c]?.ToString();
                if (GrepSearchCore.IsMatch(v, regex, out var to))
                {
                    var addr = $"R{firstRow + r - 1}C{firstCol + c - 1}";
                    results.Add(new GrepResult(ws.Name, addr, v ?? "", GrepResultKind.Cell));
                }
                if (to) timeoutCount++;
            }
        }
    }

    private static void SearchShapes(Excel.Worksheet ws, Regex regex, List<GrepResult> results, ref int timeoutCount)
    {
        foreach (Excel.Shape shp in ws.Shapes)
        {
            string? text = null;
            try
            {
                // TextFrame2 はテキストを持たないシェイプでも取得できるが、
                // TextRange.Text 参照時に例外になる場合があるので try/catch でラップ
                var tf = shp.TextFrame2;
                text = tf?.TextRange?.Text;
            }
            catch { /* シェイプによっては TextFrame 取得が失敗するので無視 */ }

            if (GrepSearchCore.IsMatch(text, regex, out var to))
            {
                results.Add(new GrepResult(ws.Name, shp.Name, text ?? "", GrepResultKind.Shape));
            }
            if (to) timeoutCount++;
        }
    }

    private static void OutputResultsSheet(Excel.Workbook workbook, IReadOnlyList<GrepResult> results, GrepOptions options)
    {
        var sheet = (Excel.Worksheet)workbook.Worksheets.Add();
        sheet.Name = "GrepResult_" + DateTime.Now.ToString("HHmmss");

        var data = new object[results.Count + 1, 4];
        data[0, 0] = "シート";
        data[0, 1] = "位置";
        data[0, 2] = "種別";
        data[0, 3] = "マッチ文字列";
        for (int i = 0; i < results.Count; i++)
        {
            data[i + 1, 0] = results[i].SheetName;
            data[i + 1, 1] = results[i].Location;
            data[i + 1, 2] = results[i].Kind == GrepResultKind.Cell ? "セル" : "シェイプ";
            data[i + 1, 3] = results[i].MatchedText;
        }

        var dest = (Excel.Range)sheet.Range[
            sheet.Cells[1, 1],
            sheet.Cells[results.Count + 1, 4]];
        dest.Value2 = data;
        ((Excel.Range)sheet.Rows[1]).Font.Bold = true;

        MessageBox.Show($"検索完了。{results.Count} 件ヒットしました。",
            "RelaxToolsNext", MessageBoxButtons.OK, MessageBoxIcon.Information);
    }
}
