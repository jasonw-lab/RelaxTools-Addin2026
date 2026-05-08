using System;
using ExcelDna.Integration;
using Excel = Microsoft.Office.Interop.Excel;

namespace RelaxToolsNext.Features.CharConvert;

/// <summary>
/// F-MVP-03: 選択範囲の各セルに <see cref="CharConvertCore"/> の変換を適用する。
/// </summary>
public sealed class CharConvertCommand
{
    public void Execute(CharConvertMode mode)
    {
        var app = (Excel.Application)ExcelDnaUtil.Application;
        var selection = app.Selection as Excel.Range
            ?? throw new InvalidOperationException("セル範囲が選択されていません。");

        Func<string, string> convert = mode switch
        {
            CharConvertMode.ToHalfWidthAscii => CharConvertCore.ToHalfWidthAscii,
            CharConvertMode.ToFullWidthAscii => CharConvertCore.ToFullWidthAscii,
            CharConvertMode.ToUpper => CharConvertCore.ToUpperInvariant,
            CharConvertMode.ToLower => CharConvertCore.ToLowerInvariant,
            CharConvertMode.ToHiragana => CharConvertCore.ToHiragana,
            CharConvertMode.ToKatakana => CharConvertCore.ToKatakana,
            _ => throw new ArgumentOutOfRangeException(nameof(mode), mode, "未対応の変換モードです。"),
        };

        var screen = app.ScreenUpdating;
        try
        {
            app.ScreenUpdating = false;
            foreach (Excel.Range cell in selection.Cells)
            {
                // 数式セルは値変換対象外（プロンプト集 §4 F-MVP-03 仕様）
                // HasFormula は単一セルでは bool を返す（複合 Range では null/混在の場合がある）
                if (cell.HasFormula is bool hasFormula && hasFormula)
                    continue;

                if (cell.Value2 is string s)
                {
                    cell.Value2 = convert(s);
                }
            }
        }
        finally
        {
            app.ScreenUpdating = screen;
        }

        // NOTE: アンドゥポイント未設定 (Q-010 で Phase 1 へ deferred)。
        // VBA / Excel-DNA でマクロ変更は標準のアンドゥスタックに乗らないため、
        // OnUndo 登録 + 元値の保存・復元が必要 (Phase 1 で実装検討)。
    }
}
