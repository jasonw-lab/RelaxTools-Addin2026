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
            _ => throw new ArgumentOutOfRangeException(nameof(mode), mode, "未対応の変換モードです。"),
        };

        var screen = app.ScreenUpdating;
        try
        {
            app.ScreenUpdating = false;
            foreach (Excel.Range cell in selection.Cells)
            {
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
    }
}
