using System;
using ExcelDna.Integration;
using Excel = Microsoft.Office.Interop.Excel;
using Office = Microsoft.Office.Core;

namespace RelaxToolsNext.Features.Hanko;

/// <summary>
/// F-MVP-05 認め印: 選択セル位置に「赤・直径 1cm・縦書き」の楕円シェイプを挿入する (Q-004 仮置き解決)。
///
/// <para>仕様 (Phase 0)</para>
/// <list type="bullet">
///   <item>Application.InputBox で名前を取得（最大 4 文字、超過時は <see cref="HankoCore.ValidateName"/> が例外）</item>
///   <item>キャンセルまたは空入力時は何も挿入しない</item>
///   <item>選択セルの左上を基準点に楕円（直径 1cm = <see cref="HankoCore.OneCentimeterInPoints"/> pt）を挿入</item>
///   <item>枠線色 = 赤 (<see cref="HankoCore.RedColorOle"/>)、塗りつぶしなし、テキスト = 入力名、縦書き、赤色</item>
/// </list>
///
/// <para>制限</para>
/// <list type="bullet">
///   <item>色 / サイズ / フォントは固定。Phase 1 で <c>OptionsDialog</c> + ユーザー設定 JSON 経由のカスタマイズに拡張予定 (Q-004)</item>
///   <item>データ印（楕円 + 日付）は Phase 1 で別 Command として追加</item>
///   <item>名前のユーザー設定保存は Phase 1（毎回 InputBox 入力が必要）</item>
/// </list>
/// </summary>
public sealed class HankoCommand
{
    public void Execute()
    {
        var app = (Excel.Application)ExcelDnaUtil.Application;
        var sheet = app.ActiveSheet as Excel.Worksheet
            ?? throw new InvalidOperationException("アクティブシートがありません。");
        var anchor = (app.Selection as Excel.Range)?.Cells[1, 1] as Excel.Range
            ?? throw new InvalidOperationException("セルが選択されていません。");

        // 名前を InputBox で取得 (Type:=2 で文字列)
        // - キャンセル時は false (bool) を返す
        // - 空 OK 時は "" を返す
        var input = app.InputBox(
            Prompt: $"認め印に表示する名前を入力してください (最大 {HankoCore.MaxNameLength} 文字):",
            Title: "認め印作成",
            Default: Type.Missing,
            Left: Type.Missing,
            Top: Type.Missing,
            HelpFile: Type.Missing,
            HelpContextID: Type.Missing,
            Type: 2);

        // キャンセル → bool false
        if (input is bool) return;
        if (input is not string raw || string.IsNullOrWhiteSpace(raw)) return;

        // バリデーション (Core 側で例外)
        var name = HankoCore.ValidateName(raw);

        // 楕円を挿入
        var diameter = HankoCore.OneCentimeterInPoints;
        var left = (float)(double)anchor.Left;
        var top = (float)(double)anchor.Top;

        var shape = sheet.Shapes.AddShape(
            Type: Office.MsoAutoShapeType.msoShapeOval,
            Left: left,
            Top: top,
            Width: diameter,
            Height: diameter);

        // 塗りなし + 赤枠
        shape.Fill.Visible = Office.MsoTriState.msoFalse;
        shape.Line.ForeColor.RGB = HankoCore.RedColorOle;
        shape.Line.Weight = 1.5f;

        // テキスト = 名前、縦書き、赤
        var tf = shape.TextFrame2;
        tf.TextRange.Text = name;
        tf.Orientation = Office.MsoTextOrientation.msoTextOrientationVerticalFarEast;
        tf.TextRange.Font.Fill.ForeColor.RGB = HankoCore.RedColorOle;
        // 4 文字でも読めるよう、フォントサイズは小さめに
        tf.TextRange.Font.Size = 9;
    }
}
