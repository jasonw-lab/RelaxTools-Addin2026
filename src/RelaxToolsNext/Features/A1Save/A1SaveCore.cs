using System.Collections.Generic;
using System.Linq;

namespace RelaxToolsNext.Features.A1Save;

/// <summary>
/// F-MVP-02: 全シート A1 保存のテスト可能なロジック。
/// Excel COM オブジェクトに依存しないよう、シート情報は <see cref="SheetInfo"/> POCO で受ける。
/// </summary>
public static class A1SaveCore
{
    /// <summary>
    /// A1 セット対象のシート一覧を決定する。保護シートはスキップする。
    /// </summary>
    public static IReadOnlyList<string> SelectTargetSheets(IEnumerable<SheetInfo> sheets)
    {
        return sheets
            .Where(s => !s.IsProtected && s.IsVisible)
            .Select(s => s.Name)
            .ToList();
    }

    /// <summary>
    /// アクティブ化すべき先頭シートの名前を返す。可視・非保護のうち先頭。該当なしなら null。
    /// </summary>
    public static string? SelectActiveSheet(IEnumerable<SheetInfo> sheets)
    {
        return sheets.FirstOrDefault(s => s.IsVisible && !s.IsProtected)?.Name;
    }
}

/// <summary>
/// シートの最小識別情報。Excel.Worksheet からの抽出結果を保持する POCO。
/// </summary>
public sealed record SheetInfo(string Name, bool IsVisible, bool IsProtected);
