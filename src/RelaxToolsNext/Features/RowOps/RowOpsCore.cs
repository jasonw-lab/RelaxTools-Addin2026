using System;

namespace RelaxToolsNext.Features.RowOps;

/// <summary>
/// F1-07 行操作のテスト可能なロジック。
/// 数値検証や行範囲計算のみを担い、Excel COM 操作は <see cref="RowOpsCommand"/> 側。
/// </summary>
public static class RowOpsCore
{
    /// <summary>N 行複製の N が許容範囲か検証。1〜1000 を受け入れる。</summary>
    public const int MaxDuplicateN = 1000;

    /// <summary>
    /// N 行複製の入力値を検証する。
    /// </summary>
    /// <exception cref="ArgumentOutOfRangeException">範囲外の場合。</exception>
    public static void ValidateDuplicateN(int n)
    {
        if (n < 1 || n > MaxDuplicateN)
        {
            throw new ArgumentOutOfRangeException(nameof(n),
                $"複製回数は 1〜{MaxDuplicateN} の範囲で指定してください。指定値: {n}");
        }
    }

    /// <summary>
    /// 選択行の範囲 (1-based 行番号) から、コピー後のターゲット範囲を計算する。
    /// duplicate オペレーションで、複製先の行番号レンジを返す。
    /// </summary>
    /// <param name="firstRow">選択範囲の先頭行 (1-based)。</param>
    /// <param name="rowCount">選択範囲の行数。</param>
    /// <param name="duplicateTimes">複製回数。1 で 1 回、2 で 2 回...</param>
    /// <returns>(挿入開始行, 挿入終了行) のタプル。1-based, 両端含む。</returns>
    public static (int InsertStart, int InsertEnd) CalculateDuplicateRange(int firstRow, int rowCount, int duplicateTimes)
    {
        if (firstRow < 1) throw new ArgumentOutOfRangeException(nameof(firstRow));
        if (rowCount < 1) throw new ArgumentOutOfRangeException(nameof(rowCount));
        if (duplicateTimes < 1) throw new ArgumentOutOfRangeException(nameof(duplicateTimes));

        var insertStart = firstRow + rowCount;
        var insertEnd = insertStart + rowCount * duplicateTimes - 1;
        return (insertStart, insertEnd);
    }
}
