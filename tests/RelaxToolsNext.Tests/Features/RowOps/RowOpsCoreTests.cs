using System;
using RelaxToolsNext.Features.RowOps;
using Xunit;

namespace RelaxToolsNext.Tests.Features.RowOps;

public class RowOpsCoreTests
{
    // ---- ValidateDuplicateN ----

    [Theory]
    [InlineData(1)]
    [InlineData(500)]
    [InlineData(1000)]
    public void ValidateDuplicateN_ValidRange_NoThrow(int n)
    {
        RowOpsCore.ValidateDuplicateN(n);
    }

    [Theory]
    [InlineData(0)]
    [InlineData(-1)]
    [InlineData(1001)]
    public void ValidateDuplicateN_OutOfRange_Throws(int n)
    {
        Assert.Throws<ArgumentOutOfRangeException>(() => RowOpsCore.ValidateDuplicateN(n));
    }

    // ---- CalculateDuplicateRange: golden ----

    [Fact]
    public void CalculateDuplicateRange_SingleRowOneTime_InsertsBelow()
    {
        // 行 5 の単一行を 1 回複製 → 行 6 に 1 行挿入
        var (start, end) = RowOpsCore.CalculateDuplicateRange(firstRow: 5, rowCount: 1, duplicateTimes: 1);

        Assert.Equal(6, start);
        Assert.Equal(6, end);
    }

    [Fact]
    public void CalculateDuplicateRange_ThreeRowsTwoTimes_InsertsSixBelow()
    {
        // 行 10〜12 (3 行) を 2 回複製 → 行 13〜18 (6 行) 挿入
        var (start, end) = RowOpsCore.CalculateDuplicateRange(firstRow: 10, rowCount: 3, duplicateTimes: 2);

        Assert.Equal(13, start);
        Assert.Equal(18, end);
    }

    // ---- CalculateDuplicateRange: 主要エッジ ----

    [Theory]
    [InlineData(0, 1, 1)]
    [InlineData(1, 0, 1)]
    [InlineData(1, 1, 0)]
    public void CalculateDuplicateRange_InvalidArgs_Throws(int firstRow, int rowCount, int times)
    {
        Assert.Throws<ArgumentOutOfRangeException>(() =>
            RowOpsCore.CalculateDuplicateRange(firstRow, rowCount, times));
    }
}
