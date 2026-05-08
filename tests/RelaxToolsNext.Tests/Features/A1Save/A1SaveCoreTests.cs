using RelaxToolsNext.Features.A1Save;

namespace RelaxToolsNext.Tests.Features.A1Save;

public class A1SaveCoreTests
{
    [Fact]
    public void SelectTargetSheets_ExcludesProtected()
    {
        var sheets = new[]
        {
            new SheetInfo("Sheet1", IsVisible: true, IsProtected: false),
            new SheetInfo("Sheet2", IsVisible: true, IsProtected: true),
            new SheetInfo("Sheet3", IsVisible: true, IsProtected: false),
        };

        var result = A1SaveCore.SelectTargetSheets(sheets);
        Assert.Equal(new[] { "Sheet1", "Sheet3" }, result);
    }

    [Fact]
    public void SelectTargetSheets_ExcludesHidden()
    {
        var sheets = new[]
        {
            new SheetInfo("Sheet1", IsVisible: true, IsProtected: false),
            new SheetInfo("Hidden", IsVisible: false, IsProtected: false),
        };

        var result = A1SaveCore.SelectTargetSheets(sheets);
        Assert.Equal(new[] { "Sheet1" }, result);
    }

    [Fact]
    public void SelectActiveSheet_ReturnsFirstVisibleNonProtected()
    {
        var sheets = new[]
        {
            new SheetInfo("Hidden", IsVisible: false, IsProtected: false),
            new SheetInfo("Protected", IsVisible: true, IsProtected: true),
            new SheetInfo("FirstUsable", IsVisible: true, IsProtected: false),
            new SheetInfo("Second", IsVisible: true, IsProtected: false),
        };

        Assert.Equal("FirstUsable", A1SaveCore.SelectActiveSheet(sheets));
    }

    [Fact]
    public void SelectActiveSheet_AllProtected_ReturnsNull()
    {
        var sheets = new[]
        {
            new SheetInfo("S1", IsVisible: true, IsProtected: true),
            new SheetInfo("S2", IsVisible: true, IsProtected: true),
        };

        Assert.Null(A1SaveCore.SelectActiveSheet(sheets));
    }

    [Fact]
    public void SelectTargetSheets_Empty_ReturnsEmpty()
    {
        Assert.Empty(A1SaveCore.SelectTargetSheets(Array.Empty<SheetInfo>()));
    }
}
