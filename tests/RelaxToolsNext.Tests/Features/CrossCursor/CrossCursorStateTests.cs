using RelaxToolsNext.Features.CrossCursor;

namespace RelaxToolsNext.Tests.Features.CrossCursor;

public class CrossCursorStateTests
{
    [Fact]
    public void IsEnabled_UnknownKey_ReturnsFalse()
    {
        var state = new CrossCursorState();
        Assert.False(state.IsEnabled("Book1.xlsx"));
    }

    [Fact]
    public void Toggle_FromInitial_ReturnsTrueAndPersists()
    {
        var state = new CrossCursorState();

        var result = state.Toggle("Book1.xlsx");

        Assert.True(result);
        Assert.True(state.IsEnabled("Book1.xlsx"));
    }

    [Fact]
    public void Toggle_Twice_ReturnsToFalse()
    {
        var state = new CrossCursorState();

        state.Toggle("Book1.xlsx");
        var result = state.Toggle("Book1.xlsx");

        Assert.False(result);
        Assert.False(state.IsEnabled("Book1.xlsx"));
    }

    [Fact]
    public void Workbooks_AreIsolated()
    {
        var state = new CrossCursorState();

        state.Toggle("Book1.xlsx");

        Assert.True(state.IsEnabled("Book1.xlsx"));
        Assert.False(state.IsEnabled("Book2.xlsx"));
    }

    [Fact]
    public void Toggle_AlternatesBetweenTwoWorkbooks_PreservesEachState()
    {
        var state = new CrossCursorState();

        state.Toggle("BookA");           // A: true
        state.Toggle("BookB");           // B: true
        state.Toggle("BookA");           // A: false

        Assert.False(state.IsEnabled("BookA"));
        Assert.True(state.IsEnabled("BookB"));
    }
}
