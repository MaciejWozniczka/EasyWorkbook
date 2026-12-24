namespace EasyWorkbook.Tests;

/// <summary>Base for tests that need an empty workbook.</summary>
public abstract class SheetTest : IDisposable
{
    protected SheetTest()
    {
        Wb = App.Workbooks.Add();
        Ws = Wb.Worksheets[1];
    }

    protected Application App { get; } = new();

    protected Workbook Wb { get; }

    protected Worksheet Ws { get; }

    public void Dispose()
    {
        App.Dispose();
        GC.SuppressFinalize(this);
    }
}
