using EasyWorkbook.Addressing;

namespace EasyWorkbook;

/// <summary>
/// Root of the object model, like <c>Application</c> in VBA. It holds open workbooks in memory and never starts
/// Excel. Instances share no state, but a single instance must not be used from several threads at once.
/// </summary>
public sealed class Application : IDisposable
{
    /// <summary>Creates an application with no open workbooks.</summary>
    public Application() => Workbooks = new Workbooks(this);

    /// <summary>Open workbooks.</summary>
    public Workbooks Workbooks { get; }

    /// <summary>The workbook that was opened, added or activated last.</summary>
    public Workbook? ActiveWorkbook { get; internal set; }

    /// <summary>The active sheet of the active workbook.</summary>
    public Worksheet? ActiveSheet => ActiveWorkbook?.ActiveSheet;

    /// <summary>View settings of the active sheet, such as frozen panes and zoom.</summary>
    public Window ActiveWindow => new(ActiveWorkbook ?? throw new InvalidOperationException("No workbook is open."));

    /// <summary>The active cell. Prefer variables such as <c>ws.Range["A1"]</c>, which do not depend on what is active.</summary>
    public Range ActiveCell => ActiveWindow.ActiveCell;

    /// <summary>The selected cells.</summary>
    public Range Selection => ActiveWindow.Selection;

    /// <summary>Ranges of the active sheet by address or name, as <c>Range</c> without a sheet in VBA.</summary>
    public RangeSelector Range => ActiveWindow.ActiveSheet.Range;

    /// <summary>All cells of the active sheet.</summary>
    public Range Cells => ActiveWindow.ActiveSheet.Cells;

    /// <summary>All rows of the active sheet.</summary>
    public Range Rows => Cells.Rows;

    /// <summary>All columns of the active sheet.</summary>
    public Range Columns => Cells.Columns;

    /// <summary>
    /// <see cref="XlCalculationState.xlPending"/> after cells of any open workbook changed: formula results read
    /// from the file may then be out of date until Excel opens the saved file.
    /// </summary>
    public XlCalculationState CalculationState => Workbooks.Any(workbook => workbook.IsCalculationPending)
        ? XlCalculationState.xlPending
        : XlCalculationState.xlDone;

    /// <summary>Has no effect: there is no Excel window. It lets code from VBA work unchanged.</summary>
    public bool ScreenUpdating { get; set; } = true;

    /// <summary>Has no effect: there is no Excel window. It lets code from VBA work unchanged.</summary>
    public bool DisplayAlerts { get; set; } = true;

    /// <summary>Has no effect: there is no Excel window. It lets code from VBA work unchanged.</summary>
    public bool EnableEvents { get; set; } = true;

    /// <summary>Has no effect: there is no Excel window. It lets code from VBA work unchanged.</summary>
    public bool DisplayStatusBar { get; set; } = true;

    /// <summary>Has no effect: there is no Excel window. It lets code from VBA work unchanged.</summary>
    public bool PrintCommunication { get; set; } = true;

    /// <summary>Has no effect: Excel always calculates a changed file when it opens it. It lets code from VBA work unchanged.</summary>
    public XlCalculation Calculation { get; set; } = XlCalculation.xlCalculationAutomatic;

    /// <summary>Has no effect: there is no Excel window. As in VBA, the value is false or a text.</summary>
    public object StatusBar { get; set; } = false;

    /// <summary>True when a range waits for <see cref="Range.PasteSpecial"/>. Assigning false forgets it.</summary>
    public bool CutCopyMode
    {
        get => Clipboard is not null;
        set => Clipboard = value ? Clipboard : null;
    }

    /// <summary>The range last copied with <see cref="Range.Copy"/> without a destination.</summary>
    internal Range? Clipboard { get; set; }

    internal FindCriteria? LastFind { get; set; }

    /// <summary>Joins ranges of one worksheet into a single range with several areas.</summary>
    /// <param name="ranges">Two or more ranges.</param>
    public Range Union(params Range[] ranges)
    {
        ArgumentNullException.ThrowIfNull(ranges);
        if (ranges.Length == 0)
        {
            throw new ArgumentException("At least one range is required.", nameof(ranges));
        }

        RequireSameSheet(ranges);
        var areas = new List<CellArea>();
        foreach (var area in ranges.SelectMany(range => range.CellAreas))
        {
            if (areas.Exists(existing => existing.Contains(area)))
            {
                continue;
            }

            areas.RemoveAll(area.Contains);
            areas.Add(area);
        }

        return new Range(ranges[0].Worksheet, [.. areas]);
    }

    /// <summary>Returns the cells common to all ranges, or null when there are none.</summary>
    /// <param name="ranges">Two or more ranges.</param>
    public Range? Intersect(params Range[] ranges)
    {
        ArgumentNullException.ThrowIfNull(ranges);
        if (ranges.Length == 0)
        {
            throw new ArgumentException("At least one range is required.", nameof(ranges));
        }

        RequireSameSheet(ranges);
        IEnumerable<CellArea> areas = ranges[0].CellAreas;
        foreach (var range in ranges.Skip(1))
        {
            areas = areas.SelectMany(area => range.CellAreas.Select(area.Intersect)).OfType<CellArea>();
        }

        var result = areas.Distinct().ToArray();
        return result.Length == 0 ? null : new Range(ranges[0].Worksheet, result);
    }

    /// <summary>Closes all workbooks without saving them.</summary>
    public void Quit() => Dispose();

    /// <inheritdoc />
    public void Dispose()
    {
        foreach (var workbook in Workbooks)
        {
            workbook.Close();
        }
    }

    private static void RequireSameSheet(Range[] ranges)
    {
        if (ranges.Any(range => range.Worksheet != ranges[0].Worksheet))
        {
            throw new ArgumentException("All ranges must be on the same worksheet.");
        }
    }
}
