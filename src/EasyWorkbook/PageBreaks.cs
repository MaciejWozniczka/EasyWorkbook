using DocumentFormat.OpenXml;
using EasyWorkbook.Addressing;
using EasyWorkbook.Storage;
using S = DocumentFormat.OpenXml.Spreadsheet;

namespace EasyWorkbook;

/// <summary>Page breaks between rows, set by hand. Excel ignores them when the sheet is fitted to a number of pages.</summary>
public sealed class HPageBreaks : VbaCollection<HPageBreak>
{
    private readonly Worksheet _sheet;

    internal HPageBreaks(Worksheet sheet) => _sheet = sheet;

    private protected override IReadOnlyList<HPageBreak> Items =>
        PageBreakStore.In<S.RowBreaks>(_sheet.Frame).Select(item => new HPageBreak(_sheet, item)).ToList();

    /// <summary>Starts a new page at the first row of the range.</summary>
    /// <param name="Before">Range under the break.</param>
    public HPageBreak Add(Range Before)
    {
        ArgumentNullException.ThrowIfNull(Before);
        return new HPageBreak(_sheet, PageBreakStore.Add<S.RowBreaks>(_sheet, Before, Before.Row, CellArea.MaxColumn));
    }
}

/// <summary>Page breaks between columns, set by hand. Excel ignores them when the sheet is fitted to a number of pages.</summary>
public sealed class VPageBreaks : VbaCollection<VPageBreak>
{
    private readonly Worksheet _sheet;

    internal VPageBreaks(Worksheet sheet) => _sheet = sheet;

    private protected override IReadOnlyList<VPageBreak> Items =>
        PageBreakStore.In<S.ColumnBreaks>(_sheet.Frame).Select(item => new VPageBreak(_sheet, item)).ToList();

    /// <summary>Starts a new page at the first column of the range.</summary>
    /// <param name="Before">Range to the right of the break.</param>
    public VPageBreak Add(Range Before)
    {
        ArgumentNullException.ThrowIfNull(Before);
        return new VPageBreak(_sheet, PageBreakStore.Add<S.ColumnBreaks>(_sheet, Before, Before.Column, CellArea.MaxRow));
    }
}

/// <summary>A page break between rows.</summary>
public sealed class HPageBreak
{
    private readonly Worksheet _sheet;
    private readonly S.Break _element;

    internal HPageBreak(Worksheet sheet, S.Break element) => (_sheet, _element) = (sheet, element);

    /// <summary>The first cell under the break.</summary>
    public Range Location => _sheet.Cells[PageBreakStore.PositionOf(_element), 1];

    /// <summary>Removes the break.</summary>
    public void Delete() => PageBreakStore.Delete(_sheet, _element);
}

/// <summary>A page break between columns.</summary>
public sealed class VPageBreak
{
    private readonly Worksheet _sheet;
    private readonly S.Break _element;

    internal VPageBreak(Worksheet sheet, S.Break element) => (_sheet, _element) = (sheet, element);

    /// <summary>The first cell to the right of the break.</summary>
    public Range Location => _sheet.Cells[1, PageBreakStore.PositionOf(_element)];

    /// <summary>Removes the break.</summary>
    public void Delete() => PageBreakStore.Delete(_sheet, _element);
}
