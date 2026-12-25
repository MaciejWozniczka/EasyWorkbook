using EasyWorkbook.Addressing;

namespace EasyWorkbook.Formulas;

/// <summary>
/// Inserting or deleting cells: everything inside the band from <paramref name="Start"/> on moves
/// by <paramref name="Count"/> along one axis.
/// </summary>
internal sealed record StructuralEdit(string Sheet, bool AlongRows, bool IsInsert, int Start, int Count, int BandStart, int BandEnd)
{
    private int Max => AlongRows ? CellArea.MaxRow : CellArea.MaxColumn;

    public static StructuralEdit Create(string sheet, CellArea area, bool alongRows, bool isInsert) => alongRows
        ? new StructuralEdit(sheet, true, isInsert, area.Top, area.RowCount, area.Left, area.Right)
        : new StructuralEdit(sheet, false, isInsert, area.Left, area.ColumnCount, area.Top, area.Bottom);

    /// <summary>True when entire rows or columns move.</summary>
    public bool IsEntire => BandStart == 1 && BandEnd == (AlongRows ? CellArea.MaxColumn : CellArea.MaxRow);

    /// <summary>Where the area is after the edit, or null when it was deleted.</summary>
    public CellArea? Apply(CellArea area)
    {
        var (low, high, crossLow, crossHigh) = AlongRows
            ? (area.Top, area.Bottom, area.Left, area.Right)
            : (area.Left, area.Right, area.Top, area.Bottom);

        if (crossLow < BandStart || crossHigh > BandEnd || (low == 1 && high == Max))
        {
            return area;
        }

        if (Apply(low, high) is not { } moved)
        {
            return null;
        }

        return AlongRows
            ? area with { Top = moved.Low, Bottom = moved.High }
            : area with { Left = moved.Low, Right = moved.High };
    }

    public (int Low, int High)? Apply(int low, int high)
    {
        if (IsInsert)
        {
            low = low >= Start ? low + Count : low;
            high = Math.Min(high >= Start ? high + Count : high, Max);
            return low > Max ? null : (low, high);
        }

        var end = Start + Count - 1;
        if (low >= Start && high <= end)
        {
            return null;
        }

        return (Collapse(low, Start), Collapse(high, Start - 1));

        int Collapse(int value, int whenDeleted) =>
            value > end ? value - Count : value >= Start ? whenDeleted : value;
    }
}
