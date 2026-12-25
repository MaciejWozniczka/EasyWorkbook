using EasyWorkbook.Addressing;

namespace EasyWorkbook.Formulas;

/// <summary>One side of a reference. A null coordinate means an entire row or column.</summary>
internal readonly record struct ReferencePoint(long? Row, bool RowAbsolute, long? Column, bool ColumnAbsolute);

/// <summary>
/// A reference found in a formula. <see cref="First"/> is null when a sheet prefix is followed by something
/// other than cells, for example a sheet-level name.
/// </summary>
internal sealed record FormulaReference(string? Workbook, string? Sheet, ReferencePoint? First, ReferencePoint? Last)
{
    /// <summary>True when the reference points outside this workbook.</summary>
    public bool IsExternal => Workbook is not null;

    public CellArea? Area
    {
        get
        {
            if (First is not { } first)
            {
                return null;
            }

            var last = Last ?? first;
            return CellArea.FromCorners(
                first.Row ?? 1, first.Column ?? 1,
                last.Row ?? CellArea.MaxRow, last.Column ?? CellArea.MaxColumn);
        }
    }

    /// <summary>Points the reference at another area, keeping its shape and <c>$</c> markers.</summary>
    public FormulaReference WithArea(CellArea area)
    {
        if (First is not { } first)
        {
            return this;
        }

        var last = Last ?? first;
        return this with
        {
            First = first with { Row = first.Row is null ? null : area.Top, Column = first.Column is null ? null : area.Left },
            Last = Last is null && area.CellCount == 1
                ? null
                : last with { Row = last.Row is null ? null : area.Bottom, Column = last.Column is null ? null : area.Right },
        };
    }

    /// <summary>Moves the relative parts, as copying a formula does. Returns null when it leaves the sheet.</summary>
    public FormulaReference? Shift(int rows, int columns)
    {
        var first = Shift(First, rows, columns);
        var last = Shift(Last, rows, columns);
        return IsOnSheet(first) && IsOnSheet(last) ? this with { First = first, Last = last } : null;
    }

    private static ReferencePoint? Shift(ReferencePoint? point, int rows, int columns) =>
        point is not { } value
            ? null
            : value with
            {
                Row = value.RowAbsolute ? value.Row : value.Row + rows,
                Column = value.ColumnAbsolute ? value.Column : value.Column + columns,
            };

    private static bool IsOnSheet(ReferencePoint? point) =>
        point is not { } value
        || (value.Row is null or (>= 1 and <= CellArea.MaxRow)
            && value.Column is null or (>= 1 and <= CellArea.MaxColumn));
}
