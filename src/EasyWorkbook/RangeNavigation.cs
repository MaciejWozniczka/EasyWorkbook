using EasyWorkbook.Addressing;

namespace EasyWorkbook;

/// <summary>Result of <see cref="Range.Offset"/>; takes the distance in square brackets.</summary>
public readonly struct RangeOffset
{
    private readonly Range _range;

    internal RangeOffset(Range range) => _range = range;

    /// <summary>Returns the range moved by the given number of rows and columns.</summary>
    /// <param name="RowOffset">Rows down; negative values go up.</param>
    /// <param name="ColumnOffset">Columns to the right; negative values go left.</param>
    public Range this[int RowOffset = 0, int ColumnOffset = 0] =>
        new(_range.Worksheet, Array.ConvertAll(_range.CellAreas, area => area.Offset(RowOffset, ColumnOffset)));
}

/// <summary>Result of <see cref="Range.Resize"/>; takes the new size in square brackets.</summary>
public readonly struct RangeResize
{
    private readonly Range _range;

    internal RangeResize(Range range) => _range = range;

    /// <summary>Returns a range with the same top left cell and a new size.</summary>
    /// <param name="RowSize">Number of rows; when omitted, unchanged.</param>
    /// <param name="ColumnSize">Number of columns; when omitted, unchanged.</param>
    public Range this[int? RowSize = null, int? ColumnSize = null]
    {
        get
        {
            var area = _range.FirstArea;
            var rows = RowSize ?? area.RowCount;
            var columns = ColumnSize ?? area.ColumnCount;
            ArgumentOutOfRangeException.ThrowIfLessThan(rows, 1, nameof(RowSize));
            ArgumentOutOfRangeException.ThrowIfLessThan(columns, 1, nameof(ColumnSize));
            return new Range(_range.Worksheet,
                [CellArea.FromCorners(area.Top, area.Left, (long)area.Top + rows - 1, (long)area.Left + columns - 1)]);
        }
    }
}

/// <summary>Result of <see cref="Range.End"/>; takes the direction in square brackets.</summary>
public readonly struct RangeEnd
{
    private readonly Range _range;

    internal RangeEnd(Range range) => _range = range;

    /// <summary>Returns the last cell of the block, as Ctrl and an arrow key do.</summary>
    /// <param name="Direction">Direction to move.</param>
    public Range this[XlDirection Direction]
    {
        get
        {
            var data = _range.Worksheet.Data;
            var (row, column) = (_range.Row, _range.Column);
            var isVertical = Direction is XlDirection.xlUp or XlDirection.xlDown;
            var step = Direction is XlDirection.xlDown or XlDirection.xlToRight ? 1 : -1;
            var limit = step < 0 ? 1 : isVertical ? CellArea.MaxRow : CellArea.MaxColumn;
            var position = isVertical ? row : column;

            var occupied = (isVertical
                    ? data.CellsIn(new CellArea(1, column, CellArea.MaxRow, column)).Where(item => !item.Cell.IsEmpty).Select(item => item.Row)
                    : data.CellsIn(new CellArea(row, 1, row, CellArea.MaxColumn)).Where(item => !item.Cell.IsEmpty).Select(item => item.Column))
                .Where(item => step > 0 ? item >= position : item <= position);
            var target = Find(step > 0 ? occupied : occupied.Reverse(), position, step, limit);
            return new Range(_range.Worksheet, [isVertical ? CellArea.Cell(target, column) : CellArea.Cell(row, target)]);
        }
    }

    /// <summary>Walks the occupied positions, nearest first.</summary>
    private static int Find(IEnumerable<int> occupied, int start, int step, int limit)
    {
        var last = start;
        var isInBlock = false;
        foreach (var position in occupied)
        {
            if (position == start)
            {
                isInBlock = true;
            }
            else if (position == last + step && isInBlock)
            {
                last = position;
            }
            else
            {
                // Beyond a gap: stop at the end of the block, or jump when the start was already its end.
                return last != start ? last : position;
            }
        }

        return last != start ? last : limit;
    }
}
