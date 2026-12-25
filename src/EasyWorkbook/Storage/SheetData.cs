using EasyWorkbook.Addressing;
using EasyWorkbook.Formulas;

namespace EasyWorkbook.Storage;

internal sealed class RowData
{
    public SortedList<int, Cell> Cells { get; } = [];

    public uint? Style { get; set; }

    public double? Height { get; set; }

    /// <summary>True when the height was set by the user; otherwise it is only what Excel last measured.</summary>
    public bool IsCustomHeight { get; set; }

    public bool Hidden { get; set; }

    public byte OutlineLevel { get; set; }

    public bool Collapsed { get; set; }

    public bool HasProperties => Style is not null || Height is not null || Hidden || OutlineLevel > 0 || Collapsed;

    public void CopyPropertiesFrom(RowData other)
    {
        Style = other.Style;
        Height = other.Height;
        IsCustomHeight = other.IsCustomHeight;
        Hidden = other.Hidden;
        OutlineLevel = other.OutlineLevel;
        Collapsed = other.Collapsed;
    }
}

/// <summary>Sparse storage of the cells and rows of one worksheet.</summary>
internal sealed class SheetData
{
    private SortedList<int, RowData> _rows = [];

    public IEnumerable<KeyValuePair<int, RowData>> Rows => _rows;

    public Cell? Find(int row, int column) =>
        _rows.TryGetValue(row, out var data) && data.Cells.TryGetValue(column, out var cell) ? cell : null;

    public RowData? FindRow(int row) => _rows.GetValueOrDefault(row);

    public RowData GetOrAddRow(int row)
    {
        if (!_rows.TryGetValue(row, out var data))
        {
            data = new RowData();
            _rows.Add(row, data);
        }

        return data;
    }

    /// <summary>Returns the cell, creating it with the format of its row when it does not exist yet.</summary>
    public Cell GetOrAdd(int row, int column, Func<int, uint> columnStyle)
    {
        var data = GetOrAddRow(row);
        if (!data.Cells.TryGetValue(column, out var cell))
        {
            cell = new Cell { Style = data.Style ?? columnStyle(column) };
            data.Cells.Add(column, cell);
        }

        return cell;
    }

    public void Set(int row, int column, Cell cell) => GetOrAddRow(row).Cells[column] = cell;

    public IEnumerable<KeyValuePair<int, RowData>> RowsIn(int top, int bottom) => Between(_rows, top, bottom);

    /// <summary>Existing cells of the area, row by row.</summary>
    public IEnumerable<(int Row, int Column, Cell Cell)> CellsIn(CellArea area)
    {
        foreach (var (row, data) in RowsIn(area.Top, area.Bottom))
        {
            foreach (var (column, cell) in Between(data.Cells, area.Left, area.Right))
            {
                yield return (row, column, cell);
            }
        }
    }

    /// <summary>Rows with contents in the column, walking from the given one down (1) or up (-1).</summary>
    public IEnumerable<int> OccupiedRows(int column, int from, int step) => Walk(_rows, from, step)
        .Where(item => item.Value.Cells.TryGetValue(column, out var cell) && !cell.IsEmpty)
        .Select(item => item.Key);

    /// <summary>Columns with contents in the row, walking from the given one right (1) or left (-1).</summary>
    public IEnumerable<int> OccupiedColumns(int row, int from, int step) => FindRow(row) is { } data
        ? Walk(data.Cells, from, step).Where(item => !item.Value.IsEmpty).Select(item => item.Key)
        : [];

    public bool HasContent(CellArea area) => CellsIn(area).Any(item => !item.Cell.IsEmpty);

    /// <summary>Removes the cells of the area, including their formats.</summary>
    public void Remove(CellArea area)
    {
        foreach (var (_, data) in RowsIn(area.Top, area.Bottom))
        {
            var cells = data.Cells;
            var index = LowerBound(cells.Keys, area.Left);
            while (index < cells.Count && cells.Keys[index] <= area.Right)
            {
                cells.RemoveAt(index);
            }
        }
    }

    /// <summary>The smallest area holding every cell and formatted row, or null for an empty sheet.</summary>
    public CellArea? Bounds()
    {
        CellArea? bounds = null;
        foreach (var (row, data) in _rows)
        {
            if (data.Cells.Count == 0)
            {
                continue;
            }

            var line = new CellArea(row, data.Cells.Keys[0], row, data.Cells.Keys[^1]);
            bounds = bounds?.Union(line) ?? line;
        }

        return bounds;
    }

    public void Apply(StructuralEdit edit)
    {
        if (edit is { AlongRows: true, IsEntire: true })
        {
            _rows = Move(_rows, edit);
            return;
        }

        if (!edit.AlongRows)
        {
            foreach (var (_, data) in RowsIn(edit.BandStart, edit.BandEnd))
            {
                var moved = Move(data.Cells, edit);
                data.Cells.Clear();
                foreach (var (column, cell) in moved)
                {
                    data.Cells.Add(column, cell);
                }
            }

            return;
        }

        var affected = new CellArea(edit.Start, edit.BandStart, CellArea.MaxRow, edit.BandEnd);
        var cells = CellsIn(affected).ToList();
        Remove(affected);
        foreach (var (row, column, cell) in cells)
        {
            if (edit.Apply(row, row) is { } target)
            {
                Set(target.Low, column, cell);
            }
        }
    }

    /// <summary>First key in the list that is not less than <paramref name="value"/>.</summary>
    public static int LowerBound(IList<int> keys, int value)
    {
        var (low, high) = (0, keys.Count);
        while (low < high)
        {
            var middle = (low + high) / 2;
            if (keys[middle] < value)
            {
                low = middle + 1;
            }
            else
            {
                high = middle;
            }
        }

        return low;
    }

    private static SortedList<int, T> Move<T>(SortedList<int, T> items, StructuralEdit edit)
    {
        var result = new SortedList<int, T>(items.Count);
        foreach (var (key, item) in items)
        {
            if (edit.Apply(key, key) is { } target)
            {
                result.Add(target.Low, item);
            }
        }

        return result;
    }

    private static IEnumerable<KeyValuePair<int, T>> Walk<T>(SortedList<int, T> items, int from, int step)
    {
        for (var index = step > 0 ? LowerBound(items.Keys, from) : LowerBound(items.Keys, from + 1) - 1;
            index >= 0 && index < items.Count;
            index += step)
        {
            yield return new KeyValuePair<int, T>(items.Keys[index], items.Values[index]);
        }
    }

    private static IEnumerable<KeyValuePair<int, T>> Between<T>(SortedList<int, T> items, int low, int high)
    {
        for (var index = LowerBound(items.Keys, low); index < items.Count && items.Keys[index] <= high; index++)
        {
            yield return new KeyValuePair<int, T>(items.Keys[index], items.Values[index]);
        }
    }
}
