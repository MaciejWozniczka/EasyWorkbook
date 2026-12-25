namespace EasyWorkbook.Addressing;

/// <summary>A rectangle of cells with 1-based, inclusive bounds.</summary>
internal readonly record struct CellArea(int Top, int Left, int Bottom, int Right)
{
    public const int MaxRow = 1_048_576;
    public const int MaxColumn = 16_384;

    public static CellArea Sheet { get; } = new(1, 1, MaxRow, MaxColumn);

    public int RowCount => Bottom - Top + 1;

    public int ColumnCount => Right - Left + 1;

    public long CellCount => (long)RowCount * ColumnCount;

    public bool IsEntireRows => Left == 1 && Right == MaxColumn;

    public bool IsEntireColumns => Top == 1 && Bottom == MaxRow;

    public static CellArea Cell(int row, int column) => new(row, column, row, column);

    /// <summary>Creates an area from two corners in any order and checks that it fits on a sheet.</summary>
    public static CellArea FromCorners(long row1, long column1, long row2, long column2)
    {
        var (top, bottom) = row1 <= row2 ? (row1, row2) : (row2, row1);
        var (left, right) = column1 <= column2 ? (column1, column2) : (column2, column1);

        if (top < 1 || left < 1 || bottom > MaxRow || right > MaxColumn)
        {
            throw new ArgumentOutOfRangeException(
                null, $"Rows {top}-{bottom}, columns {left}-{right} are outside the worksheet.");
        }

        return new CellArea((int)top, (int)left, (int)bottom, (int)right);
    }

    public bool Contains(int row, int column) =>
        row >= Top && row <= Bottom && column >= Left && column <= Right;

    public bool Contains(CellArea other) =>
        other.Top >= Top && other.Bottom <= Bottom && other.Left >= Left && other.Right <= Right;

    public CellArea? Intersect(CellArea other)
    {
        var result = new CellArea(
            Math.Max(Top, other.Top), Math.Max(Left, other.Left),
            Math.Min(Bottom, other.Bottom), Math.Min(Right, other.Right));

        return result.Top <= result.Bottom && result.Left <= result.Right ? result : null;
    }

    public CellArea Union(CellArea other) => new(
        Math.Min(Top, other.Top), Math.Min(Left, other.Left),
        Math.Max(Bottom, other.Bottom), Math.Max(Right, other.Right));

    public CellArea Offset(long rows, long columns) =>
        FromCorners(Top + rows, Left + columns, Bottom + rows, Right + columns);

    /// <summary>Relative A1 text as used in file attributes, for example <c>B2:C5</c>.</summary>
    public override string ToString() => A1.Format(this, rowAbsolute: false, columnAbsolute: false);
}
