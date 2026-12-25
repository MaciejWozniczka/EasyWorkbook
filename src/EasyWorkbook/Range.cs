using System.Collections;
using EasyWorkbook.Addressing;
using EasyWorkbook.Formulas;

namespace EasyWorkbook;

/// <summary>
/// A cell, a block of cells or several blocks on one worksheet. The range stores addresses only, so it always
/// shows the current contents of the sheet.
/// </summary>
public sealed partial class Range : IEnumerable<Range>
{
    private readonly RangeUnit _unit;

    internal Range(Worksheet worksheet, CellArea[] areas, RangeUnit unit = RangeUnit.Cells)
    {
        Worksheet = worksheet;
        CellAreas = areas;
        _unit = unit;
    }

    /// <summary>What the range counts and enumerates: <c>Rows</c> and <c>Columns</c> return whole lines.</summary>
    internal enum RangeUnit
    {
        Cells,
        Rows,
        Columns,
    }

    /// <summary>The application that holds the workbook.</summary>
    public Application Application => Worksheet.Application;

    /// <summary>The worksheet that contains the range.</summary>
    public Worksheet Worksheet { get; }

    /// <summary>Number of the first row.</summary>
    public int Row => FirstArea.Top;

    /// <summary>Number of the first column.</summary>
    public int Column => FirstArea.Left;

    /// <summary>Number of cells; for <see cref="Rows"/> and <see cref="Columns"/>, the number of rows or columns.</summary>
    /// <exception cref="OverflowException">There are too many cells; use <see cref="CountLarge"/>.</exception>
    public int Count => checked((int)CountLarge);

    /// <summary>Same as <see cref="Count"/>, for ranges of any size.</summary>
    public long CountLarge => _unit switch
    {
        RangeUnit.Rows => FirstArea.RowCount,
        RangeUnit.Columns => FirstArea.ColumnCount,
        _ => CellAreas.Sum(area => area.CellCount),
    };

    /// <summary>Absolute address in A1 notation, for example <c>$A$1:$C$10</c>.</summary>
    public string Address => GetAddress();

    /// <summary>The range as single cells.</summary>
    public Range Cells => new(Worksheet, CellAreas);

    /// <summary>The rows of the range.</summary>
    public Range Rows => new(Worksheet, CellAreas, RangeUnit.Rows);

    /// <summary>The columns of the range.</summary>
    public Range Columns => new(Worksheet, CellAreas, RangeUnit.Columns);

    /// <summary>The separate blocks of the range.</summary>
    public Areas Areas => new(this);

    /// <summary>Entire worksheet rows that contain the range.</summary>
    public Range EntireRow => new(
        Worksheet,
        AreaList.JoinLines(Array.ConvertAll(CellAreas, area => area with { Left = 1, Right = CellArea.MaxColumn }), areRows: true),
        RangeUnit.Rows);

    /// <summary>Entire worksheet columns that contain the range.</summary>
    public Range EntireColumn => new(
        Worksheet,
        AreaList.JoinLines(Array.ConvertAll(CellAreas, area => area with { Top = 1, Bottom = CellArea.MaxRow }), areRows: false),
        RangeUnit.Columns);

    /// <summary>Moves the range: <c>Offset[1, 0]</c> is one row below.</summary>
    public RangeOffset Offset => new(this);

    /// <summary>Changes the size: <c>Resize[10, 2]</c> has ten rows and two columns.</summary>
    public RangeResize Resize => new(this);

    /// <summary>Finds the edge of the data: <c>End[XlDirection.xlUp]</c>.</summary>
    public RangeEnd End => new(this);

    /// <summary>The block of data around the range, bounded by empty rows and columns.</summary>
    public Range CurrentRegion
    {
        get
        {
            var region = CellArea.Cell(Row, Column);
            while (true)
            {
                var around = new CellArea(
                    Math.Max(1, region.Top - 1), Math.Max(1, region.Left - 1),
                    Math.Min(CellArea.MaxRow, region.Bottom + 1), Math.Min(CellArea.MaxColumn, region.Right + 1));
                var next = new CellArea(
                    HasContent(around with { Bottom = around.Top }) ? around.Top : region.Top,
                    HasContent(around with { Right = around.Left }) ? around.Left : region.Left,
                    HasContent(around with { Top = around.Bottom }) ? around.Bottom : region.Bottom,
                    HasContent(around with { Left = around.Right }) ? around.Right : region.Right);
                if (next == region)
                {
                    return new Range(Worksheet, [region]);
                }

                region = next;
            }

            bool HasContent(CellArea edge) => Worksheet.Data.HasContent(edge);
        }
    }

    internal CellArea[] CellAreas { get; }

    internal CellArea FirstArea => CellAreas[0];

    /// <summary>Address with the sheet name, as used in formulas.</summary>
    internal string QualifiedAddress
    {
        get
        {
            var sheet = SheetName.Quote(Worksheet.Name);
            return string.Join(',', CellAreas.Select(area => $"{sheet}!{A1.Format(area, true, true)}"));
        }
    }

    /// <summary>
    /// Returns an item counting from 1: a cell (row by row), or a row or column for <see cref="Rows"/> and
    /// <see cref="Columns"/>. The index may go past the end of the range, as in VBA.
    /// </summary>
    /// <param name="Index">Position from 1.</param>
    public Range this[int Index]
    {
        get
        {
            var area = FirstArea;
            var offset = Index - 1L;
            if (_unit == RangeUnit.Rows)
            {
                return new Range(Worksheet, [CellArea.FromCorners(area.Top + offset, area.Left, area.Top + offset, area.Right)], _unit);
            }

            if (_unit == RangeUnit.Columns)
            {
                return new Range(Worksheet, [CellArea.FromCorners(area.Top, area.Left + offset, area.Bottom, area.Left + offset)], _unit);
            }

            ArgumentOutOfRangeException.ThrowIfLessThan(Index, 1);
            return CellAt(offset / area.ColumnCount, offset % area.ColumnCount);
        }
    }

    /// <summary>Returns a cell by its row and column within the range, counting from 1.</summary>
    /// <param name="RowIndex">Row within the range.</param>
    /// <param name="ColumnIndex">Column within the range.</param>
    public Range this[int RowIndex, int ColumnIndex] => CellAt(RowIndex - 1L, ColumnIndex - 1L);

    /// <summary>Returns a cell by its row and column letter within the range.</summary>
    /// <param name="RowIndex">Row within the range.</param>
    /// <param name="ColumnIndex">Column letter, for example <c>"B"</c>.</param>
    public Range this[int RowIndex, string ColumnIndex] => this[RowIndex, A1.ParseColumn(ColumnIndex)];

    /// <summary>
    /// Returns part of the range by address relative to its first cell. For <see cref="Rows"/> use <c>"2:4"</c>
    /// and for <see cref="Columns"/> <c>"B"</c> or <c>"B:D"</c>.
    /// </summary>
    /// <param name="Address">Relative address.</param>
    public Range this[string Address]
    {
        get
        {
            ArgumentException.ThrowIfNullOrWhiteSpace(Address);
            var isLine = _unit != RangeUnit.Cells && !Address.Contains(':');
            var part = A1.Parse(isLine ? $"{Address}:{Address}" : Address);
            var area = FirstArea;
            var (top, bottom) = part.IsEntireColumns ? (area.Top, area.Bottom) : (area.Top + part.Top - 1, area.Top + part.Bottom - 1);
            var (left, right) = part.IsEntireRows ? (area.Left, area.Right) : (area.Left + part.Left - 1, area.Left + part.Right - 1);
            return new Range(Worksheet, [CellArea.FromCorners(top, left, bottom, right)], _unit);
        }
    }

    /// <summary>Returns the address in the chosen form.</summary>
    /// <param name="RowAbsolute">Adds <c>$</c> before row numbers.</param>
    /// <param name="ColumnAbsolute">Adds <c>$</c> before column letters.</param>
    /// <param name="ReferenceStyle">A1 or R1C1 notation.</param>
    /// <param name="External">Adds the workbook and sheet name.</param>
    public string GetAddress(
        bool RowAbsolute = true,
        bool ColumnAbsolute = true,
        XlReferenceStyle ReferenceStyle = XlReferenceStyle.xlA1,
        bool External = false)
    {
        var addresses = CellAreas.Select(area => A1.Format(area, RowAbsolute, ColumnAbsolute));
        if (ReferenceStyle == XlReferenceStyle.xlR1C1)
        {
            addresses = addresses.Select(address => FormulaText.ToR1C1(address, 1, 1));
        }

        var text = string.Join(',', addresses);
        return External ? $"'[{Worksheet.Workbook.Name}]{Worksheet.Name.Replace("'", "''")}'!{text}" : text;
    }

    /// <summary>Makes the worksheet active and selects this range in it.</summary>
    public void Select()
    {
        Worksheet.Activate();
        Worksheet.SetSelection(this, this);
    }

    /// <summary>Makes the first cell active. A selection that contains the cell stays.</summary>
    public void Activate()
    {
        var selection = Worksheet.Selection;
        Worksheet.Activate();
        Worksheet.SetSelection(selection.CellAreas.Any(area => area.Contains(Row, Column)) ? selection : this, this);
    }

    /// <summary>Enumerates cells, or rows or columns for <see cref="Rows"/> and <see cref="Columns"/>.</summary>
    public IEnumerator<Range> GetEnumerator()
    {
        foreach (var area in CellAreas)
        {
            var block = new Range(Worksheet, [area], _unit);
            for (var index = 1; index <= block.CountLarge; index++)
            {
                yield return block[index];
            }
        }
    }

    IEnumerator IEnumerable.GetEnumerator() => GetEnumerator();

    /// <summary>Returns the address with the sheet name.</summary>
    public override string ToString() => QualifiedAddress;

    private Range CellAt(long rowOffset, long columnOffset)
    {
        var (row, column) = (FirstArea.Top + rowOffset, FirstArea.Left + columnOffset);
        return new Range(Worksheet, [CellArea.FromCorners(row, column, row, column)]);
    }
}
