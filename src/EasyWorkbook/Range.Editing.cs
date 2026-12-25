using EasyWorkbook.Addressing;
using EasyWorkbook.Formulas;
using EasyWorkbook.Storage;

namespace EasyWorkbook;

public sealed partial class Range
{
    /// <summary>Rules for data entered by users.</summary>
    public Validation Validation => new(this);

    /// <summary>Links in the cells.</summary>
    public Hyperlinks Hyperlinks => new(this);

    /// <summary>Comment of the first cell, or null.</summary>
    public Comment? Comment => Worksheet.Comments.Find(Row, Column);

    /// <summary>Adds a comment to the first cell. The cell must not have one.</summary>
    /// <param name="Text">Text of the comment.</param>
    public Comment AddComment(string Text = "")
    {
        if (Comment is not null)
        {
            throw new InvalidOperationException($"{Address} already has a comment. Change its Text or delete it first.");
        }

        return Worksheet.Comments.Add(Row, Column, Text);
    }

    /// <summary>Removes comments from the cells.</summary>
    public void ClearComments()
    {
        foreach (var comment in Worksheet.Comments.Where(item => CellAreas.Any(area => area.Contains(item.Position.Row, item.Position.Column))).ToList())
        {
            comment.Delete();
        }
    }

    /// <summary>
    /// Removes contents, formats, conditional formats, data validation, comments, links and pivot tables that lie entirely in the
    /// range.
    /// </summary>
    public void Clear()
    {
        CellAreas.ToList().ForEach(Worksheet.PivotTables.DeleteIn);
        ClearContents();
        ClearFormats();
        ClearComments();
        Validation.Delete();
        Hyperlinks.Delete();
    }

    /// <summary>Removes formats, also conditional ones, splits merged cells and keeps contents.</summary>
    public void ClearFormats()
    {
        UnMerge();
        FormatConditions.Delete();
        foreach (var area in CellAreas)
        {
            if (area.IsEntireRows)
            {
                foreach (var (_, data) in Worksheet.Data.RowsIn(area.Top, area.Bottom))
                {
                    data.Style = null;
                }
            }

            if (area.IsEntireColumns)
            {
                Worksheet.ColumnStore.Update(area.Left, area.Right, column => column.Style = null);
            }

            foreach (var (row, column, cell) in Worksheet.Data.CellsIn(area).ToList())
            {
                cell.Style = 0;
                cell.Value = cell.PlainValue;
                if (cell.IsEmpty)
                {
                    Worksheet.Data.Remove(CellArea.Cell(row, column));
                }
            }
        }

        Worksheet.Workbook.Saved = false;
    }

    /// <summary>
    /// Copies the range. Relative references in formulas are adjusted. A target larger than the source by a whole
    /// multiple is filled with repeated copies. Several areas that line up, such as the visible cells of a filtered
    /// list, are pasted without gaps between them.
    /// </summary>
    /// <param name="Destination">Top left cell of the target, on any open workbook. When omitted, the range waits
    /// for <see cref="PasteSpecial"/>, which copies its contents as they are at that moment.</param>
    public void Copy(Range? Destination = null)
    {
        if (Destination is null)
        {
            _ = Grid();
            Application.Clipboard = this;
            return;
        }

        PasteFrom(this, Destination, XlPasteType.xlPasteAll, transpose: false);
    }

    /// <summary>Pastes the range copied with <see cref="Copy"/>.</summary>
    /// <param name="Paste">What to paste.</param>
    /// <param name="Transpose">Swaps rows and columns.</param>
    public void PasteSpecial(XlPasteType Paste = XlPasteType.xlPasteAll, bool Transpose = false)
    {
        var source = Application.Clipboard
            ?? throw new InvalidOperationException("Nothing was copied. Call Range.Copy first.");
        PasteFrom(source, this, Paste, Transpose);
    }

    /// <summary>Moves the range within its workbook. References to the moved cells follow them; comments and links do not.</summary>
    /// <param name="Destination">Top left cell of the target.</param>
    public void Cut(Range Destination)
    {
        ArgumentNullException.ThrowIfNull(Destination);
        RequireSingleArea();
        if (Destination.Worksheet.Workbook != Worksheet.Workbook)
        {
            throw new ArgumentException("Cells can be moved only within one workbook. Use Copy and Clear instead.");
        }

        CellMover.Move(Worksheet, FirstArea, Destination.Worksheet, Destination.Row, Destination.Column);
    }

    /// <summary>Copies the first row of the range to the rows below it.</summary>
    public void FillDown()
    {
        RequireSingleArea();
        if (FirstArea.RowCount > 1)
        {
            Resize[1].Copy(Offset[1].Resize[FirstArea.RowCount - 1]);
        }
    }

    /// <summary>Copies the first column of the range to the columns on its right.</summary>
    public void FillRight()
    {
        RequireSingleArea();
        if (FirstArea.ColumnCount > 1)
        {
            Resize[null, 1].Copy(Offset[0, 1].Resize[null, FirstArea.ColumnCount - 1]);
        }
    }

    /// <summary>
    /// Inserts empty cells the size of the range and moves existing cells away. The new cells take their format
    /// from the cells above or to the left. A range waiting after <see cref="Copy"/> is not pasted.
    /// </summary>
    /// <param name="Shift">Where cells move. When omitted, entire rows move down, entire columns move right, and other
    /// ranges move down when they are at least as wide as they are tall.</param>
    public void Insert(XlInsertShiftDirection? Shift = null)
    {
        RequireSingleArea();
        var area = FirstArea;
        var isDown = Shift is null
            ? area.IsEntireRows || (!area.IsEntireColumns && area.ColumnCount >= area.RowCount)
            : Shift == XlInsertShiftDirection.xlShiftDown;
        var edge = isDown
            ? area with { Top = CellArea.MaxRow - area.RowCount + 1, Bottom = CellArea.MaxRow }
            : area with { Left = CellArea.MaxColumn - area.ColumnCount + 1, Right = CellArea.MaxColumn };
        if (Worksheet.Data.HasContent(edge))
        {
            throw new InvalidOperationException("Inserting would push cells with data off the worksheet.");
        }

        Worksheet.Apply(StructuralEdit.Create(area, isDown, isInsert: true));
        CopyFormatFromNeighbour(area, isDown);
    }

    /// <summary>Deletes the cells and closes the gap. References to them become #REF!.</summary>
    /// <param name="Shift">Where cells move. When omitted, entire rows move up, entire columns move left, and other
    /// ranges move up when they are at least as wide as they are tall.</param>
    public void Delete(XlDeleteShiftDirection? Shift = null)
    {
        // Bottom-up and right to left, so deleting one area does not move the ones still to be deleted.
        Worksheet.Apply(CellAreas.OrderByDescending(area => area.Top).ThenByDescending(area => area.Left).Select(area =>
        {
            var isUp = Shift is null
                ? area.IsEntireRows || (!area.IsEntireColumns && area.ColumnCount >= area.RowCount)
                : Shift == XlDeleteShiftDirection.xlShiftUp;
            return StructuralEdit.Create(area, isUp, isInsert: false);
        }).ToArray());
    }

    /// <summary>Sorts the rows of the range. Text is compared without case and empty cells go last.</summary>
    /// <param name="Key1">A cell in the first sort column.</param>
    /// <param name="Order1">Order of the first column.</param>
    /// <param name="Key2">A cell in the second sort column.</param>
    /// <param name="Order2">Order of the second column.</param>
    /// <param name="Key3">A cell in the third sort column.</param>
    /// <param name="Order3">Order of the third column.</param>
    /// <param name="Header">Tells whether the first row is a header that stays in place.</param>
    /// <param name="MatchCase">When true, text is compared with case.</param>
    public void Sort(
        Range Key1,
        XlSortOrder Order1 = XlSortOrder.xlAscending,
        Range? Key2 = null,
        XlSortOrder Order2 = XlSortOrder.xlAscending,
        Range? Key3 = null,
        XlSortOrder Order3 = XlSortOrder.xlAscending,
        XlYesNoGuess Header = XlYesNoGuess.xlNo,
        bool MatchCase = false)
    {
        ArgumentNullException.ThrowIfNull(Key1);
        RequireSingleArea();
        var keys = new[] { (Key: Key1, Order1), (Key: Key2, Order2), (Key: Key3, Order3) }
            .Where(item => item.Key is not null)
            .Select(item => new SortKey(item.Key!.Column, item.Item2 == XlSortOrder.xlDescending))
            .ToList();
        if (keys.Exists(key => key.Column < FirstArea.Left || key.Column > FirstArea.Right))
        {
            throw new ArgumentException("Sort keys must be columns of the sorted range.");
        }

        RowSorter.Sort(Worksheet, FirstArea, keys, Header, MatchCase);
    }

    private static void PasteFrom(Range source, Range destination, XlPasteType type, bool transpose)
    {
        var (rowSpans, columnSpans) = source.Grid();
        var blocks = new List<(CellBlock Block, int Row, int Column)>();
        var (height, width) = (0, 0);
        foreach (var (top, bottom) in rowSpans)
        {
            width = 0;
            foreach (var (left, right) in columnSpans)
            {
                blocks.Add((new CellBlock(source.Worksheet, new CellArea(top, left, bottom, right)), height, width));
                width += right - left + 1;
            }

            height += bottom - top + 1;
        }

        var (rows, columns) = transpose ? (width, height) : (height, width);
        foreach (var area in destination.CellAreas)
        {
            var isMultiple = area.RowCount % rows == 0 && area.ColumnCount % columns == 0;
            var (bottom, right) = isMultiple ? (area.Bottom, area.Right) : (area.Top, area.Left);
            for (var top = area.Top; top <= bottom; top += rows)
            {
                for (var left = area.Left; left <= right; left += columns)
                {
                    foreach (var (block, row, column) in blocks)
                    {
                        var (down, across) = transpose ? (column, row) : (row, column);
                        block.Paste(destination.Worksheet, top + down, left + across, type, transpose);
                    }
                }
            }
        }

        destination.Worksheet.Workbook.MarkChanged();
    }

    /// <summary>The rows and columns of areas that line up like cells of a table.</summary>
    private (List<(int First, int Last)> Rows, List<(int First, int Last)> Columns) Grid()
    {
        var rows = CellAreas.Select(area => (area.Top, area.Bottom)).Distinct().Order().ToList();
        var columns = CellAreas.Select(area => (area.Left, area.Right)).Distinct().Order().ToList();
        return (long)rows.Count * columns.Count == CellAreas.Distinct().LongCount() && AreSeparate(rows) && AreSeparate(columns)
            ? (rows, columns)
            : throw new InvalidOperationException("Only areas with the same rows or the same columns can be copied together.");

        static bool AreSeparate(List<(int First, int Last)> spans) =>
            spans.Zip(spans.Skip(1)).All(pair => pair.First.Last < pair.Second.First);
    }

    private void CopyFormatFromNeighbour(CellArea area, bool isDown)
    {
        if ((isDown ? area.Top : area.Left) == 1)
        {
            return;
        }

        var neighbour = isDown
            ? area with { Top = area.Top - 1, Bottom = area.Top - 1 }
            : area with { Left = area.Left - 1, Right = area.Left - 1 };
        if (!isDown && area.IsEntireColumns && Worksheet.ColumnStore.Find(neighbour.Left) is { } source)
        {
            Worksheet.ColumnStore.Update(area.Left, area.Right, column =>
            {
                column.Style = source.Style?.Value;
                column.Width = source.Width?.Value;
                column.CustomWidth = source.CustomWidth?.Value;
            });
        }

        foreach (var (row, column, cell) in Worksheet.Data.CellsIn(neighbour).Where(item => item.Cell.Style != 0).ToList())
        {
            for (var offset = 1; offset <= (isDown ? area.RowCount : area.ColumnCount); offset++)
            {
                Worksheet.Data.Set(isDown ? row + offset : row, isDown ? column : column + offset, new Cell { Style = cell.Style });
            }
        }

        if (isDown && area.IsEntireRows && Worksheet.Data.FindRow(neighbour.Top)?.Style is { } style)
        {
            for (var row = area.Top; row <= area.Bottom; row++)
            {
                Worksheet.Data.GetOrAddRow(row).Style = style;
            }
        }
    }
}
