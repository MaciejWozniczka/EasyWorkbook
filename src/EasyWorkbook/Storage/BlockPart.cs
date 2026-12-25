using EasyWorkbook.Addressing;

namespace EasyWorkbook.Storage;

/// <summary>One of the areas copied together, and its place in the block they make, counted from 0.</summary>
internal readonly record struct BlockPart(CellArea Area, int Row = 0, int Column = 0)
{
    /// <summary>Part of the given cells that belongs here, counted from the first cell of the block as A1.</summary>
    public CellArea? Locate(CellArea cells) => cells.Intersect(Area)?.Offset(Row + 1 - Area.Top, Column + 1 - Area.Left);

    /// <summary>Divides an area into copies of the block, from top to bottom.</summary>
    public static IEnumerable<CellArea> Tiles(CellArea block, CellArea area, bool transpose)
    {
        var (rows, columns) = transpose ? (block.ColumnCount, block.RowCount) : (block.RowCount, block.ColumnCount);
        for (var top = area.Top; top <= area.Bottom; top += rows)
        {
            for (var left = area.Left; left <= area.Right; left += columns)
            {
                yield return new CellArea(top, left, top + rows - 1, left + columns - 1);
            }
        }
    }

    /// <summary>The area taken by the whole block, with its first cell in A1.</summary>
    public static CellArea Bounds(IReadOnlyList<BlockPart> parts) => parts.Select(part => part.Locate(part.Area)!.Value).Aggregate((all, area) => all.Union(area));
}
