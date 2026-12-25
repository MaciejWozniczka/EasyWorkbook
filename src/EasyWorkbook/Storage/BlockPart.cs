using EasyWorkbook.Addressing;

namespace EasyWorkbook.Storage;

/// <summary>One of the areas copied together, and its place in the block they make, counted from 0.</summary>
internal readonly record struct BlockPart(CellArea Area, int Row = 0, int Column = 0)
{
    /// <summary>Part of the given cells that belongs here, counted from the first cell of the block as A1.</summary>
    public CellArea? Locate(CellArea cells) => cells.Intersect(Area)?.Offset(Row + 1 - Area.Top, Column + 1 - Area.Left);

    /// <summary>The area taken by the whole block, with its first cell in A1.</summary>
    public static CellArea Bounds(IReadOnlyList<BlockPart> parts) => parts.Select(part => part.Locate(part.Area)!.Value).Aggregate((all, area) => all.Union(area));
}
