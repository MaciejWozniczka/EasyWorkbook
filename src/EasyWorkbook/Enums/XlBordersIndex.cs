namespace EasyWorkbook;

/// <summary>Selects a border of a range.</summary>
public enum XlBordersIndex
{
    /// <summary>From the top left to the bottom right corner of each cell.</summary>
    xlDiagonalDown = 5,

    /// <summary>From the bottom left to the top right corner of each cell.</summary>
    xlDiagonalUp = 6,

    /// <summary>Left edge of the range.</summary>
    xlEdgeLeft = 7,

    /// <summary>Top edge of the range.</summary>
    xlEdgeTop = 8,

    /// <summary>Bottom edge of the range.</summary>
    xlEdgeBottom = 9,

    /// <summary>Right edge of the range.</summary>
    xlEdgeRight = 10,

    /// <summary>Vertical lines between cells.</summary>
    xlInsideVertical = 11,

    /// <summary>Horizontal lines between cells.</summary>
    xlInsideHorizontal = 12,
}
