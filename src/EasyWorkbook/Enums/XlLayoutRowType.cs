namespace EasyWorkbook;

/// <summary>Layout of row fields in a pivot table.</summary>
public enum XlLayoutRowType
{
    /// <summary>All row fields share one column.</summary>
    xlCompactRow = 0,

    /// <summary>Each row field has its own column and starts in the row of its first detail.</summary>
    xlTabularRow = 1,

    /// <summary>Each row field has its own column and starts in its own row.</summary>
    xlOutlineRow = 2,
}
