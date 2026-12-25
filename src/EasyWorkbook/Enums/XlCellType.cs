namespace EasyWorkbook;

/// <summary>Cells found by Range.SpecialCells.</summary>
public enum XlCellType
{
    /// <summary>Cells with values that are not results of formulas.</summary>
    xlCellTypeConstants = 2,

    /// <summary>Empty cells.</summary>
    xlCellTypeBlanks = 4,

    /// <summary>The last cell of the used range.</summary>
    xlCellTypeLastCell = 11,

    /// <summary>Cells outside of hidden rows and columns.</summary>
    xlCellTypeVisible = 12,

    /// <summary>Cells with formulas.</summary>
    xlCellTypeFormulas = -4123,

    /// <summary>Cells with comments.</summary>
    xlCellTypeComments = -4144,

    /// <summary>Cells with conditional formats.</summary>
    xlCellTypeAllFormatConditions = -4172,

    /// <summary>Cells with data validation.</summary>
    xlCellTypeAllValidation = -4174,
}
