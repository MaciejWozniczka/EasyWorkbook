namespace EasyWorkbook;

/// <summary>Kinds of values found by Range.SpecialCells. Join them with <c>|</c>.</summary>
[Flags]
public enum XlSpecialCellsValue
{
    /// <summary>Numbers and dates.</summary>
    xlNumbers = 1,

    /// <summary>Text.</summary>
    xlTextValues = 2,

    /// <summary>TRUE and FALSE.</summary>
    xlLogical = 4,

    /// <summary>Errors.</summary>
    xlErrors = 16,
}
