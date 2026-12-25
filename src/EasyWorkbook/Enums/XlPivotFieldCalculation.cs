namespace EasyWorkbook;

/// <summary>How values of a pivot table are shown.</summary>
public enum XlPivotFieldCalculation
{
    /// <summary>As they are.</summary>
    xlNoAdditionalCalculation = -4143,

    /// <summary>Percent of the row total.</summary>
    xlPercentOfRow = 6,

    /// <summary>Percent of the column total.</summary>
    xlPercentOfColumn = 7,

    /// <summary>Percent of the grand total.</summary>
    xlPercentOfTotal = 8,

    /// <summary>Relative importance.</summary>
    xlIndex = 9,
}
