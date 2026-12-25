namespace EasyWorkbook;

/// <summary>Calculation in the totals row of a table.</summary>
public enum XlTotalsCalculation
{
    /// <summary>None.</summary>
    xlTotalsCalculationNone = 0,

    /// <summary>Sum.</summary>
    xlTotalsCalculationSum = 1,

    /// <summary>Average.</summary>
    xlTotalsCalculationAverage = 2,

    /// <summary>Number of cells that are not empty.</summary>
    xlTotalsCalculationCount = 3,

    /// <summary>Number of cells with numbers.</summary>
    xlTotalsCalculationCountNums = 4,

    /// <summary>Minimum.</summary>
    xlTotalsCalculationMin = 5,

    /// <summary>Maximum.</summary>
    xlTotalsCalculationMax = 6,

    /// <summary>Standard deviation.</summary>
    xlTotalsCalculationStdDev = 7,

    /// <summary>Variance.</summary>
    xlTotalsCalculationVar = 8,

    /// <summary>A custom formula. Read-only.</summary>
    xlTotalsCalculationCustom = 9,
}
