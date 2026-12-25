namespace EasyWorkbook;

/// <summary>How a threshold of a color scale, data bar or icon set is given.</summary>
public enum XlConditionValueTypes
{
    /// <summary>A number.</summary>
    xlConditionValueNumber = 0,

    /// <summary>The lowest value.</summary>
    xlConditionValueLowestValue = 1,

    /// <summary>The highest value.</summary>
    xlConditionValueHighestValue = 2,

    /// <summary>A percentage of the range of values.</summary>
    xlConditionValuePercent = 3,

    /// <summary>A formula.</summary>
    xlConditionValueFormula = 4,

    /// <summary>A percentile.</summary>
    xlConditionValuePercentile = 5,
}
