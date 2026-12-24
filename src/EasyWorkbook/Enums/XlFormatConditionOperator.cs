namespace EasyWorkbook;

/// <summary>Comparison used by conditional formatting and data validation.</summary>
public enum XlFormatConditionOperator
{
    /// <summary>Between two values, inclusive.</summary>
    xlBetween = 1,

    /// <summary>Outside two values.</summary>
    xlNotBetween = 2,

    /// <summary>Equal.</summary>
    xlEqual = 3,

    /// <summary>Not equal.</summary>
    xlNotEqual = 4,

    /// <summary>Greater.</summary>
    xlGreater = 5,

    /// <summary>Less.</summary>
    xlLess = 6,

    /// <summary>Greater or equal.</summary>
    xlGreaterEqual = 7,

    /// <summary>Less or equal.</summary>
    xlLessEqual = 8,
}
