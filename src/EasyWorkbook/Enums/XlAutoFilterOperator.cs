namespace EasyWorkbook;

/// <summary>How filter criteria are combined.</summary>
public enum XlAutoFilterOperator
{
    /// <summary>Both criteria must be met.</summary>
    xlAnd = 1,

    /// <summary>Either criterion must be met.</summary>
    xlOr = 2,

    /// <summary>The highest values; Criteria1 is their number.</summary>
    xlTop10Items = 3,

    /// <summary>The lowest values; Criteria1 is their number.</summary>
    xlBottom10Items = 4,

    /// <summary>The highest percent of values; Criteria1 is the percentage.</summary>
    xlTop10Percent = 5,

    /// <summary>The lowest percent of values; Criteria1 is the percentage.</summary>
    xlBottom10Percent = 6,

    /// <summary>A list of values; Criteria1 is an array.</summary>
    xlFilterValues = 7,
}
