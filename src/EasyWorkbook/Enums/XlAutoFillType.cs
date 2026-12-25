namespace EasyWorkbook;

/// <summary>How Range.AutoFill continues the source cells.</summary>
public enum XlAutoFillType
{
    /// <summary>Excel chooses: formulas are copied, dates, names of days and months, texts with numbers and two or more numbers are continued, and anything else is repeated.</summary>
    xlFillDefault = 0,

    /// <summary>Repeats the cells.</summary>
    xlFillCopy = 1,

    /// <summary>Same as the default, but a single number is continued too.</summary>
    xlFillSeries = 2,

    /// <summary>Repeats formats only.</summary>
    xlFillFormats = 3,

    /// <summary>Repeats values only.</summary>
    xlFillValues = 4,

    /// <summary>Continues dates day by day.</summary>
    xlFillDays = 5,

    /// <summary>Continues dates without Saturdays and Sundays.</summary>
    xlFillWeekdays = 6,

    /// <summary>Continues dates month by month.</summary>
    xlFillMonths = 7,

    /// <summary>Continues dates year by year.</summary>
    xlFillYears = 8,

    /// <summary>Continues numbers along a line.</summary>
    xlLinearTrend = 9,

    /// <summary>Continues numbers along an exponential curve.</summary>
    xlGrowthTrend = 10,
}
