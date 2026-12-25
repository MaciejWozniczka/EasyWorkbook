namespace EasyWorkbook;

/// <summary>How Range.TextToColumns converts a column.</summary>
public enum XlColumnDataType
{
    /// <summary>Numbers, dates and logical values are recognized.</summary>
    xlGeneralFormat = 1,

    /// <summary>Everything stays text, also numbers with leading zeros.</summary>
    xlTextFormat = 2,

    /// <summary>Dates: month, day, year.</summary>
    xlMDYFormat = 3,

    /// <summary>Dates: day, month, year.</summary>
    xlDMYFormat = 4,

    /// <summary>Dates: year, month, day.</summary>
    xlYMDFormat = 5,

    /// <summary>Dates: month, year, day.</summary>
    xlMYDFormat = 6,

    /// <summary>Dates: day, year, month.</summary>
    xlDYMFormat = 7,

    /// <summary>Dates: year, day, month.</summary>
    xlYDMFormat = 8,

    /// <summary>The column is left out.</summary>
    xlSkipColumn = 9,
}
