namespace EasyWorkbook;

/// <summary>Kinds of conditional formatting.</summary>
public enum XlFormatConditionType
{
    /// <summary>Compares the cell value.</summary>
    xlCellValue = 1,

    /// <summary>A formula that returns TRUE.</summary>
    xlExpression = 2,

    /// <summary>Color scale.</summary>
    xlColorScale = 3,

    /// <summary>Data bar.</summary>
    xlDatabar = 4,

    /// <summary>Highest or lowest values.</summary>
    xlTop10 = 5,

    /// <summary>Icon set.</summary>
    xlIconSets = 6,

    /// <summary>Unique or repeated values.</summary>
    xlUniqueValues = 8,

    /// <summary>Text condition.</summary>
    xlTextString = 9,

    /// <summary>Empty cells.</summary>
    xlBlanksCondition = 10,

    /// <summary>Values above or below the average.</summary>
    xlAboveAverageCondition = 12,

    /// <summary>Cells that are not empty.</summary>
    xlNoBlanksCondition = 13,

    /// <summary>Cells with errors.</summary>
    xlErrorsCondition = 16,

    /// <summary>Cells without errors.</summary>
    xlNoErrorsCondition = 17,
}
