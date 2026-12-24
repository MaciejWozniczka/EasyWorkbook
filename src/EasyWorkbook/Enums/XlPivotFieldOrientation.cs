namespace EasyWorkbook;

/// <summary>Where a field is placed in a pivot table.</summary>
public enum XlPivotFieldOrientation
{
    /// <summary>Not used.</summary>
    xlHidden = 0,

    /// <summary>Rows.</summary>
    xlRowField = 1,

    /// <summary>Columns.</summary>
    xlColumnField = 2,

    /// <summary>Filters above the table.</summary>
    xlPageField = 3,

    /// <summary>Values.</summary>
    xlDataField = 4,
}
