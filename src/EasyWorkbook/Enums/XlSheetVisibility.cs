namespace EasyWorkbook;

/// <summary>Visibility of a worksheet.</summary>
public enum XlSheetVisibility
{
    /// <summary>The sheet is visible.</summary>
    xlSheetVisible = -1,

    /// <summary>The sheet is hidden and the user can show it.</summary>
    xlSheetHidden = 0,

    /// <summary>The sheet is hidden and only code can show it.</summary>
    xlSheetVeryHidden = 2,
}
