namespace EasyWorkbook;

/// <summary>What happens when invalid data is entered.</summary>
public enum XlDVAlertStyle
{
    /// <summary>The data is rejected.</summary>
    xlValidAlertStop = 1,

    /// <summary>The user can keep the data after a warning.</summary>
    xlValidAlertWarning = 2,

    /// <summary>The user is informed.</summary>
    xlValidAlertInformation = 3,
}
