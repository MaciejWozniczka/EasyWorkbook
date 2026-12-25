namespace EasyWorkbook;

/// <summary>Text conditions.</summary>
public enum XlContainsOperator
{
    /// <summary>Contains the text.</summary>
    xlContains = 0,

    /// <summary>Does not contain the text.</summary>
    xlDoesNotContain = 1,

    /// <summary>Begins with the text.</summary>
    xlBeginsWith = 2,

    /// <summary>Ends with the text.</summary>
    xlEndsWith = 3,
}
