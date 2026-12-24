namespace EasyWorkbook;

/// <summary>Tells whether the first row is a header.</summary>
public enum XlYesNoGuess
{
    /// <summary>A first row of text above other kinds of values is a header.</summary>
    xlGuess = 0,

    /// <summary>The first row is a header.</summary>
    xlYes = 1,

    /// <summary>The first row is data.</summary>
    xlNo = 2,
}
