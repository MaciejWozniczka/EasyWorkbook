namespace EasyWorkbook;

/// <summary>Kinds of data validation.</summary>
public enum XlDVType
{
    /// <summary>Any value; used to show an input message.</summary>
    xlValidateInputOnly = 0,

    /// <summary>Whole numbers.</summary>
    xlValidateWholeNumber = 1,

    /// <summary>Numbers.</summary>
    xlValidateDecimal = 2,

    /// <summary>Values from a list.</summary>
    xlValidateList = 3,

    /// <summary>Dates.</summary>
    xlValidateDate = 4,

    /// <summary>Times.</summary>
    xlValidateTime = 5,

    /// <summary>Length of text.</summary>
    xlValidateTextLength = 6,

    /// <summary>A formula that returns TRUE for valid data.</summary>
    xlValidateCustom = 7,
}
