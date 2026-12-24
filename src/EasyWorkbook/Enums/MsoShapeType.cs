namespace EasyWorkbook;

/// <summary>Kinds of drawings.</summary>
public enum MsoShapeType
{
    /// <summary>A drawn shape.</summary>
    msoAutoShape = 1,

    /// <summary>A chart.</summary>
    msoChart = 3,

    /// <summary>A group of drawings.</summary>
    msoGroup = 6,

    /// <summary>A picture.</summary>
    msoPicture = 13,

    /// <summary>A text box.</summary>
    msoTextBox = 17,
}
