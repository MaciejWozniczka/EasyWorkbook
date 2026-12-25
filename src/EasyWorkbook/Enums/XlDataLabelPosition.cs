namespace EasyWorkbook;

/// <summary>Position of data labels. Each chart type allows only some of them.</summary>
public enum XlDataLabelPosition
{
    /// <summary>Above the point.</summary>
    xlLabelPositionAbove = 0,

    /// <summary>Below the point.</summary>
    xlLabelPositionBelow = 1,

    /// <summary>Outside, at the end.</summary>
    xlLabelPositionOutsideEnd = 2,

    /// <summary>Inside, at the end.</summary>
    xlLabelPositionInsideEnd = 3,

    /// <summary>Inside, at the base.</summary>
    xlLabelPositionInsideBase = 4,

    /// <summary>Chosen by Excel.</summary>
    xlLabelPositionBestFit = 5,

    /// <summary>In the center.</summary>
    xlLabelPositionCenter = -4108,

    /// <summary>To the left.</summary>
    xlLabelPositionLeft = -4131,

    /// <summary>To the right.</summary>
    xlLabelPositionRight = -4152,
}
