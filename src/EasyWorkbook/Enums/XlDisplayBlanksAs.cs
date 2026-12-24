namespace EasyWorkbook;

/// <summary>How empty cells are plotted.</summary>
public enum XlDisplayBlanksAs
{
    /// <summary>As gaps.</summary>
    xlNotPlotted = 1,

    /// <summary>As zeros.</summary>
    xlZero = 2,

    /// <summary>Connected with a line.</summary>
    xlInterpolated = 3,
}
