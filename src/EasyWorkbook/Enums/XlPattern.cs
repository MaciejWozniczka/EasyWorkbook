namespace EasyWorkbook;

/// <summary>Fill patterns.</summary>
public enum XlPattern
{
    /// <summary>No fill.</summary>
    xlPatternNone = -4142,

    /// <summary>Solid color.</summary>
    xlPatternSolid = 1,

    /// <summary>50% gray.</summary>
    xlPatternGray50 = -4125,

    /// <summary>75% gray.</summary>
    xlPatternGray75 = -4126,

    /// <summary>25% gray.</summary>
    xlPatternGray25 = -4124,

    /// <summary>12.5% gray.</summary>
    xlPatternGray16 = 17,

    /// <summary>6.25% gray.</summary>
    xlPatternGray8 = 18,

    /// <summary>Dark horizontal lines.</summary>
    xlPatternHorizontal = -4128,

    /// <summary>Dark vertical lines.</summary>
    xlPatternVertical = -4166,

    /// <summary>Dark lines going down.</summary>
    xlPatternDown = -4121,

    /// <summary>Dark lines going up.</summary>
    xlPatternUp = -4162,

    /// <summary>Checkerboard.</summary>
    xlPatternChecker = 9,

    /// <summary>Dark trellis.</summary>
    xlPatternSemiGray75 = 10,

    /// <summary>Light horizontal lines.</summary>
    xlPatternLightHorizontal = 11,

    /// <summary>Light vertical lines.</summary>
    xlPatternLightVertical = 12,

    /// <summary>Light lines going down.</summary>
    xlPatternLightDown = 13,

    /// <summary>Light lines going up.</summary>
    xlPatternLightUp = 14,

    /// <summary>Grid.</summary>
    xlPatternGrid = 15,

    /// <summary>Light trellis.</summary>
    xlPatternCrissCross = 16,
}
