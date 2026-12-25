namespace EasyWorkbook;

/// <summary>What Range.PasteSpecial pastes.</summary>
public enum XlPasteType
{
    /// <summary>Everything.</summary>
    xlPasteAll = -4104,

    /// <summary>Formulas and constants.</summary>
    xlPasteFormulas = -4123,

    /// <summary>Values only.</summary>
    xlPasteValues = -4163,

    /// <summary>Formats only.</summary>
    xlPasteFormats = -4122,
}
