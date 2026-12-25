using EasyWorkbook.Addressing;
using EasyWorkbook.Formulas;

namespace EasyWorkbook.Storage;

/// <summary>Contents of one cell. <see cref="Value"/> is null, double, string, <see cref="RichText"/>, bool or <see cref="XlCVError"/>.</summary>
internal sealed class Cell
{
    public object? Value { get; set; }

    public CellFormula? Formula { get; set; }

    /// <summary>Index into the workbook's cell formats.</summary>
    public uint Style { get; set; }

    /// <summary>Links to cell metadata (dynamic arrays, linked data types), kept until the content changes.</summary>
    public string? CellMetadata { get; set; }

    public string? ValueMetadata { get; set; }

    /// <summary>True for a result put here by a spilling formula in another cell.</summary>
    public bool IsSpillResult { get; set; }

    /// <summary>True when results of the formula spill to other cells.</summary>
    public bool IsSpilling => CellMetadata is not null && Formula?.ArrayReference is not null;

    public bool IsEmpty => Value is null && Formula is null;

    /// <summary>The value with rich text reduced to plain text.</summary>
    public object? PlainValue => Value is RichText rich ? rich.Text : Value;

    public Cell Clone() => (Cell)MemberwiseClone();

    public void SetContent(object? value, CellFormula? formula)
    {
        Value = value;
        Formula = formula;
        CellMetadata = null;
        ValueMetadata = null;
        IsSpillResult = false;
    }
}

/// <summary>A formula without its leading equals sign.</summary>
/// <param name="Text">Formula in A1 notation.</param>
/// <param name="ArrayReference">Range filled by an array formula, stored on its first cell.</param>
/// <param name="RawXml">A formula kind this library only preserves, such as a what-if data table.</param>
internal sealed record CellFormula(string Text, string? ArrayReference = null, string? RawXml = null)
{
    /// <summary>The formula as it is after copying it by the given distance.</summary>
    public CellFormula Offset(int rows, int columns) => new(
        FormulaText.Shift(Text, rows, columns),
        ArrayReference is null ? null : A1.Parse(ArrayReference).Offset(rows, columns).ToString());
}

/// <summary>A string with formatting inside the cell, kept as its original shared string XML.</summary>
internal sealed record RichText(string Text, string Xml);
