using EasyWorkbook.Addressing;

namespace EasyWorkbook;

/// <summary>Finds ranges of a worksheet, as <c>Range(...)</c> does in VBA.</summary>
public readonly struct RangeSelector
{
    private readonly Worksheet _sheet;

    internal RangeSelector(Worksheet sheet) => _sheet = sheet;

    /// <summary>Returns a range by address or defined name.</summary>
    /// <param name="Address">For example <c>A1</c>, <c>A1:C10</c>, <c>B:B</c>, <c>A1:A5,C1:C5</c> or <c>VatRate</c>.</param>
    public Range this[string Address] => RangeAddress.Resolve(_sheet, Address);

    /// <summary>Returns the range between two corners given by address.</summary>
    /// <param name="Cell1">First corner.</param>
    /// <param name="Cell2">Opposite corner.</param>
    public Range this[string Cell1, string Cell2] => this[this[Cell1], this[Cell2]];

    /// <summary>Returns the range between two corners.</summary>
    /// <param name="Cell1">First corner.</param>
    /// <param name="Cell2">Opposite corner.</param>
    public Range this[Range Cell1, Range Cell2]
    {
        get
        {
            ArgumentNullException.ThrowIfNull(Cell1);
            ArgumentNullException.ThrowIfNull(Cell2);
            if (Cell1.Worksheet != _sheet || Cell2.Worksheet != _sheet)
            {
                throw new ArgumentException("Both corners must be on this worksheet.");
            }

            return new Range(_sheet, [Cell1.FirstArea.Union(Cell2.FirstArea)]);
        }
    }
}
