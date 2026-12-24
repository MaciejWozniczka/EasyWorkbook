namespace EasyWorkbook;

/// <summary>Separate rectangles that make up a range.</summary>
public sealed class Areas : VbaCollection<Range>
{
    private readonly Range[] _items;

    internal Areas(Range range) =>
        _items = range.CellAreas.Select(area => new Range(range.Worksheet, [area])).ToArray();

    private protected override IReadOnlyList<Range> Items => _items;
}
