namespace EasyWorkbook.Pivots;

/// <summary>Names of values, which can be placed in rows or columns like a field.</summary>
internal sealed class PivotValuesField(PivotTable table) : PivotField(table)
{
    public override string Name => Caption;

    public override string SourceName => Caption;

    public override string Caption
    {
        get => Table.Definition.DataCaption?.Value ?? "Values";
        set
        {
            ArgumentException.ThrowIfNullOrWhiteSpace(value);
            Table.Definition.DataCaption = value;
            Table.MarkChanged();
        }
    }

    public override XlPivotFieldOrientation Orientation
    {
        get => Table.Layout.OrientationOf(PivotLayout.ValuesField);
        set
        {
            if (value is not (XlPivotFieldOrientation.xlRowField or XlPivotFieldOrientation.xlColumnField))
            {
                throw new ArgumentException("Values can be placed in rows or columns.");
            }

            Table.Definition.DataOnRows = value == XlPivotFieldOrientation.xlRowField ? true : null;
            if (Orientation != value && Table.Layout.DataFieldCount > 1)
            {
                Table.Layout.Place(PivotLayout.ValuesField, value);
            }

            Table.MarkChanged();
        }
    }

    public override int Position
    {
        get => Siblings.TakeWhile(field => field != PivotLayout.ValuesField).Count() + 1;
        set
        {
            CheckPosition(value, Siblings.Count);
            Table.Layout.Place(PivotLayout.ValuesField, Orientation, value - 1);
            Table.MarkChanged();
        }
    }

    private IReadOnlyList<int> Siblings => Orientation == XlPivotFieldOrientation.xlHidden ? throw NotAvailable() : Table.Layout.FieldsOn(Orientation);
}
