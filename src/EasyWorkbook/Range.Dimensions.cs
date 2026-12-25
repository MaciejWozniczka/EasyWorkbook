using EasyWorkbook.Addressing;
using EasyWorkbook.Storage;
using S = DocumentFormat.OpenXml.Spreadsheet;

namespace EasyWorkbook;

public sealed partial class Range
{
    private const int CellPaddingPixels = 7;
    private const int FilterButtonPixels = 18;
    private const byte MaxOutlineLevel = 7;

    /// <summary>Width of the columns in characters of the default font, from 0 to 255. Null when columns differ.</summary>
    public double? ColumnWidth
    {
        get => CommonOf(ColumnNumbers(), column => (double?)SheetGeometry.ColumnWidth(Worksheet, column));
        set
        {
            if (value is not (>= 0 and <= SheetGeometry.MaxColumnWidth))
            {
                throw new ArgumentOutOfRangeException(nameof(value), "ColumnWidth must be from 0 to 255.");
            }

            UpdateColumns(column =>
            {
                column.Hidden = value == 0 ? true : null;
                column.Width = SheetGeometry.ToFileWidth(value.Value);
                column.CustomWidth = true;
            });
        }
    }

    /// <summary>Height of the rows in points, from 0 to 409.5. Null when rows differ.</summary>
    public double? RowHeight
    {
        get => CommonOf(RowNumbers(), row => (double?)SheetGeometry.RowHeight(Worksheet, row));
        set
        {
            if (value is not (>= 0 and <= SheetGeometry.MaxRowHeight))
            {
                throw new ArgumentOutOfRangeException(nameof(value), "RowHeight must be from 0 to 409.5.");
            }

            UpdateRows(row =>
            {
                row.Hidden = value == 0;
                row.Height = value == 0 ? row.Height : value;
                row.IsCustomHeight = value != 0;
            });
        }
    }

    /// <summary>Hides or shows entire rows or columns, so use it with <see cref="EntireRow"/> or <see cref="EntireColumn"/>.</summary>
    public bool? Hidden
    {
        get => IsColumns
            ? CommonOf(ColumnNumbers(), column => (bool?)(Worksheet.ColumnStore.Find(column)?.Hidden?.Value ?? false))
            : CommonOf(RowNumbers(), row => (bool?)(Worksheet.Data.FindRow(row)?.Hidden ?? false));
        set
        {
            RequireEntireLines();
            if (IsColumns)
            {
                UpdateColumns(column =>
                {
                    column.Hidden = value == true ? true : null;
                    KeepWidth(column);
                });
            }
            else
            {
                UpdateRows(row => row.Hidden = value == true);
            }
        }
    }

    /// <summary>Outline level of rows or columns, from 1 (not grouped) to 8.</summary>
    public int? OutlineLevel => IsColumns
        ? CommonOf(ColumnNumbers(), column => (int?)((Worksheet.ColumnStore.Find(column)?.OutlineLevel?.Value ?? 0) + 1))
        : CommonOf(RowNumbers(), row => (int?)((Worksheet.Data.FindRow(row)?.OutlineLevel ?? 0) + 1));

    /// <summary>Distance in points from the left edge of the sheet.</summary>
    public double Left => SheetGeometry.Left(Worksheet, Column);

    /// <summary>Distance in points from the top edge of the sheet.</summary>
    public double Top => SheetGeometry.Top(Worksheet, Row);

    /// <summary>Width in points.</summary>
    public double Width => SheetGeometry.Width(Worksheet, FirstArea.Left, FirstArea.Right);

    /// <summary>Height in points.</summary>
    public double Height => SheetGeometry.Height(Worksheet, FirstArea.Top, FirstArea.Bottom);

    private bool IsColumns => _unit == RangeUnit.Columns || (_unit == RangeUnit.Cells && FirstArea.IsEntireColumns);

    /// <summary>
    /// Fits column widths or row heights to the contents of the range. Use it on <see cref="Columns"/>,
    /// <see cref="Rows"/>, <see cref="EntireColumn"/> or <see cref="EntireRow"/>.
    /// </summary>
    /// <remarks>
    /// Text is measured without the font, so sizes are approximate and slightly generous. Formulas that Excel has not
    /// calculated yet are skipped.
    /// </remarks>
    public void AutoFit()
    {
        if (IsColumns)
        {
            AutoFitColumns();
            return;
        }

        if (_unit != RangeUnit.Rows && !FirstArea.IsEntireRows)
        {
            throw new InvalidOperationException("AutoFit works on rows or columns. Use Range.Columns, Range.Rows or EntireColumn.");
        }

        AutoFitRows();
    }

    /// <summary>Groups entire rows or columns into a collapsible outline.</summary>
    public void Group() => ChangeOutline(1);

    /// <summary>Removes one level of grouping from entire rows or columns.</summary>
    public void Ungroup() => ChangeOutline(-1);

    private static void KeepWidth(S.Column column) => column.Width ??= SheetGeometry.ToFileWidth(8.43);

    private static T? CommonOf<T>(IEnumerable<int> items, Func<int, T?> read)
    {
        var values = items.Select(read).Distinct().Take(2).ToList();
        return values.Count == 1 ? values[0] : default;
    }

    private void RequireEntireLines()
    {
        if (!CellAreas.All(area => area.IsEntireRows || area.IsEntireColumns))
        {
            throw new InvalidOperationException("This works on entire rows or columns. Use EntireRow or EntireColumn.");
        }
    }

    private IEnumerable<int> RowNumbers() => CellAreas.SelectMany(area => Enumerable.Range(area.Top, area.RowCount));

    private IEnumerable<int> ColumnNumbers() => CellAreas.SelectMany(area => Enumerable.Range(area.Left, area.ColumnCount));

    private void UpdateColumns(Action<S.Column> change)
    {
        foreach (var area in CellAreas)
        {
            Worksheet.ColumnStore.Update(area.Left, area.Right, change);
        }

        Worksheet.Workbook.Saved = false;
    }

    private void UpdateRows(Action<RowData> change)
    {
        foreach (var row in RowNumbers())
        {
            change(Worksheet.Data.GetOrAddRow(row));
        }

        Worksheet.Workbook.Saved = false;
    }

    private void ChangeOutline(int change)
    {
        RequireEntireLines();
        if (IsColumns)
        {
            UpdateColumns(column =>
            {
                column.OutlineLevel = Level(column.OutlineLevel?.Value ?? 0);
                KeepWidth(column);
            });
        }
        else
        {
            UpdateRows(row => row.OutlineLevel = Level(row.OutlineLevel));
        }

        var format = Worksheet.Frame.GetOrAddChild<S.SheetFormatProperties>();
        format.DefaultRowHeight ??= SheetGeometry.DefaultRowHeight;
        format.OutlineLevelRow = Worksheet.Data.Rows.Select(item => item.Value.OutlineLevel).DefaultIfEmpty().Max();
        format.OutlineLevelColumn = Worksheet.ColumnStore.In(1, CellArea.MaxColumn).Select(item => item.OutlineLevel?.Value ?? 0).DefaultIfEmpty().Max();

        byte Level(int current) => (byte)Math.Clamp(current + change, 0, MaxOutlineLevel);
    }

    private void AutoFitColumns()
    {
        var widths = new Dictionary<int, double>();
        var merged = MergedAreas.In(Worksheet.Frame).ToList();
        var filters = Worksheet.FilterHeaders();
        foreach (var (row, column, _) in CellAreas.SelectMany(Worksheet.Data.CellsIn))
        {
            if (merged.Exists(area => area.ColumnCount > 1 && area.Contains(row, column)) || Measure(row, column) is not { } size)
            {
                continue;
            }

            var button = filters.Exists(area => area.Contains(row, column)) ? FilterButtonPixels : 0;
            widths[column] = Math.Max(widths.GetValueOrDefault(column), size.Width + CellPaddingPixels + button);
        }

        foreach (var (column, pixels) in widths)
        {
            Worksheet.ColumnStore.Update(column, column, item =>
            {
                item.Width = SheetGeometry.ToFileWidth(Math.Min(SheetGeometry.FromPixels(Math.Ceiling(pixels)), SheetGeometry.MaxColumnWidth));
                item.BestFit = true;
                item.CustomWidth = true;
            });
        }

        Worksheet.Workbook.Saved = false;
    }

    private void AutoFitRows()
    {
        foreach (var area in CellAreas)
        {
            foreach (var (row, data) in Worksheet.Data.RowsIn(area.Top, area.Bottom).ToList())
            {
                var height = data.Cells.Keys.Select(column => Measure(row, column)?.Height ?? 0).DefaultIfEmpty().Max();
                var standard = SheetGeometry.StandardHeight(Worksheet);
                data.Height = height > standard ? Math.Min(height, SheetGeometry.MaxRowHeight) : null;
                data.IsCustomHeight = false;
            }
        }

        Worksheet.Workbook.Saved = false;
    }

    /// <summary>Estimates the width in pixels and the height in points of a cell's text.</summary>
    private (double Width, double Height)? Measure(int row, int column)
    {
        var cell = Worksheet.Data.Find(row, column)!;
        if (cell.IsEmpty || cell.Value is null)
        {
            return null;
        }

        var text = TextOf(row, column);
        var font = Styles.FontOf(cell.Style);
        var size = font.GetFirstChild<S.FontSize>()?.Val?.Value ?? 11;
        var isBold = font.GetFirstChild<S.Bold>() is { } bold && (bold.Val?.Value ?? true);
        var width = TextMeasure.Width(text, font.GetFirstChild<S.FontName>()?.Val?.Value, size, isBold);
        var lines = 1;
        if (Styles[cell.Style].Alignment?.WrapText?.Value == true)
        {
            var available = Math.Max(1, (SheetGeometry.ColumnWidth(Worksheet, column) * 7) - 2);
            lines = text.Split('\n').Sum(line =>
                (int)Math.Max(1, Math.Ceiling(TextMeasure.Width(line, font.GetFirstChild<S.FontName>()?.Val?.Value, size, isBold) / available)));
        }

        return (width, TextMeasure.Height(lines, size));
    }
}
