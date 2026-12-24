using EasyWorkbook.Addressing;

namespace EasyWorkbook.Charts;

/// <summary>Cells of one series.</summary>
internal sealed record SeriesData(Range Values, Range? Name, Range? Categories, Range? Sizes);

/// <summary>Divides a range into series the way Excel does.</summary>
internal static class ChartSource
{
    public static IEnumerable<SeriesData> Split(Range source, XlRowCol? plotBy, ChartKind kind)
    {
        // Entire columns are cut to the used cells, which decide about the shape of the data.
        var sheet = source.Worksheet;
        if (source.CellAreas.Length > 1)
        {
            throw new ArgumentException("The source must be one block of cells. Add series from other blocks with SeriesCollection.NewSeries.");
        }

        var area = sheet.Data.Bounds()?.Intersect(source.FirstArea) ?? source.FirstArea;
        var inColumns = plotBy is null ? area.RowCount >= area.ColumnCount : plotBy == XlRowCol.xlColumns;
        var (series, points) = inColumns ? (area.ColumnCount, area.RowCount) : (area.RowCount, area.ColumnCount);
        var isCornerEmpty = series > 1 && points > 1 && IsEmpty(0, 0);
        var firstSeries = isCornerEmpty || kind.UsesNumericX || Enumerable.Range(points > 1 ? 1 : 0, points > 1 ? points - 1 : 1).Any(point => IsLabel(0, point)) ? 1 : 0;
        firstSeries = series == 1 ? 0 : firstSeries;
        var firstPoint = points > 1 && (isCornerEmpty || Enumerable.Range(firstSeries, series - firstSeries).Any(item => IsText(item, 0))) ? 1 : 0;

        var categories = firstSeries == 1 ? Cells(0) : null;
        var step = kind.Family == ChartFamily.Bubble && series - firstSeries > 1 ? 2 : 1;
        for (var item = firstSeries; item < series; item += step)
        {
            var name = firstPoint == 1 ? new Range(sheet, [Cell(item, 0)]) : null;
            yield return new SeriesData(Cells(item), name, categories, step == 2 && item + 1 < series ? Cells(item + 1) : null);
        }

        CellArea Cell(int item, int point) => inColumns
            ? CellArea.Cell(area.Top + point, area.Left + item)
            : CellArea.Cell(area.Top + item, area.Left + point);

        Range Cells(int item) => new(sheet, [Cell(item, firstPoint).Union(Cell(item, points - 1))]);

        Storage.Cell? Find(int item, int point)
        {
            var cell = Cell(item, point);
            return sheet.Data.Find(cell.Top, cell.Left);
        }

        bool IsEmpty(int item, int point) => Find(item, point)?.IsEmpty ?? true;

        bool IsText(int item, int point) => Find(item, point)?.PlainValue is string;

        bool IsLabel(int item, int point) => IsText(item, point)
            || (Find(item, point) is { Value: double } cell && sheet.Workbook.StyleRegistry.IsDate(cell.Style));
    }
}
