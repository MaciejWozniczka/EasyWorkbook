using EasyWorkbook.Addressing;
using EasyWorkbook.Storage;

namespace EasyWorkbook;

public sealed partial class Range
{
    private const XlSpecialCellsValue AllValues =
        XlSpecialCellsValue.xlNumbers | XlSpecialCellsValue.xlTextValues | XlSpecialCellsValue.xlLogical | XlSpecialCellsValue.xlErrors;

    /// <summary>
    /// Finds cells of one kind, for example the visible cells of a filtered list. Returns null when there are none,
    /// while VBA raises an error.
    /// </summary>
    /// <remarks>As in VBA, a range of one cell searches the whole used range.</remarks>
    /// <param name="Type">Kind of the cells.</param>
    /// <param name="Value">For constants and formulas, the kinds of values. All when omitted.</param>
    public Range? SpecialCells(XlCellType Type, XlSpecialCellsValue Value = AllValues)
    {
        var used = Worksheet.UsedRange.FirstArea;
        var searched = CellAreas is [{ CellCount: 1 }] ? [used] : CellAreas;
        var found = Type switch
        {
            XlCellType.xlCellTypeLastCell => [CellArea.Cell(used.Bottom, used.Right)],
            XlCellType.xlCellTypeVisible => searched.SelectMany(VisibleIn),
            XlCellType.xlCellTypeBlanks => InUsed().SelectMany(BlanksIn),
            XlCellType.xlCellTypeConstants => InUsed().SelectMany(area => CellsWhere(area, cell => !IsFormula(cell) && HasKind(cell))),
            XlCellType.xlCellTypeFormulas => InUsed().SelectMany(area => CellsWhere(area, cell => IsFormula(cell) && HasKind(cell))),
            XlCellType.xlCellTypeComments => Common(Worksheet.Comments.Select(item => CellArea.Cell(item.Position.Row, item.Position.Column))),
            XlCellType.xlCellTypeAllFormatConditions => Common(RuleStore.FormatAreasIn(Worksheet.Frame)),
            XlCellType.xlCellTypeAllValidation => Common(RuleStore.ValidationAreasIn(Worksheet.Frame)),
            _ => throw new ArgumentOutOfRangeException(nameof(Type)),
        };
        var areas = AreaList.Join(found);
        return areas.Length == 0 ? null : new Range(Worksheet, areas);

        IEnumerable<CellArea> InUsed() => searched.Select(area => area.Intersect(used)).OfType<CellArea>();

        IEnumerable<CellArea> Common(IEnumerable<CellArea> areas)
        {
            CellArea[] limits = CellAreas is [{ CellCount: 1 }] ? [CellArea.Sheet] : CellAreas;
            return AreaList.WithoutOverlaps(limits.SelectMany(limit => areas.Select(area => area.Intersect(limit))).OfType<CellArea>())
                .OrderBy(area => area.Top).ThenBy(area => area.Left);
        }

        bool HasKind(Cell cell) => Value == AllValues || cell.Value switch
        {
            null when IsFormula(cell) => throw new InvalidOperationException(
                "Formulas cannot be searched by the kind of their results before Excel calculates them."),
            null => false,
            double => Value.HasFlag(XlSpecialCellsValue.xlNumbers),
            bool => Value.HasFlag(XlSpecialCellsValue.xlLogical),
            XlCVError => Value.HasFlag(XlSpecialCellsValue.xlErrors),
            _ => Value.HasFlag(XlSpecialCellsValue.xlTextValues),
        };
    }

    private static bool IsFormula(Cell cell) => cell.Formula is not null || cell.IsSpillResult;

    /// <summary>Matching cells, with neighbours in a row joined into one area.</summary>
    private IEnumerable<CellArea> CellsWhere(CellArea area, Predicate<Cell> isMatch)
    {
        CellArea? run = null;
        foreach (var (row, column, cell) in Worksheet.Data.CellsIn(area))
        {
            if (cell.IsEmpty || !isMatch(cell))
            {
                continue;
            }

            if (run is { } current && current.Top == row && current.Right + 1 == column)
            {
                run = current with { Right = column };
                continue;
            }

            if (run is not null)
            {
                yield return run.Value;
            }

            run = CellArea.Cell(row, column);
        }

        if (run is not null)
        {
            yield return run.Value;
        }
    }

    private IEnumerable<CellArea> BlanksIn(CellArea area)
    {
        var next = area.Top;
        foreach (var cells in Worksheet.Data.CellsIn(area).Where(item => !item.Cell.IsEmpty).GroupBy(item => item.Row))
        {
            if (cells.Key > next)
            {
                yield return area with { Top = next, Bottom = cells.Key - 1 };
            }

            foreach (var (left, right) in Between(area.Left, area.Right, cells.Select(item => (item.Column, item.Column))))
            {
                yield return new CellArea(cells.Key, left, cells.Key, right);
            }

            next = cells.Key + 1;
        }

        if (next <= area.Bottom)
        {
            yield return area with { Top = next };
        }
    }

    private IEnumerable<CellArea> VisibleIn(CellArea area)
    {
        var hiddenRows = Worksheet.Data.RowsIn(area.Top, area.Bottom).Where(item => item.Value.Hidden).Select(item => (item.Key, item.Key));
        var hiddenColumns = Worksheet.ColumnStore.In(area.Left, area.Right).Where(item => item.Hidden?.Value == true)
            .Select(item => ((int)item.Min!.Value, (int)item.Max!.Value));
        var columns = Between(area.Left, area.Right, hiddenColumns).ToList();
        return Between(area.Top, area.Bottom, hiddenRows)
            .SelectMany(rows => columns.Select(span => new CellArea(rows.First, span.First, rows.Last, span.Last)));
    }

    /// <summary>Parts of a line that are left between the excluded ones, which must be given in order.</summary>
    private static IEnumerable<(int First, int Last)> Between(int first, int last, IEnumerable<(int First, int Last)> excluded)
    {
        foreach (var (start, end) in excluded)
        {
            if (start > first)
            {
                yield return (first, start - 1);
            }

            first = end + 1;
        }

        if (first <= last)
        {
            yield return (first, last);
        }
    }
}
