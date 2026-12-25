using EasyWorkbook.Addressing;
using EasyWorkbook.Formulas;

namespace EasyWorkbook.Storage;

/// <summary>Moves cells the way cut and paste does.</summary>
internal static class CellMover
{
    public static void Move(Worksheet source, CellArea area, Worksheet target, int top, int left)
    {
        var (rows, columns) = (top - area.Top, left - area.Left);
        var targetArea = area.Offset(rows, columns);
        var moved = source.Data.CellsIn(area).ToList();
        var rules = new RuleBlock(source, [new BlockPart(area)]);
        source.Data.Remove(area);
        target.Data.Remove(targetArea);
        rules.Clear();
        rules.Paste(target, targetArea, transpose: false, withValidation: true);

        foreach (var (row, column, cell) in moved)
        {
            if (cell.Formula is { RawXml: null } formula)
            {
                cell.Formula = new CellFormula(
                    FormulaText.Rewrite(formula.Text, reference => MapInMovedCell(reference)),
                    formula.ArrayReference is null ? null : A1.Parse(formula.ArrayReference).Offset(rows, columns).ToString());
            }

            target.Data.Set(row + rows, column + columns, cell);
        }

        var movedCells = moved.Select(item => item.Cell).ToHashSet();
        WorkbookReferences.RewriteFormulas(source.Workbook, (reference, contextSheet) =>
        {
            if (!PointsInside(reference, contextSheet, out var referenced))
            {
                return reference;
            }

            var result = reference.WithArea(referenced.Offset(rows, columns));
            return IsSheet(target, contextSheet) && reference.Sheet is null ? result : result with { Sheet = QualifierFor(reference) };
        }, movedCells.Contains);
        source.Workbook.MarkChanged();

        FormulaReference MapInMovedCell(FormulaReference reference)
        {
            if (reference.IsExternal || reference.First is null)
            {
                return reference;
            }

            if (PointsInside(reference, source.Name, out var referenced))
            {
                var result = reference.WithArea(referenced.Offset(rows, columns));
                return reference.Sheet is null ? result : result with { Sheet = target.Name };
            }

            return reference.Sheet is null && source != target ? reference with { Sheet = source.Name } : reference;
        }

        string? QualifierFor(FormulaReference reference) =>
            source == target ? reference.Sheet : target.Name;

        bool PointsInside(FormulaReference reference, string? contextSheet, out CellArea referenced)
        {
            referenced = default;
            if (reference.IsExternal || !IsSheet(source, reference.Sheet ?? contextSheet) || reference.Area is not { } value)
            {
                return false;
            }

            referenced = value;
            return area.Contains(value);
        }
    }

    private static bool IsSheet(Worksheet sheet, string? name) =>
        string.Equals(sheet.Name, name, StringComparison.OrdinalIgnoreCase);
}
