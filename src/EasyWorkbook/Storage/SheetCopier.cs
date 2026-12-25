using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using EasyWorkbook.Addressing;
using EasyWorkbook.Formulas;
using S = DocumentFormat.OpenXml.Spreadsheet;

namespace EasyWorkbook.Storage;

/// <summary>Copies a worksheet with its drawings, charts, tables and comments.</summary>
internal static class SheetCopier
{
    public static Worksheet Copy(Worksheet source, Workbook target, Worksheet? before, Worksheet? after)
    {
        var isSameWorkbook = source.Workbook == target;
        var part = ClonePart(source, target);
        var frame = (S.Worksheet)source.Frame.CloneNode(true);
        var data = CloneCells(source, target);
        if (!isSameWorkbook)
        {
            ImportFrameStyles(frame, source.Workbook.StyleRegistry, target.StyleRegistry);
        }

        if (frame.SheetProperties is { } properties)
        {
            properties.CodeName = null;
        }

        var name = target.Worksheets.IsUsed(source.Name) ? target.Worksheets.CopyName(source.Name) : source.Name;
        RenameTables(part, target, data);
        var copy = target.Worksheets.Append(name, part, frame, data);
        target.Worksheets.Place(copy, before, after);

        Func<string, string> toCopy = formula => FormulaText.Rewrite(
            formula, reference => WorkbookReferences.ReplaceSheet(reference, source.Name, name));
        WorkbookReferences.RewriteFrameFormulas(frame, toCopy);
        WorkbookReferences.RewriteChartFormulas(part, toCopy);
        foreach (var item in source.Names)
        {
            copy.Names.AddCopy(item.Element, toCopy(item.Element.Text));
        }

        target.MarkChanged();
        return copy;
    }

    /// <summary>
    /// The SDK deep-copies a part with everything it refers to only between packages, so the part travels
    /// through a temporary one.
    /// </summary>
    private static WorksheetPart ClonePart(Worksheet source, Workbook target)
    {
        SaveLoadedParts(source.Part, []);
        using var stream = new MemoryStream();
        using var package = SpreadsheetDocument.Create(stream, SpreadsheetDocumentType.Workbook);
        var transit = package.AddWorkbookPart().AddPart(source.Part);
        return target.Part.AddPart(transit);
    }

    private static void SaveLoadedParts(OpenXmlPart part, HashSet<OpenXmlPart> visited)
    {
        foreach (var child in part.Parts.Select(pair => pair.OpenXmlPart).Where(child => child is not WorkbookPart))
        {
            if (!visited.Add(child))
            {
                continue;
            }

            if (child.IsRootElementLoaded)
            {
                child.RootElement?.Save();
            }

            SaveLoadedParts(child, visited);
        }
    }

    private static SheetData CloneCells(Worksheet source, Workbook target)
    {
        var data = new SheetData();
        foreach (var (number, row) in source.Data.Rows)
        {
            var copy = data.GetOrAddRow(number);
            copy.CopyPropertiesFrom(row);
            copy.Style = row.Style is { } style ? target.StyleRegistry.Import(source.Workbook.StyleRegistry, style) : null;
        }

        var styles = new Dictionary<uint, uint>();
        foreach (var (row, column, cell) in source.Data.CellsIn(CellArea.Sheet))
        {
            var copy = cell.Clone();
            if (!styles.TryGetValue(cell.Style, out var style))
            {
                style = target.StyleRegistry.Import(source.Workbook.StyleRegistry, cell.Style);
                styles.Add(cell.Style, style);
            }

            copy.Style = style;
            data.Set(row, column, copy);
        }

        return data;
    }

    private static void ImportFrameStyles(S.Worksheet frame, StyleRegistry source, StyleRegistry target)
    {
        foreach (var column in frame.Descendants<S.Column>().Where(item => item.Style is not null))
        {
            column.Style = target.Import(source, column.Style!.Value);
        }

        foreach (var rule in frame.Descendants<S.ConditionalFormattingRule>().Where(item => item.FormatId is not null))
        {
            rule.FormatId = target.ImportDifferential(source, rule.FormatId!.Value);
        }
    }

    /// <summary>Table names are unique in a workbook. Formulas of the copy use the copied table, not the original.</summary>
    private static void RenameTables(WorksheetPart part, Workbook target, SheetData data)
    {
        var taken = Tables.In(target.Part.WorksheetParts.Where(item => item != part)).ToList();
        foreach (var table in Tables.In([part]))
        {
            var (id, oldName) = (Tables.NextId(taken), table.DisplayName!.Value!);
            var name = Tables.UniqueName(taken, oldName);
            if (name != oldName)
            {
                WorkbookReferences.RewriteCellFormulas(data, part, formula => TableReferences.RenameTable(formula, oldName, name));
            }

            (table.Id, table.Name, table.DisplayName) = (id, name, name);
            taken.Add(table);
        }
    }
}
