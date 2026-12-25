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
        ConnectPivotTables(source, part, target);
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
        if (!isSameWorkbook)
        {
            RenamePivotSources(part, source, name);
        }

        WorkbookReferences.RewriteFrameFormulas(frame, toCopy);
        WorkbookReferences.RewriteChartFormulas(part, toCopy);
        foreach (var item in source.Names)
        {
            copy.Names.AddCopy(item.Element, toCopy(item.Element.Text));
        }

        if (isSameWorkbook && target.HasVBProject)
        {
            target.VBProject.CopyDocument(source, copy);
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

    /// <summary>
    /// Copies in the same workbook share the cache with the original. In another workbook, only a table with its source on the
    /// copied sheet can work.
    /// </summary>
    private static void ConnectPivotTables(Worksheet source, WorksheetPart copy, Workbook target)
    {
        var caches = new Dictionary<PivotTableCacheDefinitionPart, PivotTableCacheDefinitionPart>();
        foreach (var table in copy.PivotTableParts.ToList())
        {
            var original = (PivotTablePart)source.Part.GetPartById(copy.GetIdOfPart(table));
            var cache = original.PivotTableCacheDefinitionPart!;
            var clone = table.PivotTableCacheDefinitionPart!;
            if (source.Workbook == target)
            {
                table.DeletePart(clone);
                table.AddPart(cache);
                continue;
            }

            if (!HasSourceOn(source, cache))
            {
                copy.DeletePart(table);
                continue;
            }

            if (!caches.TryGetValue(cache, out var registered))
            {
                registered = target.Part.AddPart(clone);
                target.PivotCaches.Register(registered);
                caches.Add(cache, registered);
            }
            else if (registered != clone)
            {
                table.DeletePart(clone);
                table.AddPart(registered);
            }

            var definition = table.PivotTableDefinition!;
            definition.CacheId = target.PivotCaches.IdOf(registered);
            foreach (var field in definition.Descendants<S.DataField>().Where(item => item.NumberFormatId is not null))
            {
                field.NumberFormatId = target.StyleRegistry.IdOf(source.Workbook.StyleRegistry.CodeOf(field.NumberFormatId!.Value));
            }
        }
    }

    private static bool HasSourceOn(Worksheet sheet, PivotTableCacheDefinitionPart cache) =>
        cache.PivotCacheDefinition?.CacheSource?.WorksheetSource is { } source
        && (source.Name?.Value is { } name
            ? sheet.ListObjects.Find(name) is not null
            : string.Equals(source.Sheet?.Value, sheet.Name, StringComparison.OrdinalIgnoreCase));

    private static void RenamePivotSources(WorksheetPart part, Worksheet original, string name)
    {
        var tables = original.ListObjects.Zip(Tables.In([part]), (table, copy) => (table.Name, copy.DisplayName)).ToList();
        foreach (var source in part.PivotTableParts.Select(table => table.PivotTableCacheDefinitionPart!.PivotCacheDefinition!.CacheSource!.WorksheetSource!).Distinct())
        {
            if (source.Name?.Value is { } table)
            {
                source.Name = tables.First(item => item.Name.Equals(table, StringComparison.OrdinalIgnoreCase)).DisplayName;
            }
            else
            {
                source.Sheet = name;
            }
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
            if (source.Workbook != target)
            {
                DynamicArrays.Import(copy, target.Part);
            }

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
