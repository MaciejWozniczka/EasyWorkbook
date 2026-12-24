using System.Text.RegularExpressions;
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
            ImportFrameStyles(frame, source.Workbook.Styles, target.Styles);
        }

        if (frame.SheetProperties is { } properties)
        {
            properties.CodeName = null;
        }

        var name = target.Worksheets.IsUsed(source.Name) ? target.Worksheets.CopyName(source.Name) : source.Name;
        RenameTables(part, target, data);
        var copy = target.Worksheets.Append(name, part, frame, data);
        target.Worksheets.Place(copy, before, after);

        ReferenceMap toCopy = (reference, _) => WorkbookReferences.ReplaceSheet(reference, source.Name, name);
        WorkbookReferences.RewriteFrameFormulas(frame, toCopy, name);
        WorkbookReferences.RewriteChartFormulas(part, toCopy, name);
        foreach (var item in source.Names)
        {
            var text = FormulaText.Rewrite(item.Element.Text, reference => toCopy(reference, null));
            copy.Names.AddCopy(item.Element, text);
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
            copy.Style = row.Style is { } style ? target.Styles.Import(source.Workbook.Styles, style) : null;
        }

        var styles = new Dictionary<uint, uint>();
        foreach (var (row, column, cell) in source.Data.CellsIn(CellArea.Sheet))
        {
            var copy = cell.Clone();
            if (!styles.TryGetValue(cell.Style, out var style))
            {
                style = target.Styles.Import(source.Workbook.Styles, cell.Style);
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

    private static void RenameTables(WorksheetPart part, Workbook target, SheetData data)
    {
        var tables = target.Part.WorksheetParts.Where(item => item != part)
            .SelectMany(item => item.TableDefinitionParts)
            .Select(item => item.Table!)
            .ToList();
        var nextId = tables.Select(table => table.Id!.Value).DefaultIfEmpty().Max() + 1;
        var names = tables.Select(table => table.DisplayName!.Value!).ToHashSet(StringComparer.OrdinalIgnoreCase);
        foreach (var table in part.TableDefinitionParts.Select(item => item.Table!))
        {
            var name = table.DisplayName!.Value!;
            for (var number = 1; !names.Add(name); number++)
            {
                name = table.DisplayName.Value + "_" + number;
            }

            RetargetFormulas(part, data, table.DisplayName.Value!, name);
            table.Id = nextId++;
            table.Name = name;
            table.DisplayName = name;
        }
    }

    /// <summary>Formulas of the copy use the copied table, not the original.</summary>
    private static void RetargetFormulas(WorksheetPart part, SheetData data, string oldName, string newName)
    {
        if (oldName == newName)
        {
            return;
        }

        var pattern = new Regex($@"(?<![\p{{L}}\p{{N}}_.]){Regex.Escape(oldName)}(?=\[)", RegexOptions.IgnoreCase | RegexOptions.CultureInvariant);
        foreach (var (_, _, cell) in data.CellsIn(CellArea.Sheet))
        {
            if (cell.Formula is { RawXml: null } formula)
            {
                cell.Formula = formula with { Text = pattern.Replace(formula.Text, newName) };
            }
        }

        foreach (var formula in part.TableDefinitionParts.SelectMany(item => item.Table!.Descendants<S.CalculatedColumnFormula>()))
        {
            formula.Text = pattern.Replace(formula.Text, newName);
        }
    }
}
