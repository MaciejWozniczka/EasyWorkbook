using System.Globalization;
using System.Xml.Linq;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using EasyWorkbook.Addressing;
using EasyWorkbook.Formulas;
using S = DocumentFormat.OpenXml.Spreadsheet;
using Xdr = DocumentFormat.OpenXml.Drawing.Spreadsheet;

namespace EasyWorkbook.Storage;

/// <summary>Maps a reference used on <paramref name="contextSheet"/>; null means the target no longer exists.</summary>
internal delegate FormulaReference? ReferenceMap(FormulaReference reference, string? contextSheet);

/// <summary>Finds every reference stored anywhere in a workbook and keeps it correct when cells or sheets move.</summary>
internal static class WorkbookReferences
{
    private static readonly string[] ContainersRemovedWhenEmpty =
        ["mergeCells", "hyperlinks", "dataValidations", "protectedRanges", "ignoredErrors", "conditionalFormatting"];

    /// <summary>Follows edits of one sheet, made in the given order. Formulas are rewritten once for all of them.</summary>
    public static void Apply(Worksheet sheet, IReadOnlyList<StructuralEdit> edits)
    {
        RewriteFormulas(sheet.Workbook, (reference, contextSheet) =>
        {
            var isTarget = string.Equals(reference.Sheet ?? contextSheet, sheet.Name, StringComparison.OrdinalIgnoreCase);
            if (!isTarget || reference.IsExternal || reference.Area is not { } area)
            {
                return reference;
            }

            return ApplyAll(area) is { } moved ? reference.WithArea(moved) : null;
        });

        foreach (var (_, _, cell) in sheet.Data.CellsIn(CellArea.Sheet))
        {
            if (cell.Formula?.ArrayReference is { } arrayReference
                && MapAreas(arrayReference, ApplyAll) is { } moved)
            {
                cell.Formula = cell.Formula with { ArrayReference = moved };
            }
        }

        MapFrameAreas(sheet.Frame, ApplyAll);
        foreach (var edit in edits)
        {
            if (edit.IsEntire)
            {
                if (!edit.AlongRows)
                {
                    sheet.ColumnStore.Apply(edit);
                }

                MoveDrawings(sheet.Part, edit);
                PageBreakStore.Apply(sheet.Frame, edit);
            }

            MoveTables(sheet, edit);
            MoveComments(sheet.Part, edit);
            MovePivotTables(sheet.Workbook, sheet, edit);
        }

        CellArea? ApplyAll(CellArea area)
        {
            foreach (var edit in edits)
            {
                if (edit.Apply(area) is not { } moved)
                {
                    return null;
                }

                area = moved;
            }

            return area;
        }
    }

    public static void RenameSheet(Workbook workbook, string oldName, string newName)
    {
        RewriteFormulas(workbook, (reference, _) => ReplaceSheet(reference, oldName, newName));
        foreach (var source in PivotSources(workbook, source => source.Sheet, oldName))
        {
            source.Sheet = newName;
        }
    }

    public static void RenameTable(Workbook workbook, string oldName, string newName)
    {
        RewriteFormulas(workbook, (formula, _) => TableReferences.RenameTable(formula, oldName, newName));
        foreach (var source in PivotSources(workbook, source => source.Name, oldName))
        {
            source.Name = newName;
        }
    }

    public static void DeleteSheet(Workbook workbook, string name) => RewriteFormulas(
        workbook,
        (reference, _) => !reference.IsExternal && string.Equals(reference.Sheet, name, StringComparison.OrdinalIgnoreCase)
            ? null
            : reference);

    public static FormulaReference ReplaceSheet(FormulaReference reference, string oldName, string newName)
    {
        if (reference.IsExternal || reference.Sheet is null)
        {
            return reference;
        }

        var names = reference.Sheet.Split(':')
            .Select(name => string.Equals(name, oldName, StringComparison.OrdinalIgnoreCase) ? newName : name);
        return reference with { Sheet = string.Join(':', names) };
    }

    /// <summary>Rewrites references in cells, names, rules and charts of the whole workbook.</summary>
    /// <param name="workbook">Workbook to update.</param>
    /// <param name="map">Maps each reference.</param>
    /// <param name="skip">Cells whose formulas are already correct.</param>
    public static void RewriteFormulas(Workbook workbook, ReferenceMap map, Predicate<Cell>? skip = null) => RewriteFormulas(
        workbook, (formula, contextSheet) => FormulaText.Rewrite(formula, reference => map(reference, contextSheet)), skip);

    /// <summary>Rewrites formulas in cells, names, rules and charts of the whole workbook.</summary>
    /// <param name="workbook">Workbook to update.</param>
    /// <param name="rewrite">Returns the new text of a formula used on the given sheet, or in a name when it is null.</param>
    /// <param name="skip">Cells whose formulas are already correct.</param>
    public static void RewriteFormulas(Workbook workbook, Func<string, string?, string> rewrite, Predicate<Cell>? skip = null)
    {
        foreach (var name in workbook.Document.DefinedNames?.Elements<S.DefinedName>() ?? [])
        {
            name.Text = rewrite(name.Text, null);
        }

        foreach (var sheet in workbook.Worksheets)
        {
            Func<string, string> rewriteHere = formula => rewrite(formula, sheet.Name);
            RewriteCellFormulas(sheet.Data, sheet.Part, rewriteHere, skip);
            RewriteFrameFormulas(sheet.Frame, rewriteHere);
            RewriteChartFormulas(sheet.Part, rewriteHere);
        }
    }

    public static void RewriteCellFormulas(SheetData data, WorksheetPart part, Func<string, string> rewrite, Predicate<Cell>? skip = null)
    {
        foreach (var (_, _, cell) in data.CellsIn(CellArea.Sheet))
        {
            if (cell.Formula is not { RawXml: null } formula || skip?.Invoke(cell) == true)
            {
                continue;
            }

            var text = rewrite(formula.Text);
            if (text != formula.Text)
            {
                cell.Formula = formula with { Text = text };
            }
        }

        foreach (var element in part.TableDefinitionParts.SelectMany(item => item.Table!.Descendants())
            .Where(element => element is S.CalculatedColumnFormula or S.TotalsRowFormula))
        {
            RewriteText(element, rewrite);
        }
    }

    public static void RewriteFrameFormulas(S.Worksheet frame, Func<string, string> rewrite)
    {
        foreach (var element in frame.Descendants())
        {
            if (element is S.Hyperlink { Location.Value: { } location } hyperlink)
            {
                hyperlink.Location = rewrite(location);
            }
            else if (element.LocalName is "formula" or "formula1" or "formula2" or "f" && !element.HasChildren)
            {
                RewriteText(element, rewrite);
            }
        }
    }

    public static void RewriteChartFormulas(WorksheetPart part, Func<string, string> rewrite)
    {
        IEnumerable<OpenXmlPart> charts = part.DrawingsPart is { } drawings
            ? drawings.ChartParts.Cast<OpenXmlPart>().Concat(drawings.ExtendedChartParts)
            : [];
        foreach (var chart in charts)
        {
            foreach (var element in chart.RootElement?.Descendants() ?? [])
            {
                if (element.LocalName == "f" && !element.HasChildren)
                {
                    RewriteText(element, rewrite);
                }
            }
        }
    }

    private static void RewriteText(OpenXmlElement element, Func<string, string> rewrite)
    {
        var text = element.InnerText;
        var rewritten = rewrite(text);
        if (rewritten == text)
        {
            return;
        }

        if (element is OpenXmlLeafTextElement leaf)
        {
            leaf.Text = rewritten;
        }
        else
        {
            element.InnerXml = new XText(rewritten).ToString();
        }
    }

    /// <summary>Maps a space separated list of areas; returns null when none is left.</summary>
    private static string? MapAreas(string areas, Func<CellArea, CellArea?> map)
    {
        var mapped = areas.Split(' ', StringSplitOptions.RemoveEmptyEntries)
            .Select(text => A1.TryParse(text, out var area) ? map(area)?.ToString() : text)
            .Where(text => text is not null)
            .ToList();
        return mapped.Count == 0 ? null : string.Join(' ', mapped);
    }

    private static void MapFrameAreas(S.Worksheet frame, Func<CellArea, CellArea?> map)
    {
        // The selection stays at its address, as in Excel.
        foreach (var element in frame.Descendants().Where(element => element is not S.Selection).ToList())
        {
            if (element.LocalName == "sqref" && !element.HasChildren)
            {
                MapElementText(element, map);
                continue;
            }

            foreach (var attribute in element.GetAttributes().Where(item => item.LocalName is "ref" or "sqref").ToList())
            {
                if (MapAreas(attribute.Value ?? string.Empty, map) is { } mapped)
                {
                    element.SetAttribute(new OpenXmlAttribute(attribute.Prefix, attribute.LocalName, attribute.NamespaceUri, mapped));
                }
                else if (element.LocalName != "dimension")
                {
                    element.Remove();
                }
            }
        }

        foreach (var container in frame.ChildElements.Where(item => ContainersRemovedWhenEmpty.Contains(item.LocalName) && !item.HasChildren).ToList())
        {
            container.Remove();
        }
    }

    private static void MapElementText(OpenXmlElement element, Func<CellArea, CellArea?> map)
    {
        if (MapAreas(element.InnerText, map) is not { } mapped)
        {
            element.Parent?.Remove();
        }
        else if (element is OpenXmlLeafTextElement leaf)
        {
            leaf.Text = mapped;
        }
        else
        {
            element.InnerXml = mapped;
        }
    }

    private static void MoveDrawings(WorksheetPart part, StructuralEdit edit)
    {
        foreach (var anchor in ShapeAnchor.In(part))
        {
            var isFixed = anchor is Xdr.TwoCellAnchor { EditAs.Value: var editAs } && editAs == Xdr.EditAsValues.Absolute;
            if (isFixed || anchor.GetFirstChild<Xdr.FromMarker>() is not { } from)
            {
                continue;
            }

            var movesOnly = anchor is Xdr.TwoCellAnchor { EditAs.Value: var mode } && mode == Xdr.EditAsValues.OneCell;
            var first = MarkerPosition(from, edit.AlongRows);
            var last = anchor.GetFirstChild<Xdr.ToMarker>() is { } to ? MarkerPosition(to, edit.AlongRows) : null;
            var low = int.Parse(first.InnerText, CultureInfo.InvariantCulture) + 1;
            var high = last is null ? low : int.Parse(last.InnerText, CultureInfo.InvariantCulture) + 1;
            var moved = edit.Apply(low, high) ?? (edit.Start, edit.Start);
            if (movesOnly)
            {
                moved = (moved.Item1, moved.Item1 + high - low);
            }

            first.Text = (moved.Item1 - 1).ToString(CultureInfo.InvariantCulture);
            if (last is not null)
            {
                last.Text = (Math.Max(moved.Item1, moved.Item2) - 1).ToString(CultureInfo.InvariantCulture);
            }
        }
    }

    private static OpenXmlLeafTextElement MarkerPosition(OpenXmlElement marker, bool row) =>
        row ? marker.GetFirstChild<Xdr.RowId>()! : marker.GetFirstChild<Xdr.ColumnId>()!;

    private static void MoveTables(Worksheet sheet, StructuralEdit edit)
    {
        foreach (var part in sheet.Part.TableDefinitionParts.ToList())
        {
            var table = part.Table!;
            var area = A1.Parse(table.Reference!.Value!);
            if (edit.Apply(area) is not { } moved)
            {
                Tables.Delete(sheet, part);
                continue;
            }

            table.Reference = moved.ToString();
            foreach (var element in table.Descendants().Where(item => item.LocalName is "autoFilter" or "sortState" or "sortCondition"))
            {
                var attribute = element.GetAttributes().FirstOrDefault(item => item.LocalName == "ref");
                if (attribute.Value is not null && MapAreas(attribute.Value, edit.Apply) is { } mapped)
                {
                    element.SetAttribute(new OpenXmlAttribute("ref", string.Empty, mapped));
                }
            }

            if (moved.ColumnCount != area.ColumnCount)
            {
                ResizeTableColumns(sheet, table, area, moved, edit);
            }
        }
    }

    private static void ResizeTableColumns(Worksheet sheet, S.Table table, CellArea before, CellArea after, StructuralEdit edit)
    {
        var columns = table.TableColumns!;
        var items = columns.Elements<S.TableColumn>().ToList();
        if (!edit.IsInsert)
        {
            for (var index = 0; index < items.Count; index++)
            {
                if (edit.Apply(before.Left + index, before.Left + index) is null)
                {
                    items[index].Remove();
                }
            }
        }
        else
        {
            var nextId = items.Max(item => item.Id!.Value) + 1;
            var names = items.Select(item => item.Name!.Value!).ToHashSet(StringComparer.OrdinalIgnoreCase);
            var previous = items[edit.Start - before.Left - 1];
            for (var offset = 0; offset < edit.Count; offset++)
            {
                var number = 1;
                while (!names.Add($"Column{number}"))
                {
                    number++;
                }

                var added = new S.TableColumn { Id = nextId++, Name = $"Column{number}" };
                previous.InsertAfterSelf(added);
                previous = added;
                if ((table.HeaderRowCount?.Value ?? 1) > 0)
                {
                    sheet.CellAt(after.Top, edit.Start + offset).SetContent(added.Name!.Value, null);
                }
            }
        }

        columns.Count = (uint)columns.ChildElements.Count;
    }

    private static void MoveComments(WorksheetPart part, StructuralEdit edit)
    {
        foreach (var comment in part.WorksheetCommentsPart?.Comments?.CommentList?.Elements<S.Comment>().ToList() ?? [])
        {
            if (edit.Apply(A1.Parse(comment.Reference!.Value!)) is { } moved)
            {
                comment.Reference = moved.ToString();
            }
            else
            {
                comment.Remove();
            }
        }

        foreach (var threads in part.WorksheetThreadedCommentsParts)
        {
            foreach (var comment in threads.ThreadedComments?.ChildElements.ToList() ?? [])
            {
                var reference = comment.GetAttributes().First(item => item.LocalName == "ref");
                if (edit.Apply(A1.Parse(reference.Value!)) is { } moved)
                {
                    comment.SetAttribute(new OpenXmlAttribute("ref", string.Empty, moved.ToString()));
                }
                else
                {
                    comment.Remove();
                }
            }
        }

        foreach (var drawing in part.VmlDrawingParts)
        {
            VmlNotes.Apply(drawing, edit);
        }
    }

    private static void MovePivotTables(Workbook workbook, Worksheet sheet, StructuralEdit edit)
    {
        foreach (var table in sheet.PivotTables)
        {
            if (edit.Apply(table.TableRange1.FirstArea) is { } moved)
            {
                table.Definition.Location!.Reference = moved.ToString();
            }
            else
            {
                table.Delete();
            }
        }

        foreach (var source in PivotSources(workbook, source => source.Sheet, sheet.Name))
        {
            if (source.Reference?.Value is { } reference && edit.Apply(A1.Parse(reference)) is { } moved)
            {
                source.Reference = moved.ToString();
            }
        }
    }

    private static IEnumerable<S.WorksheetSource> PivotSources(Workbook workbook, Func<S.WorksheetSource, StringValue?> key, string name) =>
        workbook.Part.PivotTableCacheDefinitionParts
            .Select(part => part.PivotCacheDefinition?.CacheSource?.WorksheetSource)
            .OfType<S.WorksheetSource>()
            .Where(source => source.Id is null && string.Equals(key(source)?.Value, name, StringComparison.OrdinalIgnoreCase));
}
