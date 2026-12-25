using DocumentFormat.OpenXml.Packaging;
using EasyWorkbook.Addressing;
using S = DocumentFormat.OpenXml.Spreadsheet;

namespace EasyWorkbook.Storage;

/// <summary>Tables as stored in files.</summary>
internal static class Tables
{
    public static IEnumerable<S.Table> In(IEnumerable<WorksheetPart> parts) =>
        parts.SelectMany(part => part.TableDefinitionParts).Select(part => part.Table!);

    public static uint NextId(IEnumerable<S.Table> tables) => tables.Select(table => table.Id!.Value).DefaultIfEmpty().Max() + 1;

    /// <summary>Returns the name itself, or the name with a number when it is taken.</summary>
    public static string UniqueName(IEnumerable<S.Table> tables, string name)
    {
        var names = tables.Select(table => table.DisplayName!.Value!).ToHashSet(StringComparer.OrdinalIgnoreCase);
        var unique = name;
        for (var number = 1; names.Contains(unique); number++)
        {
            unique = $"{name}_{number}";
        }

        return unique;
    }

    public static CellArea AreaOf(S.Table table) => A1.Parse(table.Reference!.Value!);

    /// <summary>Changes the area and the area of the filter, which does not cover the totals row.</summary>
    public static void SetArea(S.Table table, CellArea area)
    {
        table.Reference = area.ToString();
        if (table.AutoFilter is { } filter)
        {
            filter.Reference = (area with { Bottom = area.Bottom - (int)(table.TotalsRowCount?.Value ?? 0) }).ToString();
        }
    }

    /// <summary>Deletes the definition of the table and keeps its cells.</summary>
    public static void Delete(Worksheet sheet, TableDefinitionPart part)
    {
        var id = sheet.Part.GetIdOfPart(part);
        if (sheet.Frame.GetFirstChild<S.TableParts>() is { } list)
        {
            list.Elements<S.TablePart>().Where(item => item.Id?.Value == id).ToList().ForEach(item => item.Remove());
            list.Count = (uint)list.ChildElements.Count;
            if (!list.HasChildren)
            {
                list.Remove();
            }
        }

        sheet.Part.DeletePart(part);
    }
}
