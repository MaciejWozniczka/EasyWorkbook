using System.Globalization;
using EasyWorkbook.Formulas;
using S = DocumentFormat.OpenXml.Spreadsheet;

namespace EasyWorkbook.Storage;

/// <summary>Excel reports a damaged file when header cells of a table differ from its column names.</summary>
internal static class TableHeaders
{
    public static string NameOf(S.TableColumn column) => SharedStrings.Unescape(column.Name!.Value!);

    /// <summary>Takes column names from the header cells and fills in empty or repeated ones.</summary>
    public static void Synchronize(Worksheet sheet)
    {
        foreach (var table in Tables.In([sheet.Part]))
        {
            var area = Tables.AreaOf(table);
            if (table.InsertRow?.Value == true && sheet.Data.HasContent(area with { Top = area.Bottom }))
            {
                table.InsertRow = null;
            }

            if (table.HeaderRowCount?.Value == 0)
            {
                continue;
            }

            var names = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            var column = area.Left;
            foreach (var item in table.TableColumns!.Elements<S.TableColumn>())
            {
                var cell = sheet.CellAt(area.Top, column++);
                var header = cell.PlainValue is { } value ? Convert.ToString(value, CultureInfo.InvariantCulture)! : string.Empty;
                var name = header.Length > 0 ? header : NameOf(item);
                var unique = name;
                for (var number = 2; !names.Add(unique); number++)
                {
                    unique = name + number;
                }

                if (unique != cell.PlainValue as string)
                {
                    cell.SetContent(unique, null);
                }

                Rename(sheet, table, item, unique);
            }
        }
    }

    /// <summary>Changes the name of a column, also in formulas.</summary>
    public static void Rename(Worksheet sheet, S.Table table, S.TableColumn column, string name)
    {
        var oldName = NameOf(column);
        if (oldName == name)
        {
            return;
        }

        column.Name = SharedStrings.Escape(name).Replace("\n", "_x000a_");
        WorkbookReferences.RewriteFormulas(
            sheet.Workbook, (formula, _) => TableReferences.RenameColumn(formula, table.DisplayName!.Value!, oldName, name));
    }
}
