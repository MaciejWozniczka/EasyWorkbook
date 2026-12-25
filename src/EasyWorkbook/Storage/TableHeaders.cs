using System.Globalization;
using EasyWorkbook.Addressing;
using S = DocumentFormat.OpenXml.Spreadsheet;

namespace EasyWorkbook.Storage;

/// <summary>Excel reports a damaged file when header cells of a table differ from its column names.</summary>
internal static class TableHeaders
{
    /// <summary>Takes column names from the header cells and fills in empty or repeated ones.</summary>
    public static void Synchronize(Worksheet sheet)
    {
        foreach (var table in sheet.Part.TableDefinitionParts.Select(part => part.Table!))
        {
            if (table.HeaderRowCount?.Value == 0)
            {
                continue;
            }

            var area = A1.Parse(table.Reference!.Value!);
            var names = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            var column = area.Left;
            foreach (var item in table.TableColumns!.Elements<S.TableColumn>())
            {
                var cell = sheet.CellAt(area.Top, column++);
                var header = cell.PlainValue is { } value ? Convert.ToString(value, CultureInfo.InvariantCulture)! : string.Empty;
                var name = header.Length > 0 ? header : SharedStrings.Unescape(item.Name!.Value!);
                var unique = name;
                for (var number = 2; !names.Add(unique); number++)
                {
                    unique = name + number;
                }

                if (unique != cell.PlainValue as string)
                {
                    cell.SetContent(unique, null);
                }

                item.Name = SharedStrings.Escape(unique).Replace("\n", "_x000a_");
            }
        }
    }
}
