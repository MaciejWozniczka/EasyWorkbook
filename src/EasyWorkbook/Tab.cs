using System.Drawing;
using EasyWorkbook.Formatting;
using EasyWorkbook.Storage;
using S = DocumentFormat.OpenXml.Spreadsheet;

namespace EasyWorkbook;

/// <summary>The tab of a worksheet.</summary>
public sealed class Tab
{
    private readonly Worksheet _sheet;

    internal Tab(Worksheet sheet) => _sheet = sheet;

    /// <summary>Color of the tab; null for no color.</summary>
    public Color? Color
    {
        get => CellColor.Resolve(_sheet.Frame.SheetProperties?.TabColor, _sheet.Workbook.StyleRegistry.Theme);
        set
        {
            _sheet.Frame.GetOrAddChild<S.SheetProperties>().SetChild(value is { } color ? CellColor.Create<S.TabColor>(color) : null);
            _sheet.Workbook.Saved = false;
        }
    }
}
