using System.Globalization;
using System.Xml;
using System.Xml.Linq;
using DocumentFormat.OpenXml.Packaging;
using EasyWorkbook.Formulas;

namespace EasyWorkbook.Storage;

/// <summary>The legacy VML drawing that holds the boxes of cell comments.</summary>
internal static class VmlNotes
{
    private static readonly XNamespace Excel = "urn:schemas-microsoft-com:office:excel";

    public static void Apply(VmlDrawingPart part, StructuralEdit edit)
    {
        var document = Load(part);
        foreach (var data in document.Descendants(Excel + "ClientData").Where(item => (string?)item.Attribute("ObjectType") == "Note").ToList())
        {
            var row = data.Element(Excel + "Row");
            var column = data.Element(Excel + "Column");
            if (row is null || column is null)
            {
                continue;
            }

            var cell = Addressing.CellArea.Cell((int)row + 1, (int)column + 1);
            if (edit.Apply(cell) is not { } moved)
            {
                data.Parent!.Remove();
                continue;
            }

            row.Value = (moved.Top - 1).ToString(CultureInfo.InvariantCulture);
            column.Value = (moved.Left - 1).ToString(CultureInfo.InvariantCulture);
            if (data.Element(Excel + "Anchor") is { } anchor)
            {
                anchor.Value = MoveAnchor(anchor.Value, moved.Top - cell.Top, moved.Left - cell.Left);
            }
        }

        Save(part, document);
    }

    public static XDocument Load(VmlDrawingPart part)
    {
        using var stream = part.GetStream(FileMode.Open, FileAccess.Read);
        using var reader = XmlReader.Create(stream, Xml.ReaderSettings);
        return XDocument.Load(reader);
    }

    public static void Save(VmlDrawingPart part, XDocument document)
    {
        using var stream = part.GetStream(FileMode.Create, FileAccess.Write);
        document.Save(stream, SaveOptions.DisableFormatting);
    }

    /// <summary>The anchor lists left column, offset, top row, offset, right column, offset, bottom row, offset.</summary>
    private static string MoveAnchor(string anchor, int rows, int columns)
    {
        var parts = anchor.Split(',').Select(part => int.Parse(part, CultureInfo.InvariantCulture)).ToArray();
        if (parts.Length != 8)
        {
            return anchor;
        }

        parts[0] += columns;
        parts[4] += columns;
        parts[2] += rows;
        parts[6] += rows;
        return string.Join(", ", parts);
    }
}
