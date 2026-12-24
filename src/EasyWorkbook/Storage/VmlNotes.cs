using System.Globalization;
using System.Xml;
using System.Xml.Linq;
using DocumentFormat.OpenXml.Packaging;
using EasyWorkbook.Formulas;
using EasyWorkbook.Storage;
using S = DocumentFormat.OpenXml.Spreadsheet;

namespace EasyWorkbook.Storage;

/// <summary>The legacy VML drawing that holds the boxes of cell comments.</summary>
internal static class VmlNotes
{
    private static readonly XNamespace Excel = "urn:schemas-microsoft-com:office:excel";
    private static readonly XNamespace Vml = "urn:schemas-microsoft-com:vml";
    private static readonly XNamespace Office = "urn:schemas-microsoft-com:office:office";

    /// <summary>Adds the hidden box that Excel shows for a comment.</summary>
    public static void Add(Worksheet sheet, int row, int column)
    {
        var part = PartOf(sheet) ?? Create(sheet);
        var document = Load(part);
        var ids = document.Descendants(Vml + "shape").Select(item => (string?)item.Attribute("id")).ToHashSet();
        var number = 1025;
        while (ids.Contains($"_x0000_s{number}"))
        {
            number++;
        }

        document.Root!.Add(new XElement(
            Vml + "shape",
            new XAttribute("id", $"_x0000_s{number}"),
            new XAttribute("type", "#_x0000_t202"),
            new XAttribute("style", "position:absolute;margin-left:60pt;margin-top:1.5pt;width:108pt;height:60pt;z-index:1;visibility:hidden"),
            new XAttribute("fillcolor", "#ffffe1"),
            new XAttribute(Office + "insetmode", "auto"),
            new XElement(Vml + "fill", new XAttribute("color2", "#ffffe1")),
            new XElement(Vml + "shadow", new XAttribute("on", "t"), new XAttribute("color", "black"), new XAttribute("obscured", "t")),
            new XElement(Vml + "path", new XAttribute(Office + "connecttype", "none")),
            new XElement(Vml + "textbox", new XAttribute("style", "mso-direction-alt:auto"), new XElement("div", new XAttribute("style", "text-align:left"))),
            new XElement(
                Excel + "ClientData",
                new XAttribute("ObjectType", "Note"),
                new XElement(Excel + "MoveWithCells"),
                new XElement(Excel + "SizeWithCells"),
                new XElement(Excel + "Anchor", FormattableString.Invariant($"{column}, 15, {Math.Max(0, row - 2)}, 10, {column + 2}, 31, {row + 3}, 9")),
                new XElement(Excel + "AutoFill", "False"),
                new XElement(Excel + "Row", row - 1),
                new XElement(Excel + "Column", column - 1))));
        Save(part, document);
    }

    public static void Remove(Worksheet sheet, int row, int column)
    {
        if (PartOf(sheet) is not { } part)
        {
            return;
        }

        var document = Load(part);
        document.Descendants(Excel + "ClientData")
            .Where(item => (string?)item.Attribute("ObjectType") == "Note"
                && (int?)item.Element(Excel + "Row") == row - 1 && (int?)item.Element(Excel + "Column") == column - 1)
            .Select(item => item.Parent)
            .ToList()
            .ForEach(shape => shape!.Remove());
        Save(part, document);
    }

    private static VmlDrawingPart? PartOf(Worksheet sheet) =>
        sheet.Frame.GetFirstChild<S.LegacyDrawing>()?.Id?.Value is { } id ? (VmlDrawingPart)sheet.Part.GetPartById(id) : null;

    private static VmlDrawingPart Create(Worksheet sheet)
    {
        var part = sheet.Part.AddNewPart<VmlDrawingPart>();
        Save(part, new XDocument(new XElement(
            "xml",
            new XAttribute(XNamespace.Xmlns + "v", Vml),
            new XAttribute(XNamespace.Xmlns + "o", Office),
            new XAttribute(XNamespace.Xmlns + "x", Excel),
            new XElement(Office + "shapelayout", new XAttribute(Vml + "ext", "edit"),
                new XElement(Office + "idmap", new XAttribute(Vml + "ext", "edit"), new XAttribute("data", "1"))),
            new XElement(Vml + "shapetype",
                new XAttribute("id", "_x0000_t202"),
                new XAttribute("coordsize", "21600,21600"),
                new XAttribute(Office + "spt", "202"),
                new XAttribute("path", "m,l,21600r21600,l21600,xe"),
                new XElement(Vml + "stroke", new XAttribute("joinstyle", "miter")),
                new XElement(Vml + "path", new XAttribute("gradientshapeok", "t"), new XAttribute(Office + "connecttype", "rect"))))));
        sheet.Frame.GetOrAddChild<S.LegacyDrawing>().Id = sheet.Part.GetIdOfPart(part);
        return part;
    }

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
