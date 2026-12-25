using System.Globalization;
using System.Xml;
using DocumentFormat.OpenXml.Packaging;
using EasyWorkbook.Addressing;
using EasyWorkbook.Formulas;
using S = DocumentFormat.OpenXml.Spreadsheet;

namespace EasyWorkbook.Storage;

/// <summary>
/// Streams a worksheet part. Cells go to <see cref="SheetData"/>; everything else becomes a small
/// <see cref="S.Worksheet"/> tree with an empty <c>sheetData</c>, so unknown content survives a round trip.
/// </summary>
internal static class SheetXml
{
    private const string SheetDataElement = "sheetData";

    public static (S.Worksheet Frame, SheetData Data) Load(WorksheetPart part, IReadOnlyList<object> sharedStrings)
    {
        var data = new SheetData();
        using var stream = part.GetStream(FileMode.Open, FileAccess.Read);
        using var reader = XmlReader.Create(stream, Xml.ReaderSettings);
        var frame = new StringWriter(CultureInfo.InvariantCulture);
        using (var writer = XmlWriter.Create(frame, new XmlWriterSettings { OmitXmlDeclaration = true }))
        {
            reader.MoveToContent();
            if (reader.NamespaceURI != Xml.Main)
            {
                throw new NotSupportedException("Files saved as \"Strict Open XML\" are not supported. Save as a regular .xlsx file.");
            }

            writer.WriteStartElement(reader.Prefix, reader.LocalName, reader.NamespaceURI);
            writer.WriteAttributes(reader, defattr: false);
            var isEmpty = reader.IsEmptyElement;
            reader.Read();
            while (!isEmpty && reader.NodeType != XmlNodeType.EndElement && !reader.EOF)
            {
                if (reader.NodeType == XmlNodeType.Element && reader.LocalName == SheetDataElement)
                {
                    writer.WriteElementString(reader.Prefix, SheetDataElement, Xml.Main, null);
                    using (var rows = reader.ReadSubtree())
                    {
                        new CellReader(rows, data, sharedStrings).Read();
                    }

                    reader.Read();
                }
                else
                {
                    writer.WriteNode(reader, defattr: false);
                }
            }

            writer.WriteEndElement();
        }

        DynamicArrays.MarkSpills(data);
        return (new S.Worksheet(frame.ToString()), data);
    }

    public static void Save(WorksheetPart part, S.Worksheet frame, SheetData data, SharedStringWriter strings)
    {
        DynamicArrays.RemoveBrokenSpills(data);
        using var reader = XmlReader.Create(new StringReader(frame.OuterXml), Xml.ReaderSettings);
        using var stream = part.GetStream(FileMode.Create, FileAccess.Write);
        using var writer = XmlWriter.Create(stream, Xml.WriterSettings);
        reader.MoveToContent();
        writer.WriteStartDocument(standalone: true);
        writer.WriteStartElement(reader.Prefix, reader.LocalName, reader.NamespaceURI);
        writer.WriteAttributes(reader, defattr: false);
        reader.Read();
        while (reader.NodeType != XmlNodeType.EndElement && !reader.EOF)
        {
            if (reader.NodeType == XmlNodeType.Element && reader.LocalName == SheetDataElement)
            {
                WriteRows(writer, data, strings);
                reader.Skip();
            }
            else
            {
                writer.WriteNode(reader, defattr: false);
            }
        }

        writer.WriteEndElement();
    }

    private static void WriteRows(XmlWriter writer, SheetData data, SharedStringWriter strings)
    {
        writer.WriteStartElement(SheetDataElement, Xml.Main);
        foreach (var (number, row) in data.Rows)
        {
            if (row.Cells.Count == 0 && !row.HasProperties)
            {
                continue;
            }

            writer.WriteStartElement("row", Xml.Main);
            writer.WriteAttributeString("r", number.ToString(CultureInfo.InvariantCulture));
            WriteRowProperties(writer, row);
            foreach (var (column, cell) in row.Cells)
            {
                WriteCell(writer, number, column, cell, strings);
            }

            writer.WriteEndElement();
        }

        writer.WriteEndElement();
    }

    private static void WriteRowProperties(XmlWriter writer, RowData row)
    {
        if (row.Style is { } style)
        {
            writer.WriteAttributeString("s", style.ToString(CultureInfo.InvariantCulture));
            writer.WriteAttributeString("customFormat", "1");
        }

        if (row.Height is { } height)
        {
            writer.WriteAttributeString("ht", height.ToString("R", CultureInfo.InvariantCulture));
        }

        if (row.IsCustomHeight)
        {
            writer.WriteAttributeString("customHeight", "1");
        }

        if (row.Hidden)
        {
            writer.WriteAttributeString("hidden", "1");
        }

        if (row.OutlineLevel > 0)
        {
            writer.WriteAttributeString("outlineLevel", row.OutlineLevel.ToString(CultureInfo.InvariantCulture));
        }

        if (row.Collapsed)
        {
            writer.WriteAttributeString("collapsed", "1");
        }
    }

    private static void WriteCell(XmlWriter writer, int row, int column, Cell cell, SharedStringWriter strings)
    {
        writer.WriteStartElement("c", Xml.Main);
        writer.WriteAttributeString("r", A1.CellName(row, column));
        if (cell.Style != 0)
        {
            writer.WriteAttributeString("s", cell.Style.ToString(CultureInfo.InvariantCulture));
        }

        var (type, text) = Encode(cell, strings);
        if (type is not null)
        {
            writer.WriteAttributeString("t", type);
        }

        if (cell.CellMetadata is not null)
        {
            writer.WriteAttributeString("cm", cell.CellMetadata);
        }

        if (cell.ValueMetadata is not null)
        {
            writer.WriteAttributeString("vm", cell.ValueMetadata);
        }

        WriteFormula(writer, cell.Formula);
        if (text is not null)
        {
            Xml.WriteText(writer, "v", text);
        }

        writer.WriteEndElement();
    }

    private static (string? Type, string? Text) Encode(Cell cell, SharedStringWriter strings) => cell.Value switch
    {
        null => (null, null),
        double number => (null, number.ToString("R", CultureInfo.InvariantCulture)),
        bool flag => ("b", flag ? "1" : "0"),
        XlCVError error => ("e", ErrorText.Format(error)),
        string text when cell.Formula is not null => ("str", text),
        { } text => ("s", strings.IndexOf(text).ToString(CultureInfo.InvariantCulture)),
    };

    private static void WriteFormula(XmlWriter writer, CellFormula? formula)
    {
        if (formula is null)
        {
            return;
        }

        if (formula.RawXml is not null)
        {
            using var reader = XmlReader.Create(new StringReader(formula.RawXml), Xml.ReaderSettings);
            writer.WriteNode(reader, defattr: false);
            return;
        }

        writer.WriteStartElement("f", Xml.Main);
        if (formula.ArrayReference is not null)
        {
            writer.WriteAttributeString("t", "array");
            writer.WriteAttributeString("ref", formula.ArrayReference);
        }

        writer.WriteString(FutureFunctions.AddPrefixes(formula.Text));
        writer.WriteEndElement();
    }

    /// <summary>Reads the rows of one <c>sheetData</c> element.</summary>
    private sealed class CellReader(XmlReader reader, SheetData data, IReadOnlyList<object> sharedStrings)
    {
        private readonly Dictionary<string, (string Text, int Row, int Column)> _sharedFormulas = [];
        private int _row;
        private int _column;

        public void Read()
        {
            while (reader.Read())
            {
                if (reader.NodeType != XmlNodeType.Element)
                {
                    continue;
                }

                if (reader.LocalName == "row")
                {
                    ReadRow();
                }
                else if (reader.LocalName == "c")
                {
                    ReadCell();
                }
            }
        }

        private void ReadRow()
        {
            _row = reader.GetAttribute("r") is { } number ? int.Parse(number, CultureInfo.InvariantCulture) : _row + 1;
            _column = 0;
            var row = data.GetOrAddRow(_row);
            row.Style = IsOn("customFormat") ? Number("s") : null;
            row.IsCustomHeight = IsOn("customHeight");
            row.Height = reader.GetAttribute("ht") is { } height
                ? double.Parse(height, CultureInfo.InvariantCulture)
                : null;
            row.Hidden = IsOn("hidden");
            row.OutlineLevel = (byte)(Number("outlineLevel") ?? 0);
            row.Collapsed = IsOn("collapsed");
        }

        private void ReadCell()
        {
            _column = reader.GetAttribute("r") is { } reference ? A1.Parse(reference).Left : _column + 1;
            var cell = new Cell
            {
                Style = Number("s") ?? 0,
                CellMetadata = reader.GetAttribute("cm"),
                ValueMetadata = reader.GetAttribute("vm"),
            };
            var type = reader.GetAttribute("t");
            data.Set(_row, _column, cell);
            if (reader.IsEmptyElement)
            {
                return;
            }

            reader.Read();
            while (reader.NodeType != XmlNodeType.EndElement)
            {
                switch (reader.NodeType == XmlNodeType.Element ? reader.LocalName : null)
                {
                    case "f":
                        cell.Formula = ReadFormula();
                        break;
                    case "v":
                        cell.Value = Decode(type, reader.ReadElementContentAsString());
                        break;
                    case "is":
                        cell.Value = SharedStrings.ParseItem(reader.ReadOuterXml());
                        break;
                    default:
                        reader.Skip();
                        break;
                }
            }
        }

        private CellFormula ReadFormula()
        {
            var type = reader.GetAttribute("t");
            if (type == "dataTable")
            {
                return new CellFormula(string.Empty, RawXml: reader.ReadOuterXml());
            }

            var range = reader.GetAttribute("ref");
            var sharedIndex = reader.GetAttribute("si");
            var text = FutureFunctions.RemovePrefixes(reader.ReadElementContentAsString());
            if (type != "shared" || sharedIndex is null)
            {
                return new CellFormula(text, type == "array" ? range : null);
            }

            if (text.Length > 0)
            {
                _sharedFormulas[sharedIndex] = (text, _row, _column);
                return new CellFormula(text);
            }

            var master = _sharedFormulas[sharedIndex];
            return new CellFormula(FormulaText.Shift(master.Text, _row - master.Row, _column - master.Column));
        }

        private object? Decode(string? type, string text) => type switch
        {
            "s" => sharedStrings[int.Parse(text, CultureInfo.InvariantCulture)],
            "str" => SharedStrings.Unescape(text),
            "b" => text is "1" or "true",
            "e" => ErrorText.Parse(text),
            "d" => DateTime.Parse(text, CultureInfo.InvariantCulture, DateTimeStyles.RoundtripKind).ToOADate(),
            _ => text.Length == 0 ? null : double.Parse(text, CultureInfo.InvariantCulture),
        };

        private bool IsOn(string attribute) => reader.GetAttribute(attribute) is "1" or "true";

        private uint? Number(string attribute) =>
            reader.GetAttribute(attribute) is { } text ? uint.Parse(text, CultureInfo.InvariantCulture) : null;
    }
}
