using System.Globalization;
using System.Text;
using System.Text.RegularExpressions;
using System.Xml;
using DocumentFormat.OpenXml.Packaging;
using S = DocumentFormat.OpenXml.Spreadsheet;

namespace EasyWorkbook.Storage;

/// <summary>Reads the shared string table on open and builds a fresh one on save.</summary>
internal static partial class SharedStrings
{
    public static List<object> Read(WorkbookPart workbookPart)
    {
        var strings = new List<object>();
        if (workbookPart.SharedStringTablePart is not { } part)
        {
            return strings;
        }

        using var stream = part.GetStream(FileMode.Open, FileAccess.Read);
        using var reader = XmlReader.Create(stream, Xml.ReaderSettings);
        reader.MoveToContent();
        reader.Read();
        while (!reader.EOF)
        {
            if (reader.NodeType == XmlNodeType.Element && reader.LocalName == "si")
            {
                strings.Add(ParseItem(reader.ReadOuterXml()));
            }
            else
            {
                reader.Read();
            }
        }

        return strings;
    }

    /// <summary>Turns an <c>si</c> or <c>is</c> element into a string or <see cref="RichText"/>.</summary>
    public static object ParseItem(string xml)
    {
        using var reader = XmlReader.Create(new StringReader(xml), Xml.ReaderSettings);
        var text = new StringBuilder();
        var isRich = false;
        reader.MoveToContent();
        var isInline = reader.LocalName == "is";
        reader.Read();
        while (!reader.EOF)
        {
            if (reader.NodeType != XmlNodeType.Element)
            {
                reader.Read();
                continue;
            }

            switch (reader.LocalName)
            {
                case "t":
                    text.Append(reader.ReadElementContentAsString());
                    break;
                case "rPh":
                    isRich = true;
                    reader.Skip();
                    break;
                default:
                    isRich |= reader.LocalName == "r";
                    reader.Read();
                    break;
            }
        }

        var plain = Unescape(text.ToString());
        if (!isRich)
        {
            return plain;
        }

        // Strings stored inside a cell join the shared ones on save, where the element has another name.
        return new RichText(plain, isInline ? new S.SharedStringItem { InnerXml = new S.InlineString(xml).InnerXml }.OuterXml : xml);
    }

    public static string Unescape(string text) =>
        text.Contains("_x", StringComparison.Ordinal)
            ? EscapedCharacter().Replace(text, match =>
                ((char)int.Parse(match.ValueSpan.Slice(2, 4), NumberStyles.HexNumber, CultureInfo.InvariantCulture)).ToString())
            : text;

    /// <summary>Encodes characters that XML cannot hold the way Excel does: <c>_x0007_</c>.</summary>
    public static string Escape(string text)
    {
        if (!text.Contains("_x", StringComparison.Ordinal) && !text.Any(NeedsEscape))
        {
            return text;
        }

        var result = new StringBuilder(EscapedCharacter().Replace(text, match => "_x005F" + match.Value));
        for (var index = result.Length - 1; index >= 0; index--)
        {
            var character = result[index];
            if (NeedsEscape(character) && !IsPaired(result, index))
            {
                result.Remove(index, 1).Insert(index, $"_x{(int)character:X4}_");
            }
        }

        return result.ToString();
    }

    private static bool NeedsEscape(char character) =>
        character is < ' ' and not ('\t' or '\n') or '\uFFFE' or '\uFFFF' || char.IsSurrogate(character);

    private static bool IsPaired(StringBuilder text, int index) =>
        (char.IsHighSurrogate(text[index]) && index + 1 < text.Length && char.IsLowSurrogate(text[index + 1]))
        || (char.IsLowSurrogate(text[index]) && index > 0 && char.IsHighSurrogate(text[index - 1]));

    [GeneratedRegex("_x[0-9A-Fa-f]{4}_", RegexOptions.CultureInvariant)]
    private static partial Regex EscapedCharacter();
}

/// <summary>Collects the strings used by the cells while they are being saved.</summary>
internal sealed class SharedStringWriter
{
    private readonly Dictionary<object, int> _indexes = [];
    private readonly List<object> _items = [];
    private int _uses;

    public int IndexOf(object text)
    {
        _uses++;
        if (!_indexes.TryGetValue(text, out var index))
        {
            index = _items.Count;
            _items.Add(text);
            _indexes.Add(text, index);
        }

        return index;
    }

    public void Save(WorkbookPart workbookPart)
    {
        if (_items.Count == 0)
        {
            if (workbookPart.SharedStringTablePart is { } unused)
            {
                workbookPart.DeletePart(unused);
            }

            return;
        }

        var part = workbookPart.SharedStringTablePart ?? workbookPart.AddNewPart<SharedStringTablePart>();
        using var stream = part.GetStream(FileMode.Create, FileAccess.Write);
        using var writer = XmlWriter.Create(stream, Xml.WriterSettings);
        writer.WriteStartDocument(standalone: true);
        writer.WriteStartElement("sst", Xml.Main);
        writer.WriteAttributeString("count", _uses.ToString(CultureInfo.InvariantCulture));
        writer.WriteAttributeString("uniqueCount", _items.Count.ToString(CultureInfo.InvariantCulture));
        foreach (var item in _items)
        {
            if (item is RichText rich)
            {
                using var reader = XmlReader.Create(new StringReader(rich.Xml), Xml.ReaderSettings);
                writer.WriteNode(reader, defattr: false);
                continue;
            }

            writer.WriteStartElement("si", Xml.Main);
            Xml.WriteText(writer, "t", (string)item);
            writer.WriteEndElement();
        }

        writer.WriteEndElement();
    }
}
