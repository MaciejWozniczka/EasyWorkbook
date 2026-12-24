using System.Text;
using System.Xml;

namespace EasyWorkbook.Storage;

/// <summary>Shared XML settings and helpers.</summary>
internal static class Xml
{
    public const string Main = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";

    public static XmlReaderSettings ReaderSettings { get; } = new()
    {
        DtdProcessing = DtdProcessing.Prohibit,
        XmlResolver = null,
        IgnoreComments = true,
    };

    public static XmlWriterSettings WriterSettings { get; } = new() { Encoding = new UTF8Encoding(false) };

    public static void WriteText(XmlWriter writer, string element, string text)
    {
        var escaped = SharedStrings.Escape(text);
        writer.WriteStartElement(element, Main);
        if (escaped.Length > 0 && (char.IsWhiteSpace(escaped[0]) || char.IsWhiteSpace(escaped[^1]) || escaped.Contains('\n')))
        {
            writer.WriteAttributeString("xml", "space", null, "preserve");
        }

        writer.WriteString(escaped);
        writer.WriteEndElement();
    }
}
