using System.Text;
using System.Xml;
using DocumentFormat.OpenXml;
using S = DocumentFormat.OpenXml.Spreadsheet;

namespace EasyWorkbook.Storage;

/// <summary>A string with formatting inside the cell, kept as its original shared string XML.</summary>
internal sealed record RichText(string Text, string Xml)
{
    public List<TextRun> ToRuns()
    {
        var item = new S.SharedStringItem(Xml);
        return item.ChildElements.Select(child => child switch
        {
            S.Text text => new TextRun(SharedStrings.Unescape(text.Text), null),
            S.Run run => new TextRun(SharedStrings.Unescape(run.Text?.Text ?? string.Empty), run.RunProperties is { } format ? ToFont(format) : null),
            _ => null,
        }).OfType<TextRun>().ToList();
    }

    /// <summary>Returns rich text, or a plain string when no run has a format, or null for an empty text.</summary>
    public static object? FromRuns(IEnumerable<TextRun> runs)
    {
        var joined = new List<TextRun>();
        foreach (var run in runs.Where(run => run.Text.Length > 0))
        {
            if (joined.Count > 0 && Equals(joined[^1].Font?.OuterXml, run.Font?.OuterXml))
            {
                joined[^1] = joined[^1] with { Text = joined[^1].Text + run.Text };
            }
            else
            {
                joined.Add(run);
            }
        }

        var plain = string.Concat(joined.Select(run => run.Text));
        if (joined.TrueForAll(run => run.Font is null))
        {
            return plain.Length == 0 ? null : plain;
        }

        var xml = new StringBuilder();
        using (var writer = XmlWriter.Create(xml, new XmlWriterSettings { OmitXmlDeclaration = true }))
        {
            writer.WriteStartElement("si", Storage.Xml.Main);
            foreach (var run in joined)
            {
                writer.WriteStartElement("r", Storage.Xml.Main);
                if (run.Font is not null)
                {
                    ToProperties(run.Font).WriteTo(writer);
                }

                Storage.Xml.WriteText(writer, "t", run.Text);
                writer.WriteEndElement();
            }

            writer.WriteEndElement();
        }

        return new RichText(plain, xml.ToString());
    }

    /// <summary>The same properties have other names in fonts of cells.</summary>
    private static S.Font ToFont(S.RunProperties properties) => new(properties.ChildElements.Select(child => child switch
    {
        S.RunFont name => new S.FontName { Val = name.Val?.Value },
        S.FontFamily family => new S.FontFamilyNumbering { Val = family.Val?.Value },
        _ => child.CloneNode(true),
    }));

    private static S.RunProperties ToProperties(S.Font font) => new(font.ChildElements.Select(child => child switch
    {
        S.FontName name => new S.RunFont { Val = name.Val?.Value },
        S.FontFamilyNumbering family => new S.FontFamily { Val = family.Val?.Value },
        _ => child.CloneNode(true),
    }));
}

/// <summary>Characters with the same format. Without a font, they have the one of the cell.</summary>
internal sealed record TextRun(string Text, S.Font? Font)
{
    public static List<TextRun> Slice(List<TextRun> runs, int start, int end)
    {
        var slice = new List<TextRun>();
        var position = 0;
        foreach (var run in runs)
        {
            var (first, last) = (Math.Max(start, position), Math.Min(end, position + run.Text.Length));
            if (first < last)
            {
                slice.Add(run with { Text = run.Text[(first - position)..(last - position)] });
            }

            position += run.Text.Length;
        }

        return slice;
    }

    public TextRun WithFont(S.Font cellFont, Action<S.Font> change)
    {
        var font = (S.Font)(Font ?? cellFont).CloneNode(true);
        change(font);
        return this with { Font = font };
    }
}
