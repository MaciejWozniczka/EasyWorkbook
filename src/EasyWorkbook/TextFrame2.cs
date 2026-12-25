using DocumentFormat.OpenXml;
using EasyWorkbook.Storage;
using A = DocumentFormat.OpenXml.Drawing;
using Xdr = DocumentFormat.OpenXml.Drawing.Spreadsheet;

namespace EasyWorkbook;

/// <summary>The place for text in a drawn shape.</summary>
public sealed class TextFrame2
{
    private readonly Workbook _workbook;
    private readonly Xdr.Shape _shape;

    internal TextFrame2(Workbook workbook, Xdr.Shape shape)
    {
        _workbook = workbook;
        _shape = shape;
    }

    /// <summary>The text.</summary>
    public TextRange2 TextRange => new(_workbook, _shape);
}

/// <summary>Text of a drawn shape.</summary>
public sealed class TextRange2
{
    private readonly Workbook _workbook;
    private readonly Xdr.Shape _shape;

    internal TextRange2(Workbook workbook, Xdr.Shape shape)
    {
        _workbook = workbook;
        _shape = shape;
    }

    /// <summary>The text. A line break is written as <c>\n</c>. New text gets the format of the first character of the old one.</summary>
    public string Text
    {
        get => string.Join('\n', Paragraphs.Select(paragraph => string.Concat(paragraph.Descendants<A.Text>().Select(item => item.Text))));
        set
        {
            ArgumentNullException.ThrowIfNull(value);
            var body = Body;
            var paragraph = Paragraphs.FirstOrDefault()?.ParagraphProperties;
            var characters = body.Descendants<A.RunProperties>().FirstOrDefault();
            body.RemoveAllChildren<A.Paragraph>();
            foreach (var line in value.ReplaceLineEndings("\n").Split('\n'))
            {
                var created = ShapeBuilder.Paragraph(line);
                if (paragraph is not null)
                {
                    created.ParagraphProperties = (A.ParagraphProperties)paragraph.CloneNode(true);
                }

                if (characters is not null && created.GetFirstChild<A.Run>() is { } run)
                {
                    run.RunProperties = (A.RunProperties)characters.CloneNode(true);
                }

                body.Append(created);
            }

            _workbook.Saved = false;
        }
    }

    /// <summary>Font of the text. Set it after the text.</summary>
    public ChartFont Font => new(_workbook, isNeeded => isNeeded ? Body : _shape.TextBody);

    private IEnumerable<A.Paragraph> Paragraphs => _shape.TextBody?.Elements<A.Paragraph>() ?? [];

    private OpenXmlCompositeElement Body => _shape.TextBody ??= new Xdr.TextBody(new A.BodyProperties(), new A.ListStyle(), ShapeBuilder.Paragraph(string.Empty));
}
