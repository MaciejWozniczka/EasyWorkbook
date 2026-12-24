using DocumentFormat.OpenXml;
using EasyWorkbook.Addressing;
using EasyWorkbook.Charts;
using EasyWorkbook.Storage;
using A = DocumentFormat.OpenXml.Drawing;
using C = DocumentFormat.OpenXml.Drawing.Charts;

namespace EasyWorkbook;

/// <summary>Title of a chart or an axis.</summary>
public sealed class ChartTitle
{
    private readonly Workbook _workbook;
    private readonly C.Title _title;

    internal ChartTitle(Workbook workbook, C.Title title)
    {
        _workbook = workbook;
        _title = title;
    }

    /// <summary>
    /// The text. A line break is written as <c>\n</c>, and a formula such as <c>"=Data!$A$1"</c> takes the text from a cell.
    /// An empty string means that Excel makes the text.
    /// </summary>
    public string Text
    {
        get => _title.ChartText switch
        {
            { StringReference.Formula.Text: { } formula } => RangeAddress.FromFormula(_workbook, formula)?.Text ?? "=" + formula,
            { RichText: { } rich } => string.Join(
                '\n', rich.Elements<A.Paragraph>().Select(paragraph => string.Concat(paragraph.Descendants<A.Text>().Select(item => item.Text)))),
            _ => string.Empty,
        };

        set
        {
            ArgumentNullException.ThrowIfNull(value);
            var font = Paragraphs(_title)?.GetFirstChild<A.Paragraph>()?.ParagraphProperties;
            _title.ChartText = null;
            _title.RemoveAllChildren<C.TextProperties>();
            if (value.Length > 0 && value[0] != '=')
            {
                var rich = new C.RichText(new A.BodyProperties(), new A.ListStyle());
                rich.Append(value.ReplaceLineEndings("\n").Split('\n').Select(line => CreateParagraph(line, font)));
                _title.ChartText = new C.ChartText(rich);
            }
            else
            {
                _title.ChartText = value.Length == 0 ? null : new C.ChartText(new C.StringReference(new C.Formula(value[1..])));
                _title.AddChild(new C.TextProperties(new A.BodyProperties(), new A.ListStyle(), CreateParagraph(null, font)));
            }

            _workbook.Saved = false;
        }
    }

    /// <summary>Font.</summary>
    public ChartFont Font => new(_workbook, isNeeded =>
    {
        if (isNeeded && Paragraphs(_title) is null)
        {
            _title.AddChild(ChartBuilder.Text(size: 14, ChartBuilder.TextGray));
        }

        return Paragraphs(_title);
    });

    /// <summary>Fill and border.</summary>
    public ChartFormat Format => ShapeProperties.FormatOf(_workbook, _title);

    /// <summary>When true, the title is drawn over the chart.</summary>
    public bool Overlay
    {
        get => _title.Overlay is { } overlay && (overlay.Val?.Value ?? true);
        set
        {
            _title.Overlay = new C.Overlay { Val = value };
            _workbook.Saved = false;
        }
    }

    private static OpenXmlCompositeElement? Paragraphs(C.Title title) =>
        title.ChartText?.RichText ?? (OpenXmlCompositeElement?)title.GetFirstChild<C.TextProperties>();

    private static A.Paragraph CreateParagraph(string? text, A.ParagraphProperties? font)
    {
        var paragraph = new A.Paragraph();
        if (font is not null)
        {
            paragraph.Append(font.CloneNode(true));
        }

        paragraph.Append(text is null
            ? new A.EndParagraphRunProperties { Language = "en-US" }
            : new A.Run(new A.RunProperties { Language = "en-US" }, new A.Text(text)));
        return paragraph;
    }
}

/// <summary>Legend of a chart.</summary>
public sealed class Legend
{
    private static readonly EnumMap<XlLegendPosition, C.LegendPositionValues> Positions = new(
        (XlLegendPosition.xlLegendPositionRight, C.LegendPositionValues.Right),
        (XlLegendPosition.xlLegendPositionBottom, C.LegendPositionValues.Bottom),
        (XlLegendPosition.xlLegendPositionLeft, C.LegendPositionValues.Left),
        (XlLegendPosition.xlLegendPositionTop, C.LegendPositionValues.Top),
        (XlLegendPosition.xlLegendPositionCorner, C.LegendPositionValues.TopRight));

    private readonly Workbook _workbook;
    private readonly C.Legend _legend;

    internal Legend(Workbook workbook, C.Legend legend)
    {
        _workbook = workbook;
        _legend = legend;
    }

    /// <summary>Position.</summary>
    public XlLegendPosition Position
    {
        get => Positions.Read(_legend.LegendPosition?.Val?.Value);
        set
        {
            _legend.LegendPosition = new C.LegendPosition { Val = Positions[value] };
            _workbook.Saved = false;
        }
    }

    /// <summary>Font.</summary>
    public ChartFont Font => ShapeProperties.FontOf(_workbook, _legend);

    /// <summary>Fill and border.</summary>
    public ChartFormat Format => ShapeProperties.FormatOf(_workbook, _legend);
}

/// <summary>The whole area of a chart.</summary>
public sealed class ChartArea
{
    private readonly Workbook _workbook;
    private readonly C.ChartSpace _space;

    internal ChartArea(Workbook workbook, C.ChartSpace space)
    {
        _workbook = workbook;
        _space = space;
    }

    /// <summary>Font of all texts that do not have their own.</summary>
    public ChartFont Font => ShapeProperties.FontOf(_workbook, _space);

    /// <summary>Fill and border.</summary>
    public ChartFormat Format => new(
        _workbook, isNeeded => isNeeded ? _space.GetOrAddChild<C.ShapeProperties>() : _space.GetFirstChild<C.ShapeProperties>());
}

/// <summary>The area inside the axes.</summary>
public sealed class PlotArea
{
    private readonly Workbook _workbook;
    private readonly C.PlotArea _element;

    internal PlotArea(Workbook workbook, C.PlotArea element)
    {
        _workbook = workbook;
        _element = element;
    }

    /// <summary>Fill and border.</summary>
    public ChartFormat Format => new(
        _workbook, isNeeded => isNeeded ? _element.GetOrAddChild<C.ShapeProperties>() : _element.GetFirstChild<C.ShapeProperties>());
}
