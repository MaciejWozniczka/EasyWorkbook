using A = DocumentFormat.OpenXml.Drawing;
using Xdr = DocumentFormat.OpenXml.Drawing.Spreadsheet;

namespace EasyWorkbook.Storage;

/// <summary>Creates drawn shapes with the default look of Excel.</summary>
internal static class ShapeBuilder
{
    /// <summary>11 points, as in Excel. Without it text would have the default size of drawings, 18 points.</summary>
    private const int FontSize = 1100;

    private static readonly EnumMap<MsoAutoShapeType, A.ShapeTypeValues> Geometries = new(
        (MsoAutoShapeType.msoShapeRectangle, A.ShapeTypeValues.Rectangle),
        (MsoAutoShapeType.msoShapeRoundedRectangle, A.ShapeTypeValues.RoundRectangle),
        (MsoAutoShapeType.msoShapeOval, A.ShapeTypeValues.Ellipse),
        (MsoAutoShapeType.msoShapeDiamond, A.ShapeTypeValues.Diamond),
        (MsoAutoShapeType.msoShapeIsoscelesTriangle, A.ShapeTypeValues.Triangle),
        (MsoAutoShapeType.msoShapeRightArrow, A.ShapeTypeValues.RightArrow),
        (MsoAutoShapeType.msoShapeLeftArrow, A.ShapeTypeValues.LeftArrow),
        (MsoAutoShapeType.msoShapeUpArrow, A.ShapeTypeValues.UpArrow),
        (MsoAutoShapeType.msoShapeDownArrow, A.ShapeTypeValues.DownArrow));

    private static readonly EnumMap<MsoTextOrientation, A.TextVerticalValues> Orientations = new(
        (MsoTextOrientation.msoTextOrientationHorizontal, A.TextVerticalValues.Horizontal),
        (MsoTextOrientation.msoTextOrientationUpward, A.TextVerticalValues.Vertical270),
        (MsoTextOrientation.msoTextOrientationDownward, A.TextVerticalValues.Vertical));

    public static A.ShapeTypeValues Geometry(MsoAutoShapeType type) => Geometries[type];

    public static Xdr.Shape Create(Xdr.NonVisualDrawingProperties properties, A.ShapeTypeValues geometry) => Create(
        properties,
        new Xdr.NonVisualShapeDrawingProperties(),
        Properties(geometry),
        new Xdr.ShapeStyle(
            new A.LineReference(new A.SchemeColor(new A.Shade { Val = 50000 }) { Val = A.SchemeColorValues.Accent1 }) { Index = 2 },
            new A.FillReference(new A.SchemeColor { Val = A.SchemeColorValues.Accent1 }) { Index = 1 },
            new A.EffectReference(new A.SchemeColor { Val = A.SchemeColorValues.Accent1 }) { Index = 0 },
            new A.FontReference(new A.SchemeColor { Val = A.SchemeColorValues.Light1 }) { Index = A.FontCollectionIndexValues.Minor }),
        new Xdr.TextBody(
            new A.BodyProperties { VerticalOverflow = A.TextVerticalOverflowValues.Clip, HorizontalOverflow = A.TextHorizontalOverflowValues.Clip, Anchor = A.TextAnchoringTypeValues.Center },
            new A.ListStyle(),
            Paragraph(string.Empty)));

    /// <summary>A white box with a thin border and dark text.</summary>
    public static Xdr.Shape CreateTextBox(Xdr.NonVisualDrawingProperties properties, MsoTextOrientation orientation)
    {
        var look = Properties(A.ShapeTypeValues.Rectangle);
        look.Append(
            new A.SolidFill(new A.SchemeColor { Val = A.SchemeColorValues.Light1 }),
            new A.Outline(new A.SolidFill(new A.SchemeColor(new A.Shade { Val = 50000 }) { Val = A.SchemeColorValues.Light1 })) { Width = 9525 });
        return Create(
            properties,
            new Xdr.NonVisualShapeDrawingProperties { TextBox = true },
            look,
            new Xdr.ShapeStyle(
                new A.LineReference(NoColor()) { Index = 0 },
                new A.FillReference(NoColor()) { Index = 0 },
                new A.EffectReference(NoColor()) { Index = 0 },
                new A.FontReference(new A.SchemeColor { Val = A.SchemeColorValues.Dark1 }) { Index = A.FontCollectionIndexValues.Minor }),
            new Xdr.TextBody(
                new A.BodyProperties
                {
                    Vertical = Orientations[orientation],
                    VerticalOverflow = A.TextVerticalOverflowValues.Clip,
                    HorizontalOverflow = A.TextHorizontalOverflowValues.Clip,
                    Wrap = A.TextWrappingValues.Square,
                    Anchor = A.TextAnchoringTypeValues.Top,
                },
                new A.ListStyle(),
                new A.Paragraph(new A.EndParagraphRunProperties { Language = "en-US", FontSize = FontSize })));

        static A.RgbColorModelPercentage NoColor() => new() { RedPortion = 0, GreenPortion = 0, BluePortion = 0 };
    }

    private static Xdr.ShapeProperties Properties(A.ShapeTypeValues geometry) => new(
        new A.Transform2D(new A.Offset { X = 0, Y = 0 }, new A.Extents { Cx = 0, Cy = 0 }),
        new A.PresetGeometry(new A.AdjustValueList()) { Preset = geometry });

    private static Xdr.Shape Create(
        Xdr.NonVisualDrawingProperties properties,
        Xdr.NonVisualShapeDrawingProperties kind,
        Xdr.ShapeProperties look,
        Xdr.ShapeStyle style,
        Xdr.TextBody text) => new(new Xdr.NonVisualShapeProperties(properties, kind), look, style, text)
        {
            Macro = string.Empty,
            TextLink = string.Empty,
        };

    /// <summary>A centered line of text.</summary>
    public static A.Paragraph Paragraph(string text)
    {
        var paragraph = new A.Paragraph(new A.ParagraphProperties { Alignment = A.TextAlignmentTypeValues.Center });
        paragraph.Append(text.Length == 0
            ? new A.EndParagraphRunProperties { Language = "en-US", FontSize = FontSize }
            : new A.Run(new A.RunProperties { Language = "en-US", FontSize = FontSize }, new A.Text(text)));
        return paragraph;
    }
}
