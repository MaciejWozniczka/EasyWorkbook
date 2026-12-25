using A = DocumentFormat.OpenXml.Drawing;
using Xdr = DocumentFormat.OpenXml.Drawing.Spreadsheet;

namespace EasyWorkbook.Storage;

/// <summary>Creates drawn shapes with the default look of Excel.</summary>
internal static class ShapeBuilder
{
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

    public static A.ShapeTypeValues Geometry(MsoAutoShapeType type) => Geometries[type];

    public static Xdr.Shape Create(Xdr.NonVisualDrawingProperties properties, A.ShapeTypeValues geometry) => new(
        new Xdr.NonVisualShapeProperties(properties, new Xdr.NonVisualShapeDrawingProperties()),
        new Xdr.ShapeProperties(
            new A.Transform2D(new A.Offset { X = 0, Y = 0 }, new A.Extents { Cx = 0, Cy = 0 }),
            new A.PresetGeometry(new A.AdjustValueList()) { Preset = geometry }),
        new Xdr.ShapeStyle(
            new A.LineReference(new A.SchemeColor(new A.Shade { Val = 50000 }) { Val = A.SchemeColorValues.Accent1 }) { Index = 2 },
            new A.FillReference(new A.SchemeColor { Val = A.SchemeColorValues.Accent1 }) { Index = 1 },
            new A.EffectReference(new A.SchemeColor { Val = A.SchemeColorValues.Accent1 }) { Index = 0 },
            new A.FontReference(new A.SchemeColor { Val = A.SchemeColorValues.Light1 }) { Index = A.FontCollectionIndexValues.Minor }),
        new Xdr.TextBody(
            new A.BodyProperties { VerticalOverflow = A.TextVerticalOverflowValues.Clip, HorizontalOverflow = A.TextHorizontalOverflowValues.Clip, Anchor = A.TextAnchoringTypeValues.Center },
            new A.ListStyle(),
            Paragraph(string.Empty)))
    {
        Macro = string.Empty,
        TextLink = string.Empty,
    };

    /// <summary>A centered line of text.</summary>
    public static A.Paragraph Paragraph(string text)
    {
        var paragraph = new A.Paragraph(new A.ParagraphProperties { Alignment = A.TextAlignmentTypeValues.Center });
        paragraph.Append(text.Length == 0
            ? new A.EndParagraphRunProperties { Language = "en-US" }
            : new A.Run(new A.RunProperties { Language = "en-US" }, new A.Text(text)));
        return paragraph;
    }
}
