using DocumentFormat.OpenXml.Packaging;
using EasyWorkbook.Charts;
using EasyWorkbook.Storage;
using A = DocumentFormat.OpenXml.Drawing;
using C = DocumentFormat.OpenXml.Drawing.Charts;
using Xdr = DocumentFormat.OpenXml.Drawing.Spreadsheet;

namespace EasyWorkbook;

/// <summary>Charts of a worksheet.</summary>
public sealed class ChartObjects : VbaNamedCollection<ChartObject>
{
    private readonly Worksheet _sheet;

    internal ChartObjects(Worksheet sheet) => _sheet = sheet;

    private protected override IReadOnlyList<ChartObject> Items =>
        _sheet.Shapes.Where(shape => shape.HasChart).Select(shape => new ChartObject(shape)).ToList();

    /// <summary>Adds an empty chart. Fill it with <see cref="Chart.SetSourceData"/> or <see cref="SeriesCollection.NewSeries"/>.</summary>
    /// <param name="Left">Distance in points from the left edge of the sheet, for example <c>Range["E2"].Left</c>.</param>
    /// <param name="Top">Distance in points from the top edge of the sheet.</param>
    /// <param name="Width">Width in points.</param>
    /// <param name="Height">Height in points.</param>
    public ChartObject Add(double Left, double Top, double Width, double Height)
    {
        var shapes = _sheet.Shapes;
        var part = shapes.DrawingsPart.AddNewPart<ChartPart>();
        part.ChartSpace = ChartBuilder.CreateSpace();
        var frame = new Xdr.GraphicFrame(
            new Xdr.NonVisualGraphicFrameProperties(shapes.NewProperties("Chart"), new Xdr.NonVisualGraphicFrameDrawingProperties()),
            new Xdr.Transform(new A.Offset { X = 0, Y = 0 }, new A.Extents { Cx = 0, Cy = 0 }),
            new A.Graphic(new A.GraphicData(new C.ChartReference { Id = shapes.DrawingsPart.GetIdOfPart(part) })
            {
                Uri = "http://schemas.openxmlformats.org/drawingml/2006/chart",
            }))
        {
            Macro = string.Empty,
        };
        return new ChartObject(shapes.Add(frame, new ShapeBounds(Left, Top, Width, Height), XlPlacement.xlMoveAndSize));
    }

    private protected override string NameOf(ChartObject item) => item.Name;
}

/// <summary>The frame of a chart on a worksheet.</summary>
public sealed class ChartObject
{
    internal ChartObject(Shape shape) => ShapeRange = shape;

    /// <summary>The chart.</summary>
    public Chart Chart => ShapeRange.Chart;

    /// <summary>The frame as a drawing, with members such as Placement and AlternativeText.</summary>
    public Shape ShapeRange { get; }

    /// <summary>Name of the chart.</summary>
    public string Name
    {
        get => ShapeRange.Name;
        set => ShapeRange.Name = value;
    }

    /// <summary>Distance in points from the left edge of the sheet.</summary>
    public double Left
    {
        get => ShapeRange.Left;
        set => ShapeRange.Left = value;
    }

    /// <summary>Distance in points from the top edge of the sheet.</summary>
    public double Top
    {
        get => ShapeRange.Top;
        set => ShapeRange.Top = value;
    }

    /// <summary>Width in points.</summary>
    public double Width
    {
        get => ShapeRange.Width;
        set => ShapeRange.Width = value;
    }

    /// <summary>Height in points.</summary>
    public double Height
    {
        get => ShapeRange.Height;
        set => ShapeRange.Height = value;
    }

    /// <summary>What happens when cells under the chart move or change size.</summary>
    public XlPlacement Placement
    {
        get => ShapeRange.Placement;
        set => ShapeRange.Placement = value;
    }

    /// <summary>The cell under the top left corner.</summary>
    public Range TopLeftCell => ShapeRange.TopLeftCell;

    /// <summary>The cell under the bottom right corner.</summary>
    public Range BottomRightCell => ShapeRange.BottomRightCell;

    /// <summary>Removes the chart.</summary>
    public void Delete() => ShapeRange.Delete();
}
