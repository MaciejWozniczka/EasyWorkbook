using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using EasyWorkbook.Storage;
using A = DocumentFormat.OpenXml.Drawing;
using C = DocumentFormat.OpenXml.Drawing.Charts;
using S = DocumentFormat.OpenXml.Spreadsheet;
using Xdr = DocumentFormat.OpenXml.Drawing.Spreadsheet;

namespace EasyWorkbook;

/// <summary>Pictures, charts and other drawings of a worksheet.</summary>
public sealed class Shapes : VbaNamedCollection<Shape>
{
    private readonly Worksheet _sheet;

    internal Shapes(Worksheet sheet) => _sheet = sheet;

    private protected override IReadOnlyList<Shape> Items => ShapeAnchor.In(_sheet.Part)
        .Where(anchor => anchor.Parent is not AlternateContentFallback && anchor.Descendants<Xdr.NonVisualDrawingProperties>().Any())
        .Select(anchor => new Shape(_sheet, anchor))
        .ToList();

    /// <summary>Adds a picture from a file: PNG, JPEG, GIF or BMP. The picture is stored in the workbook.</summary>
    /// <param name="Filename">Path of the file.</param>
    /// <param name="Left">Distance in points from the left edge of the sheet, for example <c>Range["B2"].Left</c>.</param>
    /// <param name="Top">Distance in points from the top edge of the sheet.</param>
    /// <param name="Width">Width in points. When omitted, it follows from the height or the natural size.</param>
    /// <param name="Height">Height in points. When omitted, it follows from the width or the natural size.</param>
    public Shape AddPicture(string Filename, double Left, double Top, double? Width = null, double? Height = null)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(Filename);
        using var file = File.OpenRead(Filename);
        return AddPicture(file, Left, Top, Width, Height);
    }

    /// <summary>Adds a picture from a stream: PNG, JPEG, GIF or BMP.</summary>
    /// <param name="Picture">Contents of the picture file.</param>
    /// <param name="Left">Distance in points from the left edge of the sheet.</param>
    /// <param name="Top">Distance in points from the top edge of the sheet.</param>
    /// <param name="Width">Width in points. When omitted, it follows from the height or the natural size.</param>
    /// <param name="Height">Height in points. When omitted, it follows from the width or the natural size.</param>
    public Shape AddPicture(Stream Picture, double Left, double Top, double? Width = null, double? Height = null)
    {
        ArgumentNullException.ThrowIfNull(Picture);
        using var data = new MemoryStream();
        Picture.CopyTo(data);
        var info = ImageInfo.Read(data.GetBuffer().AsSpan(0, (int)data.Length));
        var (width, height) = (Width, Height) switch
        {
            ({ } w, { } h) => (w, h),
            ({ } w, null) => (w, w * info.Height / info.Width),
            (null, { } h) => (h * info.Width / info.Height, h),
            _ => (info.Width, info.Height),
        };

        var part = DrawingsPart.AddImagePart(info.PartType);
        data.Position = 0;
        part.FeedData(data);
        var picture = new Xdr.Picture(
            new Xdr.NonVisualPictureProperties(
                NewProperties("Picture"),
                new Xdr.NonVisualPictureDrawingProperties(new A.PictureLocks { NoChangeAspect = true })),
            new Xdr.BlipFill(new A.Blip { Embed = DrawingsPart.GetIdOfPart(part) }, new A.Stretch(new A.FillRectangle())),
            new Xdr.ShapeProperties(
                new A.Transform2D(new A.Offset { X = 0, Y = 0 }, new A.Extents { Cx = 0, Cy = 0 }),
                new A.PresetGeometry(new A.AdjustValueList()) { Preset = A.ShapeTypeValues.Rectangle }));
        return Add(picture, new ShapeBounds(Left, Top, width, height), XlPlacement.xlMove);
    }

    /// <summary>Adds a chart. Fill it with <see cref="Chart.SetSourceData"/>.</summary>
    /// <param name="XlChartType">Type of the chart.</param>
    /// <param name="Left">Distance in points from the left edge of the sheet.</param>
    /// <param name="Top">Distance in points from the top edge of the sheet.</param>
    /// <param name="Width">Width in points.</param>
    /// <param name="Height">Height in points.</param>
    public Shape AddChart2(XlChartType XlChartType, double Left, double Top, double Width = 360, double Height = 216)
    {
        var chart = _sheet.ChartObjects.Add(Left, Top, Width, Height).Chart;
        chart.ChartType = XlChartType;
        return chart.Shape;
    }

    /// <summary>Adds a drawn shape, for example a button for a macro.</summary>
    /// <param name="Type">Kind of the shape.</param>
    /// <param name="Left">Distance in points from the left edge of the sheet.</param>
    /// <param name="Top">Distance in points from the top edge of the sheet.</param>
    /// <param name="Width">Width in points.</param>
    /// <param name="Height">Height in points.</param>
    public Shape AddShape(MsoAutoShapeType Type, double Left, double Top, double Width, double Height)
    {
        var geometry = ShapeBuilder.Geometry(Type);
        return Add(ShapeBuilder.Create(NewProperties("Shape"), geometry), new ShapeBounds(Left, Top, Width, Height), XlPlacement.xlMoveAndSize);
    }

    /// <summary>Adds a text box. Fill it with <c>TextFrame2.TextRange.Text</c>.</summary>
    /// <param name="Orientation">Direction of the text.</param>
    /// <param name="Left">Distance in points from the left edge of the sheet.</param>
    /// <param name="Top">Distance in points from the top edge of the sheet.</param>
    /// <param name="Width">Width in points.</param>
    /// <param name="Height">Height in points.</param>
    public Shape AddTextbox(MsoTextOrientation Orientation, double Left, double Top, double Width, double Height) => Add(
        ShapeBuilder.CreateTextBox(NewProperties("TextBox"), Orientation), new ShapeBounds(Left, Top, Width, Height), XlPlacement.xlMoveAndSize);

    internal DrawingsPart DrawingsPart
    {
        get
        {
            if (_sheet.Part.DrawingsPart is { } existing)
            {
                return existing;
            }

            var part = _sheet.Part.AddNewPart<DrawingsPart>();
            part.WorksheetDrawing = new Xdr.WorksheetDrawing();
            _sheet.Frame.GetOrAddChild<S.Drawing>().Id = _sheet.Part.GetIdOfPart(part);
            return part;
        }
    }

    /// <summary>Names and numbers a new drawing, as in <c>Picture 3</c>.</summary>
    internal Xdr.NonVisualDrawingProperties NewProperties(string kind)
    {
        var id = (DrawingsPart.WorksheetDrawing!.Descendants<Xdr.NonVisualDrawingProperties>().Max(item => item.Id?.Value) ?? 1) + 1;
        return new Xdr.NonVisualDrawingProperties { Id = id, Name = $"{kind} {id - 1}" };
    }

    internal Shape Add(OpenXmlElement content, ShapeBounds bounds, XlPlacement placement)
    {
        var anchor = ShapeAnchor.Create(_sheet, bounds, placement);
        anchor.InsertBefore(content, anchor.GetFirstChild<Xdr.ClientData>());
        DrawingsPart.WorksheetDrawing!.Append(anchor);
        _sheet.Workbook.Saved = false;
        return new Shape(_sheet, anchor);
    }

    private protected override string NameOf(Shape item) => item.Name;
}

/// <summary>A picture, chart or other drawing.</summary>
public sealed class Shape
{
    /// <summary>Marks macros of the workbook that contains the drawing.</summary>
    private const string ThisWorkbookPrefix = "[0]!";

    private readonly Worksheet _sheet;
    private OpenXmlCompositeElement _anchor;

    internal Shape(Worksheet sheet, OpenXmlCompositeElement anchor)
    {
        _sheet = sheet;
        _anchor = anchor;
    }

    /// <summary>Name of the drawing.</summary>
    public string Name
    {
        get => Properties.Name?.Value ?? string.Empty;
        set
        {
            ArgumentException.ThrowIfNullOrWhiteSpace(value);
            Properties.Name = value;
            _sheet.Workbook.Saved = false;
        }
    }

    /// <summary>Kind of the drawing.</summary>
    public MsoShapeType Type => Content switch
    {
        Xdr.Picture => MsoShapeType.msoPicture,
        Xdr.GraphicFrame => MsoShapeType.msoChart,
        Xdr.GroupShape => MsoShapeType.msoGroup,
        Xdr.Shape { NonVisualShapeProperties.NonVisualShapeDrawingProperties.TextBox.Value: true } => MsoShapeType.msoTextBox,
        _ => MsoShapeType.msoAutoShape,
    };

    /// <summary>True when the drawing is a chart.</summary>
    public bool HasChart => ChartPart is not null;

    /// <summary>The chart.</summary>
    /// <exception cref="InvalidOperationException">The drawing is not a chart.</exception>
    public Chart Chart => new(this, ChartPart ?? throw new InvalidOperationException($"'{Name}' is not a chart."));

    /// <summary>Name of the macro that runs when the user clicks the drawing, or an empty string.</summary>
    /// <remarks>Groups do not have a macro of their own.</remarks>
    public string OnAction
    {
        get => MacroOf(Content) is { } macro && macro.StartsWith(ThisWorkbookPrefix, StringComparison.Ordinal)
            ? macro[ThisWorkbookPrefix.Length..]
            : MacroOf(Content) ?? string.Empty;
        set
        {
            ArgumentNullException.ThrowIfNull(value);
            StringValue macro = value.Length == 0 || value.Contains('!') ? value : ThisWorkbookPrefix + value;
            switch (Content)
            {
                case Xdr.Shape shape:
                    shape.Macro = macro;
                    break;
                case Xdr.Picture picture:
                    picture.Macro = macro;
                    break;
                case Xdr.GraphicFrame frame:
                    frame.Macro = macro;
                    break;
                case Xdr.ConnectionShape line:
                    line.Macro = macro;
                    break;
                default:
                    throw new InvalidOperationException($"'{Name}' cannot have a macro.");
            }

            _sheet.Workbook.Saved = false;
        }
    }

    /// <summary>Fill of a drawn shape.</summary>
    public FillFormat Fill => new(_sheet.Workbook, _ => ShapeProperties);

    /// <summary>Outline of a drawn shape or a picture.</summary>
    public LineFormat Line => new(
        _sheet.Workbook, isNeeded => isNeeded ? ShapeProperties.GetOrAddChild<A.Outline>() : ShapeProperties.GetFirstChild<A.Outline>());

    /// <summary>Text inside a drawn shape: <c>TextFrame2.TextRange.Text</c>.</summary>
    /// <exception cref="InvalidOperationException">The drawing cannot have text.</exception>
    public TextFrame2 TextFrame2 => new(
        _sheet.Workbook, Content as Xdr.Shape ?? throw new InvalidOperationException($"'{Name}' cannot have text."));

    /// <summary>Description read by screen readers.</summary>
    public string AlternativeText
    {
        get => Properties.Description?.Value ?? string.Empty;
        set
        {
            Properties.Description = value;
            _sheet.Workbook.Saved = false;
        }
    }

    /// <summary>Distance in points from the left edge of the sheet.</summary>
    public double Left
    {
        get => Bounds.Left;
        set => Place(Bounds with { Left = value }, Placement);
    }

    /// <summary>Distance in points from the top edge of the sheet.</summary>
    public double Top
    {
        get => Bounds.Top;
        set => Place(Bounds with { Top = value }, Placement);
    }

    /// <summary>Width in points.</summary>
    public double Width
    {
        get => Bounds.Width;
        set => Place(Bounds with { Width = value }, Placement);
    }

    /// <summary>Height in points.</summary>
    public double Height
    {
        get => Bounds.Height;
        set => Place(Bounds with { Height = value }, Placement);
    }

    /// <summary>What happens when cells under the drawing move or change size.</summary>
    public XlPlacement Placement
    {
        get => ShapeAnchor.PlacementOf(_anchor);
        set => Place(Bounds, value);
    }

    /// <summary>The cell under the top left corner.</summary>
    public Range TopLeftCell => CellAt(Bounds.Left, Bounds.Top);

    /// <summary>The cell under the bottom right corner.</summary>
    public Range BottomRightCell => CellAt(Bounds.Left + Bounds.Width, Bounds.Top + Bounds.Height);

    /// <summary>True when the drawing can be seen.</summary>
    public bool Visible
    {
        get => !(Properties.Hidden?.Value ?? false);
        set
        {
            Properties.Hidden = value ? null : true;
            _sheet.Workbook.Saved = false;
        }
    }

    internal OpenXmlElement Content => _anchor.ChildElements.First(item => item is Xdr.Picture or Xdr.GraphicFrame or Xdr.GroupShape or Xdr.Shape
        || item.Descendants<Xdr.NonVisualDrawingProperties>().Any());

    internal Worksheet Worksheet => _sheet;

    private ChartPart? ChartPart => (Content as Xdr.GraphicFrame)?.Descendants<C.ChartReference>().FirstOrDefault()?.Id?.Value is { } id
        ? _sheet.Part.DrawingsPart!.GetPartById(id) as ChartPart
        : null;

    private Xdr.ShapeProperties ShapeProperties => Content.GetFirstChild<Xdr.ShapeProperties>()
        ?? throw new InvalidOperationException($"'{Name}' has no fill or outline of its own.");

    private Xdr.NonVisualDrawingProperties Properties => _anchor.Descendants<Xdr.NonVisualDrawingProperties>().First();

    private ShapeBounds Bounds => ShapeAnchor.Read(_sheet, _anchor);

    /// <summary>Removes the drawing.</summary>
    public void Delete()
    {
        var part = _sheet.Part.DrawingsPart!;
        var ids = RelationshipIds(_anchor);
        (_anchor.Ancestors<AlternateContent>().FirstOrDefault() ?? _anchor).Remove();
        ids.ExceptWith(RelationshipIds(part.WorksheetDrawing!));
        foreach (var pair in part.Parts.Where(pair => ids.Contains(pair.RelationshipId)).ToList())
        {
            part.DeletePart(pair.OpenXmlPart);
        }

        _sheet.Workbook.Saved = false;
    }

    private static string? MacroOf(OpenXmlElement content) => content switch
    {
        Xdr.Shape shape => shape.Macro?.Value,
        Xdr.Picture picture => picture.Macro?.Value,
        Xdr.GraphicFrame frame => frame.Macro?.Value,
        Xdr.ConnectionShape line => line.Macro?.Value,
        _ => null,
    };

    private static HashSet<string> RelationshipIds(OpenXmlElement root) => root.Descendants()
        .SelectMany(element => element.GetAttributes())
        .Where(attribute => attribute.NamespaceUri == "http://schemas.openxmlformats.org/officeDocument/2006/relationships")
        .Select(attribute => attribute.Value!)
        .ToHashSet();

    private Range CellAt(double left, double top)
    {
        var (row, _, column, _) = SheetGeometry.Locate(_sheet, left, top);
        return _sheet.Cells[row, column];
    }

    private void Place(ShapeBounds bounds, XlPlacement placement)
    {
        var content = Content;
        var anchor = ShapeAnchor.Create(_sheet, bounds, placement);
        _anchor.InsertBeforeSelf(anchor);
        content.Remove();
        var data = (Xdr.ClientData?)_anchor.GetFirstChild<Xdr.ClientData>()?.CloneNode(true) ?? new Xdr.ClientData();
        anchor.ReplaceChild(data, anchor.GetFirstChild<Xdr.ClientData>()!);
        data.InsertBeforeSelf(content);
        _anchor.Remove();
        _anchor = anchor;
        _sheet.Workbook.Saved = false;
    }
}
