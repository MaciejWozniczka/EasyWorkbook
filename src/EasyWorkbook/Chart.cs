using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using EasyWorkbook.Charts;
using EasyWorkbook.Storage;
using C = DocumentFormat.OpenXml.Drawing.Charts;

namespace EasyWorkbook;

/// <summary>A chart.</summary>
public sealed class Chart
{
    private static readonly EnumMap<XlDisplayBlanksAs, C.DisplayBlanksAsValues> BlankModes = new(
        (XlDisplayBlanksAs.xlZero, C.DisplayBlanksAsValues.Zero),
        (XlDisplayBlanksAs.xlNotPlotted, C.DisplayBlanksAsValues.Gap),
        (XlDisplayBlanksAs.xlInterpolated, C.DisplayBlanksAsValues.Span));

    private readonly ChartPart _part;

    internal Chart(Shape parent, ChartPart part)
    {
        Shape = parent;
        _part = part;
    }

    /// <summary>The frame of the chart on its worksheet.</summary>
    public ChartObject Parent => new(Shape);

    /// <summary>Type of the chart, or null when series have different types or the type is not supported, such as 3-D.</summary>
    /// <remarks>Setting it changes all series.</remarks>
    public XlChartType? ChartType
    {
        get
        {
            var types = Layout.Series.Select(series => SeriesLayout.KindOf(series)?.Type).Distinct().Take(2).ToList();
            return types.Count switch
            {
                0 => DefaultKind.Type,
                1 => types[0],
                _ => null,
            };
        }

        set
        {
            DefaultKind = ChartKind.Of(value ?? throw new ArgumentNullException(nameof(value)));
            Layout.ConvertAll(DefaultKind);
            Workbook.Saved = false;
        }
    }

    /// <summary>The series.</summary>
    public SeriesCollection SeriesCollection => new(this);

    /// <summary>The axes: <c>Axes[XlAxisType.xlValue]</c>.</summary>
    public ChartAxes Axes => new(this);

    /// <summary>Groups of series of the same type, with settings such as the gap between columns.</summary>
    public ChartGroups ChartGroups => new(this);

    /// <summary>Shows a title.</summary>
    public bool HasTitle
    {
        get => Element.Title is not null;
        set
        {
            if (value != HasTitle)
            {
                Element.Title = value ? ChartBuilder.CreateTitle(size: 14) : null;
                Element.AutoTitleDeleted = new C.AutoTitleDeleted { Val = !value };
                Workbook.Saved = false;
            }
        }
    }

    /// <summary>The title.</summary>
    /// <exception cref="InvalidOperationException">The chart has no title. Set <see cref="HasTitle"/> first.</exception>
    public ChartTitle ChartTitle => new(Workbook, Element.Title ?? throw new InvalidOperationException("The chart has no title. Set HasTitle to true first."));

    /// <summary>Shows a legend.</summary>
    public bool HasLegend
    {
        get => Element.Legend is not null;
        set
        {
            if (value != HasLegend)
            {
                Element.Legend = value
                    ? new C.Legend(new C.LegendPosition { Val = C.LegendPositionValues.Bottom }, new C.Overlay { Val = false })
                    : null;
                Workbook.Saved = false;
            }
        }
    }

    /// <summary>The legend.</summary>
    /// <exception cref="InvalidOperationException">The chart has no legend. Set <see cref="HasLegend"/> first.</exception>
    public Legend Legend => new(Workbook, Element.Legend ?? throw new InvalidOperationException("The chart has no legend. Set HasLegend to true first."));

    /// <summary>The whole area, with its background and default font.</summary>
    public ChartArea ChartArea => new(Workbook, _part.ChartSpace!);

    /// <summary>The area inside the axes.</summary>
    public PlotArea PlotArea => new(Workbook, Element.PlotArea!);

    /// <summary>Leaves out hidden rows and columns.</summary>
    public bool PlotVisibleOnly
    {
        get => Element.PlotVisibleOnly?.Val?.Value ?? true;
        set
        {
            Element.PlotVisibleOnly = new C.PlotVisibleOnly { Val = value };
            Workbook.Saved = false;
        }
    }

    /// <summary>How empty cells are plotted.</summary>
    public XlDisplayBlanksAs DisplayBlanksAs
    {
        get => BlankModes.Read(Element.DisplayBlanksAs?.Val?.Value);
        set
        {
            Element.DisplayBlanksAs = new C.DisplayBlanksAs { Val = BlankModes[value] };
            Workbook.Saved = false;
        }
    }

    internal Shape Shape { get; }

    internal Workbook Workbook => Shape.Worksheet.Workbook;

    internal SeriesLayout Layout => new(Element.PlotArea!);

    /// <summary>Type of the first series of an empty chart. It is kept with the part, because Chart objects are temporary.</summary>
    internal ChartKind DefaultKind
    {
        get => _part.Annotation<ChartKind>() ?? ChartKind.Of(XlChartType.xlColumnClustered);
        private set
        {
            _part.RemoveAnnotations<ChartKind>();
            _part.AddAnnotation(value);
        }
    }

    private C.Chart Element => _part.ChartSpace!.GetFirstChild<C.Chart>()!;

    /// <summary>Replaces the series with those found in a range. Headers and categories are recognized as in Excel.</summary>
    /// <param name="Source">Cells with data. Text in the first row and column, or an empty corner cell, means headers.</param>
    /// <param name="PlotBy">Tells whether series are in rows or columns. When omitted, the longer side holds the points.</param>
    public void SetSourceData(Range Source, XlRowCol? PlotBy = null)
    {
        ArgumentNullException.ThrowIfNull(Source);
        var first = Layout.Series.FirstOrDefault();
        var kind = (first is null ? null : SeriesLayout.KindOf(first)) ?? DefaultKind;
        foreach (var series in Layout.Series.ToList())
        {
            Layout.Remove(series);
        }

        DefaultKind = kind;
        foreach (var data in ChartSource.Split(Source, PlotBy, kind))
        {
            var series = SeriesCollection.NewSeries();
            if (data.Name is not null)
            {
                series.Name = "=" + data.Name.QualifiedAddress;
            }

            if (data.Categories is not null)
            {
                series.XValues = data.Categories;
            }

            series.Values = data.Values;
            if (data.Sizes is not null)
            {
                series.BubbleSizes = data.Sizes;
            }
        }

        if (first is null)
        {
            HasLegend = SeriesCollection.Count > 1 || !kind.HasAxes;
        }
    }

    /// <summary>Removes the chart with its frame.</summary>
    public void Delete() => Shape.Delete();
}
