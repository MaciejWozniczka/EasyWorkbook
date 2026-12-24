using DocumentFormat.OpenXml;
using C = DocumentFormat.OpenXml.Drawing.Charts;

namespace EasyWorkbook.Charts;

/// <summary>Families of charts; each has its own element in files.</summary>
internal enum ChartFamily
{
    Column,
    Bar,
    Line,
    Area,
    Pie,
    Doughnut,
    Radar,
    Scatter,
    Bubble,
}

internal enum Stacking
{
    None,
    Stacked,
    Percent,
}

/// <summary>What a chart type constant means in terms of elements and their properties.</summary>
internal sealed record ChartKind(
    XlChartType Type,
    ChartFamily Family,
    Stacking Stacking = Stacking.None,
    bool HasMarkers = false,
    bool HasLines = true,
    bool IsSmooth = false,
    bool IsExploded = false,
    bool IsFilled = false)
{
    private static readonly ChartKind[] All =
    [
        new(XlChartType.xlColumnClustered, ChartFamily.Column),
        new(XlChartType.xlColumnStacked, ChartFamily.Column, Stacking.Stacked),
        new(XlChartType.xlColumnStacked100, ChartFamily.Column, Stacking.Percent),
        new(XlChartType.xlBarClustered, ChartFamily.Bar),
        new(XlChartType.xlBarStacked, ChartFamily.Bar, Stacking.Stacked),
        new(XlChartType.xlBarStacked100, ChartFamily.Bar, Stacking.Percent),
        new(XlChartType.xlLine, ChartFamily.Line),
        new(XlChartType.xlLineStacked, ChartFamily.Line, Stacking.Stacked),
        new(XlChartType.xlLineStacked100, ChartFamily.Line, Stacking.Percent),
        new(XlChartType.xlLineMarkers, ChartFamily.Line, HasMarkers: true),
        new(XlChartType.xlLineMarkersStacked, ChartFamily.Line, Stacking.Stacked, HasMarkers: true),
        new(XlChartType.xlLineMarkersStacked100, ChartFamily.Line, Stacking.Percent, HasMarkers: true),
        new(XlChartType.xlArea, ChartFamily.Area),
        new(XlChartType.xlAreaStacked, ChartFamily.Area, Stacking.Stacked),
        new(XlChartType.xlAreaStacked100, ChartFamily.Area, Stacking.Percent),
        new(XlChartType.xlPie, ChartFamily.Pie),
        new(XlChartType.xlPieExploded, ChartFamily.Pie, IsExploded: true),
        new(XlChartType.xlDoughnut, ChartFamily.Doughnut),
        new(XlChartType.xlDoughnutExploded, ChartFamily.Doughnut, IsExploded: true),
        new(XlChartType.xlRadar, ChartFamily.Radar),
        new(XlChartType.xlRadarMarkers, ChartFamily.Radar, HasMarkers: true),
        new(XlChartType.xlRadarFilled, ChartFamily.Radar, IsFilled: true),
        new(XlChartType.xlXYScatter, ChartFamily.Scatter, HasMarkers: true, HasLines: false),
        new(XlChartType.xlXYScatterLines, ChartFamily.Scatter, HasMarkers: true),
        new(XlChartType.xlXYScatterLinesNoMarkers, ChartFamily.Scatter),
        new(XlChartType.xlXYScatterSmooth, ChartFamily.Scatter, HasMarkers: true, IsSmooth: true),
        new(XlChartType.xlXYScatterSmoothNoMarkers, ChartFamily.Scatter, IsSmooth: true),
        new(XlChartType.xlBubble, ChartFamily.Bubble),
    ];

    public bool HasAxes => Family is not (ChartFamily.Pie or ChartFamily.Doughnut);

    /// <summary>True when the horizontal axis shows numbers instead of categories.</summary>
    public bool UsesNumericX => Family is ChartFamily.Scatter or ChartFamily.Bubble;

    public bool CanHaveTrendlines => HasAxes && Family != ChartFamily.Radar && Stacking == Stacking.None;

    /// <summary>Charts can share axes only when their axes are of the same kind and direction.</summary>
    public (bool, bool, bool) AxisLayout => (UsesNumericX, Family == ChartFamily.Bar, Family == ChartFamily.Radar);

    /// <summary>Label positions that Excel accepts; any other makes it report a damaged file.</summary>
    public IReadOnlyList<XlDataLabelPosition> LabelPositions => Family switch
    {
        ChartFamily.Column or ChartFamily.Bar when Stacking == Stacking.None =>
        [
            XlDataLabelPosition.xlLabelPositionOutsideEnd, XlDataLabelPosition.xlLabelPositionCenter,
            XlDataLabelPosition.xlLabelPositionInsideEnd, XlDataLabelPosition.xlLabelPositionInsideBase,
        ],
        ChartFamily.Column or ChartFamily.Bar =>
        [
            XlDataLabelPosition.xlLabelPositionCenter, XlDataLabelPosition.xlLabelPositionInsideEnd,
            XlDataLabelPosition.xlLabelPositionInsideBase,
        ],
        ChartFamily.Line or ChartFamily.Scatter or ChartFamily.Bubble =>
        [
            XlDataLabelPosition.xlLabelPositionRight, XlDataLabelPosition.xlLabelPositionLeft, XlDataLabelPosition.xlLabelPositionAbove,
            XlDataLabelPosition.xlLabelPositionBelow, XlDataLabelPosition.xlLabelPositionCenter,
        ],
        ChartFamily.Pie =>
        [
            XlDataLabelPosition.xlLabelPositionBestFit, XlDataLabelPosition.xlLabelPositionCenter,
            XlDataLabelPosition.xlLabelPositionInsideEnd, XlDataLabelPosition.xlLabelPositionOutsideEnd,
        ],
        _ => [],
    };

    public static ChartKind Of(XlChartType type) => All.FirstOrDefault(kind => kind.Type == type)
        ?? throw new ArgumentOutOfRangeException(nameof(type), $"The chart type {type} is not supported.");

    /// <summary>Finds the kind of a series, or null for charts that this library does not know, such as 3-D ones.</summary>
    public static ChartKind? Read(OpenXmlElement group, OpenXmlElement series)
    {
        var family = FamilyOf(group);
        if (family is null)
        {
            return null;
        }

        var hasMarkers = series.GetFirstChild<C.Marker>()?.Symbol?.Val?.Value != C.MarkerStyleValues.None;
        var usesMarkers = family is ChartFamily.Line or ChartFamily.Scatter
            || group.GetFirstChild<C.RadarStyle>()?.Val?.Value == C.RadarStyleValues.Marker;
        var hasLines = family != ChartFamily.Scatter
            || series.GetFirstChild<C.ChartShapeProperties>()?.GetFirstChild<DocumentFormat.OpenXml.Drawing.Outline>()
                ?.GetFirstChild<DocumentFormat.OpenXml.Drawing.NoFill>() is null;
        var isSmooth = family == ChartFamily.Scatter && series.GetFirstChild<C.Smooth>() is { } smooth && (smooth.Val?.Value ?? true);
        var isExploded = family is ChartFamily.Pie or ChartFamily.Doughnut && series.GetFirstChild<C.Explosion>()?.Val?.Value > 0;
        var isFilled = group.GetFirstChild<C.RadarStyle>()?.Val?.Value == C.RadarStyleValues.Filled;
        return All.FirstOrDefault(kind => kind.Family == family
            && kind.Stacking == StackingOf(group)
            && kind.HasLines == hasLines
            && kind.HasMarkers == (!hasLines || (usesMarkers && hasMarkers))
            && kind.IsSmooth == (hasLines && isSmooth)
            && kind.IsExploded == isExploded
            && kind.IsFilled == isFilled);
    }

    private static ChartFamily? FamilyOf(OpenXmlElement group) => group switch
    {
        C.BarChart bar => bar.BarDirection?.Val?.Value == C.BarDirectionValues.Bar ? ChartFamily.Bar : ChartFamily.Column,
        C.LineChart => ChartFamily.Line,
        C.AreaChart => ChartFamily.Area,
        C.PieChart => ChartFamily.Pie,
        C.DoughnutChart => ChartFamily.Doughnut,
        C.RadarChart => ChartFamily.Radar,
        C.ScatterChart => ChartFamily.Scatter,
        C.BubbleChart => ChartFamily.Bubble,
        _ => null,
    };

    private static Stacking StackingOf(OpenXmlElement group)
    {
        if (group.GetFirstChild<C.BarGrouping>()?.Val?.Value is { } bars)
        {
            return bars == C.BarGroupingValues.Stacked ? Stacking.Stacked
                : bars == C.BarGroupingValues.PercentStacked ? Stacking.Percent
                : Stacking.None;
        }

        var lines = group.GetFirstChild<C.Grouping>()?.Val?.Value;
        return lines == C.GroupingValues.Stacked ? Stacking.Stacked
            : lines == C.GroupingValues.PercentStacked ? Stacking.Percent
            : Stacking.None;
    }
}
