using DocumentFormat.OpenXml;
using EasyWorkbook.Storage;
using A = DocumentFormat.OpenXml.Drawing;
using C = DocumentFormat.OpenXml.Drawing.Charts;

namespace EasyWorkbook.Charts;

/// <summary>
/// Groups of series and their axes. Series of one type on one pair of axes form a group; a chart with several groups is
/// a combination chart.
/// </summary>
internal sealed class SeriesLayout(C.PlotArea plotArea)
{
    /// <summary>Every element with series, also of kinds that cannot be created here.</summary>
    public IEnumerable<OpenXmlCompositeElement> Groups =>
        plotArea.Elements<OpenXmlCompositeElement>().Where(element => element.LocalName.EndsWith("Chart", StringComparison.Ordinal));

    public IEnumerable<OpenXmlCompositeElement> Series =>
        Groups.SelectMany(SeriesOf).OrderBy(series => series.GetFirstChild<C.Order>()?.Val?.Value ?? 0);

    public static IEnumerable<OpenXmlCompositeElement> SeriesOf(OpenXmlElement group) =>
        group.Elements<OpenXmlCompositeElement>().Where(element => element.LocalName == "ser");

    public static ChartKind? KindOf(OpenXmlElement series) => ChartKind.Read(series.Parent!, series);

    public static uint IndexOf(OpenXmlElement series) => series.GetFirstChild<C.Index>()?.Val?.Value ?? 0;

    public XlAxisGroup AxisGroupOf(OpenXmlElement group) =>
        AxisIds(group).SequenceEqual(AxisIds(Groups.First())) ? XlAxisGroup.xlPrimary : XlAxisGroup.xlSecondary;

    public (OpenXmlCompositeElement Category, OpenXmlCompositeElement Value)? FindAxes(XlAxisGroup axisGroup)
    {
        if (Groups.FirstOrDefault(item => AxisIds(item).Count > 0 && AxisGroupOf(item) == axisGroup) is not { } group)
        {
            return null;
        }

        var axes = AxisIds(group).Select(FindAxis).OfType<OpenXmlCompositeElement>().ToList();
        if (axes.Count < 2)
        {
            return null;
        }

        // Scatter charts have two value axes, of which the first one is horizontal.
        var category = axes.FirstOrDefault(axis => axis is not C.ValueAxis) ?? axes[0];
        return (category, axes.First(axis => axis != category));
    }

    /// <summary>Adds an empty series.</summary>
    public OpenXmlCompositeElement AddSeries(ChartKind kind, XlAxisGroup axisGroup)
    {
        var number = Series.Select(series => Math.Max(IndexOf(series), series.GetFirstChild<C.Order>()?.Val?.Value ?? 0) + 1).DefaultIfEmpty().Max();
        var series = ChartBuilder.CreateSeries(kind);
        series.Append(new C.Index { Val = number }, new C.Order { Val = number });
        Place(series, kind, axisGroup);
        return series;
    }

    /// <summary>Changes the type or axes of a series and returns the element that replaces it.</summary>
    public OpenXmlCompositeElement Convert(OpenXmlCompositeElement series, ChartKind kind, XlAxisGroup axisGroup)
    {
        var converted = ChartBuilder.CreateSeries(kind);
        foreach (var child in series.ChildElements)
        {
            AddIfAllowed(converted, Translate(child, kind));
        }

        if (converted.GetFirstChild<C.DataLabels>()?.GetFirstChild<C.DataLabelPosition>() is { Val: not null } position
            && !kind.LabelPositions.Contains(DataLabels.Positions.Read(position.Val.Value)))
        {
            position.Remove();
        }

        if (!kind.CanHaveTrendlines)
        {
            converted.RemoveAllChildren<C.Trendline>();
        }

        // Placed before the old one is removed, so that axes used by both are kept.
        Place(converted, kind, axisGroup);
        Remove(series);
        return converted;
    }

    /// <summary>Changes the type of the whole chart.</summary>
    public void ConvertAll(ChartKind kind)
    {
        var all = Series.ToList();
        var isCompatible = kind.HasAxes && all.TrueForAll(series => KindOf(series) is { HasAxes: true } old && old.AxisLayout == kind.AxisLayout);
        if (isCompatible)
        {
            all.ForEach(series => Convert(series, kind, AxisGroupOf(series.Parent!)));
            return;
        }

        foreach (var element in plotArea.ChildElements.Where(item => Groups.Contains(item) || IsAxis(item)).ToList())
        {
            element.Remove();
        }

        foreach (var series in all)
        {
            var detached = new C.PlotArea(ChartBuilder.CreateGroup(kind));
            detached.FirstChild!.Append(series.CloneNode(true));
            Convert(SeriesOf(detached.FirstChild).First(), kind, XlAxisGroup.xlPrimary);
        }
    }

    public void Remove(OpenXmlCompositeElement series)
    {
        var group = series.Parent!;
        series.Remove();
        if (!SeriesOf(group).Any())
        {
            group.Remove();
        }

        var used = Groups.SelectMany(AxisIds).ToHashSet();
        foreach (var axis in plotArea.ChildElements.Where(IsAxis).Where(axis => !used.Contains(IdOf(axis))).ToList())
        {
            axis.Remove();
        }
    }

    private static bool IsAxis(OpenXmlElement element) => element is C.CategoryAxis or C.ValueAxis or C.DateAxis or C.SeriesAxis;

    private static uint IdOf(OpenXmlElement axis) => axis.GetFirstChild<C.AxisId>()?.Val?.Value ?? 0;

    private static List<uint> AxisIds(OpenXmlElement group) => group.Elements<C.AxisId>().Select(item => item.Val!.Value).ToList();

    private OpenXmlCompositeElement? FindAxis(uint id) =>
        plotArea.Elements<OpenXmlCompositeElement>().FirstOrDefault(element => IsAxis(element) && IdOf(element) == id);

    /// <summary>Scatter and bubble charts name their data differently.</summary>
    private static OpenXmlElement Translate(OpenXmlElement child, ChartKind kind)
    {
        OpenXmlElement? target = (child, kind.UsesNumericX) switch
        {
            (C.CategoryAxisData, true) => new C.XValues(),
            (C.Values, true) => new C.YValues(),
            (C.XValues, false) => new C.CategoryAxisData(),
            (C.YValues, false) => new C.Values(),
            _ => null,
        };
        if (target is null)
        {
            return child.CloneNode(true);
        }

        target.Append(child.ChildElements.Select(item => item.CloneNode(true)));
        return target;
    }

    /// <summary>Keeps only what the new type of series can have.</summary>
    private static void AddIfAllowed(OpenXmlCompositeElement series, OpenXmlElement child)
    {
        if (series.ChildElements.LastOrDefault(item => item.GetType() == child.GetType()) is { } sibling)
        {
            sibling.InsertAfterSelf(child);
        }
        else
        {
            series.AddChild(child, throwOnError: false);
        }
    }

    private void Place(OpenXmlCompositeElement series, ChartKind kind, XlAxisGroup axisGroup)
    {
        ApplyKind(series, kind);
        var group = Groups.FirstOrDefault(item => IsSameGroup(item, kind, axisGroup)) ?? AddGroup(kind, axisGroup);
        var order = series.GetFirstChild<C.Order>()!.Val!.Value;
        if (SeriesOf(group).LastOrDefault(item => item.GetFirstChild<C.Order>()?.Val?.Value < order) is { } previous)
        {
            previous.InsertAfterSelf(series);
        }
        else if (SeriesOf(group).FirstOrDefault() is { } first)
        {
            first.InsertBeforeSelf(series);
        }
        else
        {
            group.AddChild(series);
        }
    }

    private bool IsSameGroup(OpenXmlElement group, ChartKind kind, XlAxisGroup axisGroup) =>
        SeriesOf(group).FirstOrDefault() is { } series
        && ChartKind.Read(group, series) is { } existing
        && (existing.Family, existing.Stacking, existing.IsFilled) == (kind.Family, kind.Stacking, kind.IsFilled)
        && (!kind.HasAxes || AxisGroupOf(group) == axisGroup);

    private OpenXmlCompositeElement AddGroup(ChartKind kind, XlAxisGroup axisGroup)
    {
        var group = ChartBuilder.CreateGroup(kind);
        var groups = Groups.ToList();
        if (kind.HasAxes)
        {
            if (groups.Exists(item => KindOf(SeriesOf(item).First()) is { HasAxes: false }))
            {
                throw new InvalidOperationException("Pie and doughnut series cannot be combined with other types.");
            }

            if (axisGroup == XlAxisGroup.xlSecondary && groups.Count == 0)
            {
                throw new InvalidOperationException("At least one series must stay on the primary axes.");
            }

            var neighbour = groups.Find(item => AxisGroupOf(item) == axisGroup);
            if (neighbour is not null && KindOf(SeriesOf(neighbour).First())?.AxisLayout != kind.AxisLayout)
            {
                throw new InvalidOperationException(
                    $"{kind.Type} cannot share axes with the other series. Move the series to the secondary axes first.");
            }

            group.Append((neighbour is null ? AddAxes(kind, axisGroup) : AxisIds(neighbour)).Select(id => new C.AxisId { Val = id }));
        }
        else if (groups.Count > 0)
        {
            throw new InvalidOperationException("Pie and doughnut series cannot be combined with other types. Change the type of the whole chart.");
        }

        if (groups.Count > 0)
        {
            // The first group always uses the primary axes.
            var previous = groups.FindLast(item => axisGroup == XlAxisGroup.xlSecondary || !kind.HasAxes || AxisGroupOf(item) == axisGroup);
            previous!.InsertAfterSelf(group);
        }
        else if (plotArea.GetFirstChild<C.Layout>() is { } layout)
        {
            layout.InsertAfterSelf(group);
        }
        else
        {
            plotArea.PrependChild(group);
        }

        return group;
    }

    private List<uint> AddAxes(ChartKind kind, XlAxisGroup axisGroup)
    {
        var existing = plotArea.ChildElements.Where(IsAxis).ToList();
        var firstId = existing.Select(IdOf).DefaultIfEmpty(100u).Max() + 1;
        var (category, value) = ChartBuilder.CreateAxes(kind, firstId, axisGroup == XlAxisGroup.xlSecondary);
        var last = existing.LastOrDefault() ?? Groups.LastOrDefault() ?? (OpenXmlElement?)plotArea.GetFirstChild<C.Layout>();
        if (last is null)
        {
            plotArea.PrependChild(value);
            plotArea.PrependChild(category);
        }
        else
        {
            last.InsertAfterSelf(value);
            last.InsertAfterSelf(category);
        }

        return [firstId, firstId + 1];
    }

    /// <summary>Sets what distinguishes types that share a group: markers, lines and smoothing.</summary>
    private static void ApplyKind(OpenXmlCompositeElement series, ChartKind kind)
    {
        if (kind.Family is ChartFamily.Line or ChartFamily.Scatter or ChartFamily.Radar && !kind.IsFilled)
        {
            var marker = series.GetFirstChild<C.Marker>();
            if (!kind.HasMarkers)
            {
                series.SetChild(new C.Marker(new C.Symbol { Val = C.MarkerStyleValues.None }));
            }
            else if (marker?.Symbol?.Val?.Value == C.MarkerStyleValues.None)
            {
                marker.Remove();
            }
        }

        if (kind.Family is ChartFamily.Line or ChartFamily.Scatter)
        {
            series.SetChild(new C.Smooth { Val = kind.IsSmooth });
        }

        if (kind.Family is ChartFamily.Column or ChartFamily.Bar or ChartFamily.Bubble)
        {
            series.SetChild(new C.InvertIfNegative { Val = false });
        }

        if (kind.Family is ChartFamily.Pie or ChartFamily.Doughnut)
        {
            series.SetChild(kind.IsExploded ? new C.Explosion { Val = 10 } : null);
        }

        var line = series.GetFirstChild<C.ChartShapeProperties>()?.GetFirstChild<A.Outline>();
        if (!kind.HasLines)
        {
            series.GetOrAddChild<C.ChartShapeProperties>().SetChild(new A.Outline(new A.NoFill()) { Width = 19050 });
        }
        else if (line?.GetFirstChild<A.NoFill>() is not null)
        {
            line.Remove();
        }
    }
}
