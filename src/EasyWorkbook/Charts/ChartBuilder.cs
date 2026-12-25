using DocumentFormat.OpenXml;
using EasyWorkbook.Storage;
using A = DocumentFormat.OpenXml.Drawing;
using C = DocumentFormat.OpenXml.Drawing.Charts;

namespace EasyWorkbook.Charts;

/// <summary>Creates the elements of charts, with the look of new charts in Excel.</summary>
internal static class ChartBuilder
{
    public const string LineGray = "D9D9D9";
    public const string TextGray = "595959";

    public static C.ChartSpace CreateSpace() => new(
        new C.Date1904 { Val = false },
        new C.RoundedCorners { Val = false },
        new C.Chart(
            new C.AutoTitleDeleted { Val = true },
            new C.PlotArea(new C.Layout()),
            new C.PlotVisibleOnly { Val = true },
            new C.DisplayBlanksAs { Val = C.DisplayBlanksAsValues.Gap }),
        new C.ShapeProperties(new A.SolidFill(new A.SchemeColor { Val = A.SchemeColorValues.Background1 }), Line(LineGray)),
        Text(size: 9, TextGray));

    /// <summary>Creates a group for the series of one type.</summary>
    public static OpenXmlCompositeElement CreateGroup(ChartKind kind)
    {
        OpenXmlCompositeElement group = kind.Family switch
        {
            ChartFamily.Column or ChartFamily.Bar => new C.BarChart(
                new C.BarDirection { Val = kind.Family == ChartFamily.Bar ? C.BarDirectionValues.Bar : C.BarDirectionValues.Column },
                new C.BarGrouping
                {
                    Val = kind.Stacking switch
                    {
                        Stacking.Stacked => C.BarGroupingValues.Stacked,
                        Stacking.Percent => C.BarGroupingValues.PercentStacked,
                        _ => C.BarGroupingValues.Clustered,
                    },
                }),
            ChartFamily.Line => new C.LineChart(Grouping(kind)),
            ChartFamily.Area => new C.AreaChart(Grouping(kind)),
            ChartFamily.Pie => new C.PieChart(),
            ChartFamily.Doughnut => new C.DoughnutChart(),
            ChartFamily.Radar => new C.RadarChart(new C.RadarStyle
            {
                Val = kind.IsFilled ? C.RadarStyleValues.Filled : C.RadarStyleValues.Marker,
            }),
            ChartFamily.Scatter => new C.ScatterChart(new C.ScatterStyle
            {
                Val = kind.IsSmooth ? C.ScatterStyleValues.SmoothMarker : C.ScatterStyleValues.LineMarker,
            }),
            ChartFamily.Bubble => new C.BubbleChart(),
            _ => throw new ArgumentOutOfRangeException(nameof(kind)),
        };
        group.AddChild(new C.VaryColors { Val = !kind.HasAxes });
        switch (kind.Family)
        {
            case ChartFamily.Column or ChartFamily.Bar:
                group.AddChild(new C.GapWidth { Val = (ushort)(kind.Stacking == Stacking.None ? 219 : 150) });
                group.AddChild(new C.Overlap { Val = (sbyte)(kind.Stacking == Stacking.None ? -27 : 100) });
                break;
            case ChartFamily.Line:
                group.AddChild(new C.ShowMarker { Val = true });
                break;
            case ChartFamily.Pie or ChartFamily.Doughnut:
                group.AddChild(new C.FirstSliceAngle { Val = 0 });
                break;
        }

        if (kind.Family == ChartFamily.Doughnut)
        {
            group.AddChild(new C.HoleSize { Val = 75 });
        }

        return group;
    }

    public static OpenXmlCompositeElement CreateSeries(ChartKind kind) => kind.Family switch
    {
        ChartFamily.Column or ChartFamily.Bar => new C.BarChartSeries(),
        ChartFamily.Line => new C.LineChartSeries(),
        ChartFamily.Area => new C.AreaChartSeries(),
        ChartFamily.Pie or ChartFamily.Doughnut => new C.PieChartSeries(),
        ChartFamily.Radar => new C.RadarChartSeries(),
        ChartFamily.Scatter => new C.ScatterChartSeries(),
        ChartFamily.Bubble => new C.BubbleChartSeries(),
        _ => throw new ArgumentOutOfRangeException(nameof(kind)),
    };

    /// <summary>Creates the horizontal (or category) and the value axis.</summary>
    public static (OpenXmlCompositeElement Category, C.ValueAxis Value) CreateAxes(ChartKind kind, uint firstId, bool isSecondary)
    {
        var isHorizontal = kind.Family == ChartFamily.Bar;
        OpenXmlCompositeElement category = kind.UsesNumericX ? new C.ValueAxis() : new C.CategoryAxis();
        var value = new C.ValueAxis();
        AddCommon(category, firstId, firstId + 1, isHorizontal ? C.AxisPositionValues.Left : C.AxisPositionValues.Bottom, isDeleted: isSecondary);
        AddCommon(
            value,
            firstId + 1,
            firstId,
            (isHorizontal, isSecondary) switch
            {
                (true, false) => C.AxisPositionValues.Bottom,
                (true, true) => C.AxisPositionValues.Top,
                (false, true) => C.AxisPositionValues.Right,
                _ => C.AxisPositionValues.Left,
            },
            isDeleted: false);
        category.AddChild(new C.Crosses { Val = C.CrossesValues.AutoZero });
        value.AddChild(new C.Crosses { Val = isSecondary ? C.CrossesValues.Maximum : C.CrossesValues.AutoZero });
        var crossing = kind.UsesNumericX || kind.Family == ChartFamily.Area ? C.CrossBetweenValues.MidpointCategory : C.CrossBetweenValues.Between;
        value.AddChild(new C.CrossBetween { Val = crossing });
        if (kind.UsesNumericX)
        {
            category.AddChild(new C.CrossBetween { Val = C.CrossBetweenValues.MidpointCategory });
        }
        else
        {
            category.AddChild(new C.AutoLabeled { Val = true });
            category.AddChild(new C.LabelAlignment { Val = C.LabelAlignmentValues.Center });
            category.AddChild(new C.LabelOffset { Val = 100 });
            category.AddChild(new C.NoMultiLevelLabels { Val = false });
        }

        if (!isSecondary)
        {
            value.AddChild(new C.MajorGridlines(new C.ChartShapeProperties(Line(LineGray))));
        }

        return (category, value);
    }

    /// <summary>Text properties without text, which set the font of labels.</summary>
    public static C.TextProperties Text(int size, string color) => new(
        new A.BodyProperties(),
        new A.ListStyle(),
        new A.Paragraph(
            new A.ParagraphProperties(new A.DefaultRunProperties(Fill(color)) { FontSize = size * 100, Bold = false }),
            new A.EndParagraphRunProperties { Language = "en-US" }));

    /// <summary>Excel cannot open a chart with a number such as NaN.</summary>
    public static double Finite(double value) =>
        double.IsFinite(value) ? value : throw new ArgumentException("A chart needs finite numbers.");

    /// <summary>Creates a title without text; Excel then shows the name of the only series or "Chart Title".</summary>
    public static C.Title CreateTitle(int size) => new(new C.Overlay { Val = false }, Text(size, TextGray));

    public static A.SolidFill Fill(string color) => new(new A.RgbColorModelHex { Val = color });

    public static A.Outline Line(string color) => new(Fill(color)) { Width = 9525 };

    private static C.Grouping Grouping(ChartKind kind) => new()
    {
        Val = kind.Stacking switch
        {
            Stacking.Stacked => C.GroupingValues.Stacked,
            Stacking.Percent => C.GroupingValues.PercentStacked,
            _ => C.GroupingValues.Standard,
        },
    };

    private static void AddCommon(
        OpenXmlCompositeElement axis, uint id, uint crossingId, C.AxisPositionValues position, bool isDeleted) => axis.Append(
        new C.AxisId { Val = id },
        new C.Scaling(new C.Orientation { Val = C.OrientationValues.MinMax }),
        new C.Delete { Val = isDeleted },
        new C.AxisPosition { Val = position },
        new C.NumberingFormat { FormatCode = NumberFormats.General, SourceLinked = true },
        new C.MajorTickMark { Val = C.TickMarkValues.None },
        new C.MinorTickMark { Val = C.TickMarkValues.None },
        new C.TickLabelPosition { Val = C.TickLabelPositionValues.NextTo },
        new C.ChartShapeProperties(Line(LineGray)),
        new C.CrossingAxis { Val = crossingId });
}
