using System.Drawing;

namespace EasyWorkbook.Tests;

public class ChartTests : SheetTest
{
    public ChartTests() => Ws.Range["A1:D5"].Value = new object?[,]
    {
        { null, "North", "South", "West" }, { "Q1", 10, 20, 5 }, { "Q2", 15, 18, 7 }, { "Q3", 12, 25, 9 }, { "Q4", 20, 30, 11 },
    };

    public static TheoryData<XlChartType> AllTypes => new(Enum.GetValues<XlChartType>());

    [Theory]
    [MemberData(nameof(AllTypes))]
    public void Every_type_is_valid_and_read_back(XlChartType type)
    {
        Ws.Shapes.AddChart2(type, 200, 20).Chart.SetSourceData(Ws.Range["A1:D5"]);

        var chart = Wb.Reopen().Worksheets[1].ChartObjects[1].Chart;

        Assert.Equal(type, chart.ChartType);
        Assert.Equal(type == XlChartType.xlBubble ? 2 : 3, chart.SeriesCollection.Count);
    }

    [Theory]
    [MemberData(nameof(AllTypes))]
    public void Type_can_be_changed_later(XlChartType type)
    {
        var chart = AddChart();
        chart.SeriesCollection[1].HasDataLabels = true;
        chart.SeriesCollection[1].DataLabels.Position = XlDataLabelPosition.xlLabelPositionInsideBase;
        chart.SeriesCollection[1].Trendlines.Add();
        chart.SeriesCollection[2].Format.Fill.ForeColor.RGB = Color.Red;

        chart.ChartType = type;

        Assert.Equal(type, chart.ChartType);
        Assert.Equal("$B$2:$B$5", ((Range)chart.SeriesCollection[1].Values!).Address);
        Assert.Equal("$A$2:$A$5", ((Range)chart.SeriesCollection[1].XValues!).Address);
        Wb.SaveValid();
        chart.ChartType = XlChartType.xlColumnClustered;
        Assert.Equal(Color.Red.ToArgb(), chart.SeriesCollection[2].Format.Fill.ForeColor.RGB!.Value.ToArgb());
        Wb.SaveValid();
    }

    [Fact]
    public void Source_data_is_divided_into_series()
    {
        var chart = AddChart();

        Assert.Equal(["North", "South", "West"], chart.SeriesCollection.Select(series => series.Name));
        Assert.True(chart.HasLegend);
        chart.SetSourceData(Ws.Range["A1:D5"], XlRowCol.xlRows);
        Assert.Equal(["Q1", "Q2", "Q3", "Q4"], chart.SeriesCollection.Select(series => series.Name));
        Assert.Equal("$B$1:$D$1", ((Range)chart.SeriesCollection[1].XValues!).Address);
    }

    [Theory]
    [InlineData("B2:B5", 1, null)]
    [InlineData("B1:B5", 1, "$B$2:$B$5")]
    [InlineData("B2:C5", 2, "$B$2:$B$5")]
    [InlineData("A2:B5", 1, "$B$2:$B$5")]
    public void Headers_are_found_only_when_present(string source, int count, string? values)
    {
        var chart = Ws.Shapes.AddChart2(XlChartType.xlLine, 0, 0).Chart;
        chart.SetSourceData(Ws.Range[source]);

        Assert.Equal(count, chart.SeriesCollection.Count);
        Assert.Equal(values ?? Ws.Range[source].Address, ((Range)chart.SeriesCollection[1].Values!).Address);
    }

    [Fact]
    public void Combination_chart_uses_secondary_axes()
    {
        var chart = AddChart();
        var line = chart.SeriesCollection["West"];
        line.ChartType = XlChartType.xlLineMarkers;
        line.AxisGroup = XlAxisGroup.xlSecondary;
        chart.Axes[XlAxisType.xlValue, XlAxisGroup.xlSecondary].MaximumScale = 50;
        chart.Axes[XlAxisType.xlValue].HasTitle = true;
        chart.Axes[XlAxisType.xlValue].AxisTitle.Text = "Sales";

        chart = Wb.Reopen().Worksheets[1].ChartObjects[1].Chart;

        Assert.Null(chart.ChartType);
        Assert.Equal(2, chart.ChartGroups.Count);
        Assert.Equal(XlAxisGroup.xlSecondary, chart.SeriesCollection["West"].AxisGroup);
        Assert.Equal(XlAxisGroup.xlPrimary, chart.SeriesCollection["North"].AxisGroup);
        Assert.Equal(50, chart.Axes[XlAxisType.xlValue, XlAxisGroup.xlSecondary].MaximumScale);
        Assert.Null(chart.Axes[XlAxisType.xlValue].MaximumScale);
        Assert.Equal("Sales", chart.Axes[XlAxisType.xlValue].AxisTitle.Text);

        chart.SeriesCollection["West"].AxisGroup = XlAxisGroup.xlPrimary;
        Assert.Throws<InvalidOperationException>(() => chart.Axes[XlAxisType.xlValue, XlAxisGroup.xlSecondary]);
        chart.Workbook.SaveValid();
    }

    [Fact]
    public void Primary_axes_stay_primary_when_types_change()
    {
        var chart = AddChart();
        chart.SeriesCollection[3].AxisGroup = XlAxisGroup.xlSecondary;
        chart.SeriesCollection[1].ChartType = XlChartType.xlLine;
        chart.SeriesCollection[2].ChartType = XlChartType.xlLine;

        Assert.Equal(XlAxisGroup.xlPrimary, chart.SeriesCollection[1].AxisGroup);
        Assert.Equal(XlAxisGroup.xlSecondary, chart.SeriesCollection[3].AxisGroup);
        Wb.SaveValid();
    }

    [Fact]
    public void Types_that_cannot_share_axes_are_rejected()
    {
        var chart = AddChart();

        Assert.Throws<InvalidOperationException>(() => chart.SeriesCollection[1].ChartType = XlChartType.xlPie);
        Assert.Throws<InvalidOperationException>(() => chart.SeriesCollection[1].ChartType = XlChartType.xlXYScatter);
        Assert.Equal(XlChartType.xlColumnClustered, chart.ChartType);
        Wb.SaveValid();
    }

    [Fact]
    public void Series_can_be_built_by_hand()
    {
        var chart = Ws.ChartObjects.Add(100, 100, 300, 200).Chart;
        chart.ChartType = XlChartType.xlXYScatterLines;
        var series = chart.SeriesCollection.NewSeries();
        series.Name = "By hand";
        series.XValues = new[] { 1.5, 2, 3 };
        series.Values = "=Sheet1!$B$2:$B$4";
        series.MarkerStyle = XlMarkerStyle.xlMarkerStyleDiamond;
        series.MarkerSize = 9;
        series.Format.Line.Weight = 2.5;
        series.Format.Line.ForeColor.ObjectThemeColor = MsoThemeColorIndex.msoThemeColorAccent2;
        series.Format.Line.DashStyle = MsoLineDashStyle.msoLineDash;
        series.Trendlines.Add(XlTrendlineType.xlPolynomial, Order: 3, DisplayEquation: true);

        series = Wb.Reopen().Worksheets[1].ChartObjects[1].Chart.SeriesCollection["By hand"];

        Assert.Equal([1.5, 2.0, 3.0], (object[])series.XValues!);
        Assert.Equal("$B$2:$B$4", ((Range)series.Values!).Address);
        Assert.Equal(XlMarkerStyle.xlMarkerStyleDiamond, series.MarkerStyle);
        Assert.Equal(2.5, series.Format.Line.Weight);
        Assert.Equal(MsoThemeColorIndex.msoThemeColorAccent2, series.Format.Line.ForeColor.ObjectThemeColor);
        Assert.Equal(MsoLineDashStyle.msoLineDash, series.Format.Line.DashStyle);
        Assert.True(series.Trendlines[1].DisplayEquation);
    }

    [Fact]
    public void Titles_labels_and_points_survive_saving()
    {
        var chart = AddChart();
        chart.HasTitle = true;
        chart.ChartTitle.Text = "Sales\nby quarter";
        chart.ChartTitle.Font.Size = 20;
        chart.ChartTitle.Font.Color = Color.Navy;
        chart.Legend.Position = XlLegendPosition.xlLegendPositionTop;
        chart.ChartArea.Format.Fill.ForeColor.RGB = Color.Beige;
        chart.PlotArea.Format.Fill.Visible = false;
        chart.ChartGroups[1].GapWidth = 40;
        var axis = chart.Axes[XlAxisType.xlValue];
        axis.MinimumScale = 0;
        axis.MajorUnit = 5;
        axis.TickLabels.NumberFormat = "0 zł";
        axis.HasMajorGridlines = false;
        var labels = chart.SeriesCollection[1].DataLabels;
        labels.Position = XlDataLabelPosition.xlLabelPositionInsideEnd;
        labels.NumberFormat = "0.0";
        labels.Font.Bold = true;
        chart.SeriesCollection[1].Points[3].Format.Fill.ForeColor.RGB = Color.Gold;
        chart.SeriesCollection[1].Points[1].Format.Fill.Visible = false;

        chart = Wb.Reopen().Worksheets[1].ChartObjects[1].Chart;

        Assert.Equal("Sales\nby quarter", chart.ChartTitle.Text);
        Assert.Equal(20, chart.ChartTitle.Font.Size);
        Assert.Equal(Color.Navy.ToArgb(), chart.ChartTitle.Font.Color!.Value.ToArgb());
        Assert.Equal(XlLegendPosition.xlLegendPositionTop, chart.Legend.Position);
        Assert.Equal(40, chart.ChartGroups[1].GapWidth);
        Assert.Equal(5, chart.Axes[XlAxisType.xlValue].MajorUnit);
        Assert.Equal("0 \"zł\"", chart.Axes[XlAxisType.xlValue].TickLabels.NumberFormat);
        Assert.False(chart.Axes[XlAxisType.xlValue].HasMajorGridlines);
        Assert.Equal(XlDataLabelPosition.xlLabelPositionInsideEnd, chart.SeriesCollection[1].DataLabels.Position);
        Assert.Equal(Color.Gold.ToArgb(), chart.SeriesCollection[1].Points[3].Format.Fill.ForeColor.RGB!.Value.ToArgb());
        Assert.False(chart.SeriesCollection[1].Points[1].Format.Fill.Visible);
        Assert.False(chart.PlotArea.Format.Fill.Visible);
    }

    [Fact]
    public void Numbers_must_be_finite()
    {
        var chart = AddChart();

        Assert.Throws<ArgumentException>(() => chart.SeriesCollection[1].Values = new[] { 1, double.NaN });
        Assert.Throws<ArgumentException>(() => chart.Axes[XlAxisType.xlValue].MaximumScale = double.PositiveInfinity);
        Assert.Throws<ArgumentOutOfRangeException>(() => chart.Axes[XlAxisType.xlValue].MajorUnit = double.NaN);
    }

    [Fact]
    public void Title_can_come_from_a_cell()
    {
        var chart = AddChart();
        chart.HasTitle = true;
        Assert.Equal(string.Empty, chart.ChartTitle.Text);
        chart.ChartTitle.Font.Bold = true;
        chart.ChartTitle.Text = "=Sheet1!$B$1";

        Assert.Equal("North", chart.ChartTitle.Text);
        Assert.True(chart.ChartTitle.Font.Bold);
        Wb.SaveValid();
    }

    [Fact]
    public void Wrong_label_position_is_rejected()
    {
        var chart = AddChart();
        chart.ChartType = XlChartType.xlColumnStacked;

        Assert.Throws<ArgumentException>(
            () => chart.SeriesCollection[1].DataLabels.Position = XlDataLabelPosition.xlLabelPositionOutsideEnd);
        Assert.Throws<InvalidOperationException>(() => chart.SeriesCollection[1].Trendlines.Add());
        Assert.Throws<InvalidOperationException>(() => chart.Axes[XlAxisType.xlCategory].MinimumScale = 1);
    }

    [Fact]
    public void Chart_follows_moved_cells_and_renamed_sheets()
    {
        var chart = AddChart();
        Ws.Rows[1].Insert();
        Ws.Name = "Data";

        Assert.Equal("$B$3:$B$6", ((Range)chart.SeriesCollection[1].Values!).Address);
        Assert.Equal("North", chart.SeriesCollection[1].Name);
        Ws.Copy(After: Ws);
        Assert.Equal(Wb.ActiveSheet, ((Range)Wb.ActiveSheet.ChartObjects[1].Chart.SeriesCollection[1].Values!).Worksheet);
        Wb.SaveValid();
    }

    [Fact]
    public void Deleted_series_and_charts_leave_nothing()
    {
        var chart = AddChart();
        chart.SeriesCollection[2].Delete();

        Assert.Equal(["North", "West"], chart.SeriesCollection.Select(series => series.Name));
        chart.Parent.Delete();
        Assert.Empty(Ws.ChartObjects);
        Assert.Empty(Ws.Part.DrawingsPart!.ChartParts);
        Wb.SaveValid();
    }

    private Chart AddChart()
    {
        var chart = Ws.ChartObjects.Add(200, 20, 360, 220).Chart;
        chart.SetSourceData(Ws.Range["A1:D5"]);
        return chart;
    }
}
