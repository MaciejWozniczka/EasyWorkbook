using System.Drawing;

namespace EasyWorkbook.Samples;

/// <summary>Stage 3: one chart of each family and a combination chart.</summary>
internal static class ChartsSample
{
    public static void Create(string path)
    {
        using var app = new Application();
        var wb = app.Workbooks.Add();
        var data = wb.Worksheets[1];
        data.Name = "Data";
        data.Range["A1:D7"].Value = new object?[,]
        {
            { "Month", "Plan", "Actual", "Workers" },
            { "Jan", 120, 100, 12 }, { "Feb", 130, 128, 14 }, { "Mar", 150, 161, 18 },
            { "Apr", 170, 165, 21 }, { "May", 180, 190, 22 }, { "Jun", 200, 214, 25 },
        };

        CreateCombination(data);
        CreateGallery(wb.Worksheets.Add(After: data), data);
        data.Activate();
        wb.SaveAs(path);
    }

    private static void CreateCombination(Worksheet ws)
    {
        var chartObject = ws.ChartObjects.Add(ws.Range["F2"].Left, ws.Range["F2"].Top, 520, 300);
        chartObject.Name = "Plan and actual";
        var chart = chartObject.Chart;
        chart.SetSourceData(ws.Range["A1:D7"]);

        var workers = chart.SeriesCollection["Workers"];
        workers.ChartType = XlChartType.xlLineMarkers;
        workers.AxisGroup = XlAxisGroup.xlSecondary;
        workers.Format.Line.ForeColor.RGB = Color.DarkOrange;
        workers.DataLabels.Position = XlDataLabelPosition.xlLabelPositionAbove;

        chart.SeriesCollection["Plan"].Format.Fill.ForeColor.RGB = Color.LightSteelBlue;
        chart.SeriesCollection["Actual"].Format.Fill.ForeColor.RGB = Color.SteelBlue;
        chart.SeriesCollection["Actual"].Trendlines.Add(XlTrendlineType.xlLinear, DisplayRSquared: true);

        chart.HasTitle = true;
        chart.ChartTitle.Text = "Costs and workers";
        chart.ChartTitle.Font.Bold = true;
        var costs = chart.Axes[XlAxisType.xlValue];
        costs.HasTitle = true;
        costs.AxisTitle.Text = "Cost";
        costs.TickLabels.NumberFormat = "0 zł";
        costs.MinimumScale = 0;
        chart.Axes[XlAxisType.xlValue, XlAxisGroup.xlSecondary].MaximumScale = 40;
    }

    private static void CreateGallery(Worksheet ws, Worksheet data)
    {
        ws.Name = "Gallery";
        XlChartType[] types =
        [
            XlChartType.xlColumnStacked, XlChartType.xlBarClustered, XlChartType.xlLine,
            XlChartType.xlAreaStacked, XlChartType.xlPie, XlChartType.xlDoughnut,
            XlChartType.xlRadarMarkers, XlChartType.xlXYScatterSmooth, XlChartType.xlBubble,
        ];
        for (var index = 0; index < types.Length; index++)
        {
            var type = types[index];
            var chart = ws.Shapes.AddChart2(type, 10 + (index % 3 * 260), 10 + (index / 3 * 190), 250, 180).Chart;
            var isSingle = type is XlChartType.xlPie or XlChartType.xlDoughnut;
            chart.SetSourceData(data.Range[type == XlChartType.xlBubble ? "B1:D7" : isSingle ? "A1:B7" : "A1:C7"]);
            chart.HasTitle = true;
            chart.ChartTitle.Text = type.ToString();
            chart.ChartTitle.Font.Size = 11;
            if (isSingle)
            {
                chart.SeriesCollection[1].DataLabels.ShowValue = false;
                chart.SeriesCollection[1].DataLabels.ShowPercentage = true;
            }
        }
    }
}
