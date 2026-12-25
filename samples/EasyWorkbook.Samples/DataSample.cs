using System.ComponentModel;

namespace EasyWorkbook.Samples;

/// <summary>Lists of objects as tables, and formulas whose results spill (Excel 2021 or 365).</summary>
internal static class DataSample
{
    private static readonly string[] Clients = ["Łódź Trade", "Nova", "Orion", "=not a formula"];

    public static void Create(string path)
    {
        using var app = new Application();
        var wb = app.Workbooks.Add();
        var ws = wb.Worksheets[1];
        ws.Name = "Orders";

        var orders = Enumerable.Range(1, 40)
            .Select(id => new Order(id, Clients[id % Clients.Length], id * 12.5m, new DateTime(2026, 1, 1).AddDays(id * 3)));
        var data = ws.Range["A1"].CopyFromCollection(orders);
        ws.ListObjects.Add(XlListObjectSourceType.xlSrcRange, data).Name = "Orders";
        ws.Columns["C"].NumberFormat = "#,##0.00";
        ws.Columns["A:D"].AutoFit();

        ws.Range["F1:G1"].Value = new[] { "Client", "Total" };
        ws.Range["F1:G1"].Font.Bold = true;
        ws.Range["F2"].Formula2 = "=SORT(UNIQUE(Orders[Client name]))";
        ws.Range["G2"].Formula2 = "=SUMIFS(Orders[Price],Orders[Client name],F2#)";
        ws.Range["I1"].Value = "Average with LET (expected 256.25)";
        ws.Range["I2"].Formula = "=LET(total,SUM(Orders[Price]),number,ROWS(Orders[Price]),total/number)";
        ws.Columns["F:I"].ColumnWidth = 18;

        wb.SaveAs(path);
    }

    private sealed record Order(int Id, [property: DisplayName("Client name")] string Client, decimal Price, DateTime Date);
}
