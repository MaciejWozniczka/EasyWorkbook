namespace EasyWorkbook.Samples;

/// <summary>Stage 1: opens a report, appends rows, inserts a column in the middle and saves it.</summary>
internal static class CellsSample
{
    public static void Create(string path)
    {
        using var app = new Application();
        var wb = app.Workbooks.Add();
        var ws = wb.Worksheets[1];
        ws.Name = "Sales";
        ws.Range["A1:D1"].Value = new[] { "Date", "Product", "Quantity", "Price" };
        for (var row = 2; row <= 11; row++)
        {
            AddOrder(ws, row);
        }

        wb.SaveAs(path);

        // The same steps on a file that already exists.
        var opened = app.Workbooks.Open(path);
        ws = opened.Worksheets["Sales"];
        var lastRow = ws.Cells[ws.Rows.Count, 1].End[XlDirection.xlUp].Row;
        for (var row = lastRow + 1; row <= lastRow + 1000; row++)
        {
            AddOrder(ws, row);
        }

        lastRow = ws.UsedRange.Rows.Count;
        ws.Range["E1"].Value = "Total";
        ws.Range[$"E2:E{lastRow}"].Formula = "=C2*D2";
        ws.Columns["C"].Insert();
        ws.Range["C1"].Value = "Inserted column";

        var summary = opened.Worksheets.Add(After: ws);
        summary.Name = "Summary";
        summary.Range["A1:A3"].Value = new object[,] { { "Orders" }, { "Total" }, { "Total of Product 1" } };
        summary.Range["B1"].Formula = $"=COUNTA(Sales!A2:A{lastRow})";
        summary.Range["B2"].Formula = $"=SUM(Sales!F2:F{lastRow})";
        summary.Range["B3"].Formula = $"=SUMIFS(Sales!F2:F{lastRow},Sales!B2:B{lastRow},\"Product 1\")";
        opened.Save();
    }

    private static void AddOrder(Worksheet ws, int row)
    {
        ws.Cells[row, 1].Value = new DateTime(2026, 1, 1).AddDays(row);
        ws.Cells[row, 2].Value = $"Product {row % 5 + 1}";
        ws.Cells[row, 3].Value = row % 7 + 1;
        ws.Cells[row, 4].Value = 9.99m + row % 3;
    }
}
