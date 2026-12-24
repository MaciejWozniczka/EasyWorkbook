namespace EasyWorkbook.Samples;

/// <summary>Stage 4: a pivot table with rows, columns, a filter and values, and one with a calculated field.</summary>
internal static class PivotTablesSample
{
    public static void Create(string path)
    {
        using var app = new Application();
        var wb = app.Workbooks.Add();
        var data = wb.Worksheets[1];
        data.Name = "Data";
        FillData(data);

        var report = wb.Worksheets.Add(After: data);
        report.Name = "Report";
        var cache = wb.PivotCaches.Create(XlPivotTableSourceType.xlDatabase, data.ListObjects["Costs"]);
        CreateSummary(cache, report);
        CreateMargins(cache, report);
        wb.SaveAs(path);
    }

    private static void FillData(Worksheet ws)
    {
        string[] sites = ["Bridge", "School", "Office"];
        string[] categories = ["Materials", "Labor", "Equipment"];
        ws.Range["A1:F1"].Value = new object[,] { { "Date", "Site", "Category", "Supplier", "Cost", "Price" } };
        for (var row = 2; row <= 61; row++)
        {
            ws.Cells[row, 1].Value = new DateTime(2026, 1, 1).AddDays(row * 5);
            ws.Cells[row, 2].Value = sites[row % 3];
            ws.Cells[row, 3].Value = categories[row / 3 % 3];
            ws.Cells[row, 4].Value = $"Supplier {row % 4 + 1}";
            ws.Cells[row, 5].Value = 100 + (row * 37 % 400);
            ws.Cells[row, 6].Value = 150 + (row * 53 % 500);
        }

        ws.ListObjects.Add(XlListObjectSourceType.xlSrcRange, ws.Range["A1:F61"], XlYesNoGuess.xlYes).Name = "Costs";
        ws.Columns["A:F"].AutoFit();
    }

    private static void CreateSummary(PivotCache cache, Worksheet ws)
    {
        var table = cache.CreatePivotTable(ws.Range["A3"], "Summary");
        table.PivotFields["Supplier"].Orientation = XlPivotFieldOrientation.xlPageField;
        table.PivotFields["Site"].Orientation = XlPivotFieldOrientation.xlRowField;
        table.PivotFields["Category"].Orientation = XlPivotFieldOrientation.xlColumnField;
        table.AddDataField(table.PivotFields["Cost"], "Total cost", XlConsolidationFunction.xlSum).NumberFormat = "#,##0";
        table.PivotFields["Site"].AutoSort(XlSortOrder.xlDescending, "Total cost");
        table.TableStyle2 = "PivotStyleMedium9";
    }

    private static void CreateMargins(PivotCache cache, Worksheet ws)
    {
        var table = cache.CreatePivotTable(ws.Range["H3"], "Margins");
        table.RowAxisLayout(XlLayoutRowType.xlTabularRow);
        table.PivotFields["Site"].Orientation = XlPivotFieldOrientation.xlRowField;
        table.PivotFields["Category"].Orientation = XlPivotFieldOrientation.xlRowField;
        table.PivotFields["Category"].PivotItems["Equipment"].Visible = false;
        table.CalculatedFields.Add("Margin", "=Price-Cost");
        table.AddDataField(table.PivotFields["Cost"], "Average cost", XlConsolidationFunction.xlAverage).NumberFormat = "#,##0.00";
        table.AddDataField(table.PivotFields["Margin"], "Total margin").NumberFormat = "#,##0";
        table.TableStyle2 = "PivotStyleLight16";
        table.ShowTableStyleRowStripes = true;
    }
}
