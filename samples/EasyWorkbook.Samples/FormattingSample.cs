using System.Drawing;

namespace EasyWorkbook.Samples;

/// <summary>Stage 2: a formatted report with a table, filters, validation, conditional formats, a picture and print settings.</summary>
internal static class FormattingSample
{
    private const int Rows = 20;

    public static void Create(string path)
    {
        using var app = new Application();
        var wb = app.Workbooks.Add();
        CreateReport(app, wb.Worksheets[1]);
        CreateGallery(wb.Worksheets.Add(After: wb.Worksheets[1]));
        CreateFiltered(wb.Worksheets.Add(After: wb.Worksheets[2]));
        wb.Worksheets[1].Activate();
        wb.SaveAs(path);
    }

    private static void CreateReport(Application app, Worksheet ws)
    {
        ws.Name = "Report";
        ws.Range["A1"].Value = "Costs of construction sites";
        ws.Range["A1:F1"].Merge();
        ws.Range["A1:F1"].Style = "Heading 1";
        ws.Range["A1"].HorizontalAlignment = XlHAlign.xlHAlignCenter;
        ws.Rows[1].RowHeight = 40;

        ws.Range["A3:F3"].Value = new[] { "Site", "Start", "Status", "Planned", "Actual", "Difference" };
        for (var index = 0; index < Rows; index++)
        {
            var row = 4 + index;
            ws.Cells[row, 1].Value = $"Site {index + 1}";
            ws.Cells[row, 2].Value = new DateTime(2026, 1 + (index % 12), 1 + index);
            ws.Cells[row, 3].Value = (index % 3) switch { 0 => "Open", 1 => "Closed", _ => "Late" };
            ws.Cells[row, 4].Value = 100_000 + (index * 7_500);
            ws.Cells[row, 5].Value = 95_000 + (index * 8_200);
        }

        var table = ws.ListObjects.Add(XlListObjectSourceType.xlSrcRange, ws.Range["A3"].CurrentRegion);
        table.Name = "Sites";
        table.ListColumns["Difference"].DataBodyRange!.Formula = "=[@Planned]-[@Actual]";
        table.ShowTotals = true;
        table.ListColumns["Planned"].TotalsCalculation = XlTotalsCalculation.xlTotalsCalculationSum;
        table.ListColumns["Actual"].TotalsCalculation = XlTotalsCalculation.xlTotalsCalculationSum;
        ws.Range["D:F"].NumberFormat = "#,##0.00";

        var status = ws.Range["Sites[Status]"];
        status.Validation.Add(XlDVType.xlValidateList, Formula1: "Open,Closed,Late");
        status.Validation.ErrorMessage = "Choose Open, Closed or Late.";
        var late = status.FormatConditions.Add(XlFormatConditionType.xlCellValue, XlFormatConditionOperator.xlEqual, "=\"Late\"");
        late.Font.Color = Color.DarkRed;
        late.Interior.Color = Color.MistyRose;

        ws.Range["Sites[Planned]"].FormatConditions.AddDatabar().BarColor.Color = Color.SteelBlue;
        ws.Range["Sites[Actual]"].FormatConditions.AddColorScale(3);
        ws.Range["Sites[Difference]"].FormatConditions.AddIconSetCondition().IconSet = XlIconSet.xl3Arrows;

        ws.Range["A4"].AddComment("The first site of the year");
        ws.Hyperlinks.Add(ws.Range["H1"], "https://github.com/MaciejWozniczka/EasyWorkbook", TextToDisplay: "EasyWorkbook");
        ws.Shapes.AddPicture(Picture(), ws.Range["H3"].Left, ws.Range["H3"].Top, Width: 96).AlternativeText = "Color gradient";
        ws.Columns["A:H"].AutoFit();
        ws.Columns["D:F"].ColumnWidth = 14;
        ws.Tab.Color = Color.SeaGreen;

        app.ActiveWindow.SplitRow = 3;
        app.ActiveWindow.FreezePanes = true;
        ws.PageSetup.Orientation = XlPageOrientation.xlLandscape;
        ws.PageSetup.PaperSize = XlPaperSize.xlPaperA4;
        ws.PageSetup.PrintTitleRows = "$3:$3";
        ws.PageSetup.FitToPagesWide = 1;
        ws.PageSetup.FitToPagesTall = null;
        ws.PageSetup.CenterFooter = "Page &P of &N";
    }

    private static void CreateGallery(Worksheet ws)
    {
        ws.Name = "Formats";
        ws.Range["B2"].Value = "Bold";
        ws.Range["B2"].Font.Bold = true;
        ws.Range["B3"].Value = "Theme color";
        ws.Range["B3"].Font.ThemeColor = XlThemeColor.xlThemeColorAccent2;
        ws.Range["B4"].Value = "Pattern";
        ws.Range["B4"].Interior.Pattern = XlPattern.xlPatternLightUp;
        ws.Range["B5"].Value = "Rotated";
        ws.Range["B5"].Orientation = 45;
        ws.Range["B6"].Value = "Text that is wrapped into several lines";
        ws.Range["B6"].WrapText = true;
        ws.Rows[6].AutoFit();

        var grid = ws.Range["D2:F6"];
        grid.Value = 1234.5;
        grid.NumberFormat = "#,##0.00 zł";
        grid.Borders.LineStyle = XlLineStyle.xlContinuous;
        grid.Borders[XlBordersIndex.xlInsideHorizontal].LineStyle = XlLineStyle.xlDot;
        grid.BorderAround(Weight: XlBorderWeight.xlThick, Color: Color.Navy);
        grid.Columns.AutoFit();

        string[] styles = ["Good", "Bad", "Neutral", "Heading 1", "Heading 2", "Total", "Percent"];
        for (var index = 0; index < styles.Length; index++)
        {
            ws.Cells[2 + index, 8].Value = styles[index];
            ws.Cells[2 + index, 8].Style = styles[index];
        }

        ws.Rows["10:14"].Group();
        ws.Range["A10"].Value = "Grouped rows 10 to 14";
        ws.Protect("test", AllowFormattingColumns: true);
    }

    private static void CreateFiltered(Worksheet ws)
    {
        ws.Name = "Filtered";
        ws.Range["A1:B1"].Value = new[] { "Name", "Amount" };
        for (var row = 2; row <= 31; row++)
        {
            ws.Cells[row, 1].Value = $"Item {row % 4}";
            ws.Cells[row, 2].Value = row * 10;
        }

        ws.Range["A1"].AutoFilter(Field: 1, Criteria1: "Item 1", Operator: XlAutoFilterOperator.xlOr, Criteria2: "Item 2");
        ws.Range["A1"].AutoFilter(Field: 2, Criteria1: ">100");
    }

    /// <summary>A small 24-bit BMP picture, so that the sample needs no files.</summary>
    private static MemoryStream Picture()
    {
        const int size = 64;
        const int header = 54;
        var stream = new MemoryStream();
        using var writer = new BinaryWriter(stream, System.Text.Encoding.ASCII, leaveOpen: true);
        writer.Write("BM"u8);
        writer.Write(header + (size * size * 3));
        writer.Write(0);
        writer.Write(header);
        writer.Write(40);
        writer.Write(size);
        writer.Write(size);
        writer.Write((short)1);
        writer.Write((short)24);
        writer.Write(new byte[24]);
        for (var pixel = 0; pixel < size * size; pixel++)
        {
            writer.Write((byte)(pixel % size * 4));
            writer.Write((byte)(pixel / size * 4));
            writer.Write((byte)120);
        }

        writer.Flush();
        stream.Position = 0;
        return stream;
    }
}
