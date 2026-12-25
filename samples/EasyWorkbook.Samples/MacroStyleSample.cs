using System.Drawing;

namespace EasyWorkbook.Samples;

/// <summary>Members often met in recorded macros: filling, cleaning and dividing data, formatted characters, printing.</summary>
internal static class MacroStyleSample
{
    public static void Create(string path)
    {
        using var app = new Application();
        app.ScreenUpdating = false;
        var wb = app.Workbooks.Add();
        wb.Title = "Members met in macros";
        wb.Author = "EasyWorkbook";

        Fill(wb.Worksheets[1]);
        CleanData(wb.Worksheets.Add(After: wb.Worksheets[1]));
        Print(wb.Worksheets.Add(After: wb.Worksheets[2]));
        wb.Worksheets[1].Activate();
        wb.Worksheets[1].Range["B2"].Select();
        app.ScreenUpdating = true;
        wb.SaveAs(path);
    }

    private static void Fill(Worksheet ws)
    {
        ws.Name = "AutoFill";
        ws.Range["A1:F1"].Value = new[] { "Day", "Month end", "Weekday", "Quarter", "Trend", "Formula" };
        ws.Range["A2:E2"].Value = new object[] { "Monday", new DateTime(2026, 1, 31), new DateTime(2026, 1, 1), "Q1", 10 };
        ws.Range["E3"].Value = 12.5;
        ws.Range["F2"].Formula = "=E2*2";
        ws.Range["A2"].AutoFill(ws.Range["A2:A13"]);
        ws.Range["B2"].AutoFill(ws.Range["B2:B13"], XlAutoFillType.xlFillMonths);
        ws.Range["C2"].AutoFill(ws.Range["C2:C13"], XlAutoFillType.xlFillWeekdays);
        ws.Range["D2"].AutoFill(ws.Range["D2:D13"]);
        ws.Range["E2:E3"].AutoFill(ws.Range["E2:E13"]);
        ws.Range["F2"].AutoFill(ws.Range["F2:F13"]);
        ws.Columns["A:F"].ColumnWidth = 13;

        var title = ws.Range["H1"];
        title.Value = "Only this word is red";
        title.Characters[11, 4].Font.Color = Color.Red;
        title.Characters[11, 4].Font.Bold = true;
        ws.Shapes.AddTextbox(MsoTextOrientation.msoTextOrientationHorizontal, ws.Range["H3"].Left, ws.Range["H3"].Top, 180, 50)
            .TextFrame2.TextRange.Text = "A text box\nwith two lines";
    }

    private static void CleanData(Worksheet ws)
    {
        ws.Name = "Cleaning";
        ws.Range["A1:A6"].Value = new[,]
        {
            { "Code;Client;Price" }, { "001;\"Nova; Ltd\";12.50" }, { "002;Orion;8" }, { "001;NOVA; 1" }, { "002;orion;9" }, { "003;Vega;" },
        };
        ws.Range["A1:A6"].TextToColumns(Semicolon: true, FieldInfo: [(1, XlColumnDataType.xlTextFormat)], DecimalSeparator: ".");
        ws.Range["A1:C6"].RemoveDuplicates(Columns: 1, Header: XlYesNoGuess.xlYes);
        if (ws.Range["A1:C4"].SpecialCells(XlCellType.xlCellTypeBlanks) is { } blanks)
        {
            blanks.Interior.Color = Color.Yellow;
        }

        ws.Range["E1"].Value = "Expected: three clients, codes with zeros, one yellow cell";
    }

    private static void Print(Worksheet ws)
    {
        ws.Name = "Printing";
        ws.Range["A1"].Value = 1;
        ws.Range["A1"].AutoFill(ws.Range["A1:A60"], XlAutoFillType.xlFillSeries);
        ws.HPageBreaks.Add(Before: ws.Range["A21"]);
        ws.HPageBreaks.Add(Before: ws.Range["A41"]);
        ws.PageSetup.CenterHeader = "Page &P of &N";
        ws.PageSetup.DifferentFirstPageHeaderFooter = true;
        ws.PageSetup.FirstPage.CenterHeader.Text = "Cover page";
    }
}
