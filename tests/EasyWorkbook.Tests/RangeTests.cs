using System.Globalization;

namespace EasyWorkbook.Tests;

public class RangeTests : SheetTest
{
    [Fact]
    public void Addresses_follow_VBA()
    {
        Assert.Equal("$B$3", Ws.Cells[3, 2].Address);
        Assert.Equal("$B$3", Ws.Cells[3, "B"].Address);
        Assert.Equal("$A$1:$C$10", Ws.Range["A1", "C10"].Address);
        Assert.Equal("$A$1:$C$10", Ws.Range[Ws.Cells[10, 3], Ws.Cells[1, 1]].Address);
        Assert.Equal("$B:$B", Ws.Columns[2].Address);
        Assert.Equal("$B:$D", Ws.Columns["B:D"].Address);
        Assert.Equal("$2:$4", Ws.Rows["2:4"].Address);
        Assert.Equal("$A$1:$A$2,$C$3", Ws.Range["A1:A2,C3"].Address);
        Assert.Equal("B3", Ws.Range["B3"].GetAddress(false, false));
        Assert.Equal("R3C2", Ws.Range["B3"].GetAddress(ReferenceStyle: XlReferenceStyle.xlR1C1));
        Assert.Equal("'[Book1]Sheet1'!$B$3", Ws.Range["B3"].GetAddress(External: true));
        Assert.Equal(1_048_576, Ws.Rows.Count);
        Assert.Equal(16_384, Ws.Columns.Count);
        Assert.Throws<OverflowException>(() => Ws.Cells.Count);
        Assert.Equal(17_179_869_184, Ws.Cells.CountLarge);
    }

    [Fact]
    public void Relative_navigation_follows_VBA()
    {
        var range = Ws.Range["B2:D5"];

        Assert.Equal("$C$3", range.Cells[2, 2].Address);
        Assert.Equal("$B$3", range.Cells[4].Address);
        Assert.Equal("$B$6", range.Cells[13].Address);
        Assert.Equal("$B$3:$D$3", range.Rows[2].Address);
        Assert.Equal("$C$2:$C$5", range.Columns[2].Address);
        Assert.Equal("$C$2:$C$5", range.Columns["B"].Address);
        Assert.Equal("$C$3:$E$6", range.Offset[1, 1].Address);
        Assert.Equal("$B$2", range.Resize[1, 1].Address);
        Assert.Equal("$B$2:$D$2", range.Resize[1].Address);
        Assert.Equal("$2:$5", range.EntireRow.Address);
        Assert.Equal("$B:$D", range.EntireColumn.Address);
        Assert.Equal(4, range.Rows.Count);
        Assert.Equal(12, range.Count);
        Assert.Equal(["$B$2:$B$5", "$C$2:$C$5", "$D$2:$D$5"], range.Columns.Select(column => column.Address));
        Assert.Throws<ArgumentOutOfRangeException>(() => Ws.Range["A1"].Offset[-1, 0]);
    }

    [Fact]
    public void Values_keep_their_types()
    {
        var date = new DateTime(2026, 12, 24, 18, 30, 0);
        Ws.Range["A1"].Value = 5;
        Ws.Range["A2"].Value = 1.25m;
        Ws.Range["A3"].Value = "tekst";
        Ws.Range["A4"].Value = true;
        Ws.Range["A5"].Value = date;
        Ws.Range["A6"].Value = XlCVError.xlErrNA;
        Ws.Range["A7"].Value = "'=not a formula";
        Ws.Range["A8"].Value = "  spaces \n and \u0007 control _x0041_";
        Ws.Range["A9"].Value = new DateOnly(2026, 1, 2);

        var ws = Wb.Reopen().Worksheets[1];

        Assert.Equal(5.0, ws.Range["A1"].Value);
        Assert.Equal(1.25, ws.Range["A2"].Value);
        Assert.Equal("tekst", ws.Range["A3"].Value);
        Assert.Equal(true, ws.Range["A4"].Value);
        Assert.Equal(date, ws.Range["A5"].Value);
        Assert.Equal(date.ToOADate(), ws.Range["A5"].Value2);
        Assert.Equal(XlCVError.xlErrNA, ws.Range["A6"].Value);
        Assert.Equal("=not a formula", ws.Range["A7"].Value);
        Assert.Equal("  spaces \n and \u0007 control _x0041_", ws.Range["A8"].Value);
        Assert.Equal(new DateTime(2026, 1, 2), ws.Range["A9"].Value);
        Assert.Null(ws.Range["B1"].Value);
    }

    [Fact]
    public void Arrays_are_read_from_one_and_written_from_any_base()
    {
        Ws.Range["B2:C3"].Value = new object?[,] { { 1, "x" }, { 2, null } };
        var values = (object?[,])Ws.Range["B2:C3"].Value!;
        Assert.Equal(1, values.GetLowerBound(0));
        Assert.Equal(1.0, values[1, 1]);
        Assert.Equal("x", values[1, 2]);
        Assert.Null(values[2, 2]);

        Ws.Range["E1:F2"].Value = values;
        Assert.Equal(2.0, Ws.Range["E2"].Value);

        Ws.Range["H1:J2"].Value = new[] { 1, 2 };
        Assert.Equal(2.0, Ws.Range["I2"].Value);
        Assert.Equal(XlCVError.xlErrNA, Ws.Range["J1"].Value);

        Ws.Range["A10:B11"].Value = 7;
        Assert.Equal(7.0, Ws.Range["B11"].Value);
    }

    [Fact]
    public void Unsupported_values_are_rejected()
    {
        Assert.Throws<ArgumentException>(() => Ws.Range["A1"].Value = double.NaN);
        Assert.Throws<ArgumentException>(() => Ws.Range["A1"].Value = new object());
        Assert.Throws<ArgumentException>(() => Ws.Range["A1"].Value = new string('x', 32_768));
        Assert.Throws<ArgumentException>(() => Ws.Range["Nothing"]);
        Assert.Throws<ArgumentException>(() => Ws.Range["Other!A1"]);
    }

    [Fact]
    public void Formulas_are_adjusted_for_each_cell()
    {
        Ws.Range["C1:C3"].Formula = "=A1*$B$1";
        Assert.Equal("=A3*$B$1", Ws.Range["C3"].Formula);
        Ws.Range["D1:D3"].FormulaR1C1 = "=RC[-1]+1";
        Assert.Equal("=C2+1", Ws.Range["D2"].Formula);
        Assert.Equal("=RC[-1]+1", Ws.Range["D3"].FormulaR1C1);
        Ws.Range["E1:E2"].Value = "=A1";
        Assert.Equal("=A2", Ws.Range["E2"].Formula);
        Ws.Range["F1:F2"].FormulaArray = "=A1:A2*2";
        Ws.Range["G1"].Formula = "=XLOOKUP(1,A:A,B:B)";

        Assert.True(Ws.Range["C1:C3"].HasFormula);
        Assert.Null(Ws.Range["B1:C3"].HasFormula);
        Assert.False(Ws.Range["A1"].HasFormula);

        var ws = Wb.Reopen().Worksheets[1];
        Assert.Equal("=A3*$B$1", ws.Range["C3"].Formula);
        Assert.Equal("=A1:A2*2", ws.Range["F1"].FormulaArray);
        Assert.Equal("=XLOOKUP(1,A:A,B:B)", ws.Range["G1"].Formula);
    }

    [Fact]
    public void Formula_without_a_result_cannot_be_read()
    {
        Ws.Range["A1"].Formula = "=1+1";
        var error = Assert.Throws<InvalidOperationException>(() => Ws.Range["A1"].Value);
        Assert.Contains("Sheet1!A1", error.Message);

        var workbook = Wb.ReopenCalculated("2");
        Assert.Equal(2.0, workbook.Worksheets[1].Range["A1"].Value);
        Assert.False(workbook.Worksheets[1].Range["A1"].Value is null);
    }

    [Fact]
    public void Calculation_is_pending_only_after_a_change()
    {
        using var app = new Application();
        Ws.Range["A1"].Formula = "=1+1";
        var workbook = app.Workbooks.Open(Wb.SaveValid());
        Assert.Equal(XlCalculationState.xlDone, app.CalculationState);
        workbook.Worksheets[1].Range["B1"].Value = 1;
        Assert.Equal(XlCalculationState.xlPending, app.CalculationState);
    }

    [Fact]
    public void End_moves_like_ctrl_arrow()
    {
        foreach (var row in new[] { 2, 3, 4, 8 })
        {
            Ws.Cells[row, 1].Value = row;
        }

        Assert.Equal(8, Ws.Cells[Ws.Rows.Count, 1].End[XlDirection.xlUp].Row);
        Assert.Equal(4, Ws.Range["A2"].End[XlDirection.xlDown].Row);
        Assert.Equal(8, Ws.Range["A4"].End[XlDirection.xlDown].Row);
        Assert.Equal(1_048_576, Ws.Range["A8"].End[XlDirection.xlDown].Row);
        Assert.Equal(2, Ws.Range["A1"].End[XlDirection.xlDown].Row);
        Assert.Equal(2, Ws.Range["A4"].End[XlDirection.xlUp].Row);
        Assert.Equal(4, Ws.Range["A8"].End[XlDirection.xlUp].Row);
        Assert.Equal(1, Ws.Range["A2"].End[XlDirection.xlUp].Row);
        Assert.Equal(16_384, Ws.Range["A2"].End[XlDirection.xlToRight].Column);
        Assert.Equal(1, Ws.Range["Z2"].End[XlDirection.xlToLeft].Column);
    }

    [Fact]
    public void Regions_are_found()
    {
        Ws.Range["B2:C4"].Value = 1;
        Ws.Range["D5"].Value = 1;
        Ws.Range["F2"].Value = 1;
        Assert.Equal("$B$2:$D$5", Ws.Range["B2"].CurrentRegion.Address);
        Assert.Equal("$B$2:$F$5", Ws.UsedRange.Address);
        Assert.Equal("$A$1", Wb.Worksheets.Add().UsedRange.Address);
    }

    [Fact]
    public void Union_and_intersect()
    {
        Assert.Equal("$A$1:$A$3,$C$1", App.Union(Ws.Range["A1:A3"], Ws.Range["C1"], Ws.Range["A2"]).Address);
        Assert.Equal("$B$2:$C$3", App.Intersect(Ws.Range["A1:C3"], Ws.Range["B2:D5"])!.Address);
        Assert.Null(App.Intersect(Ws.Range["A1"], Ws.Range["B2"]));
    }

    [Fact]
    public void Clearing_contents_keeps_formats()
    {
        Ws.Range["A1"].Value = new DateTime(2026, 1, 1);
        Ws.Range["A1"].ClearContents();
        Ws.Range["A1"].Value = 1;
        Assert.IsType<DateTime>(Ws.Range["A1"].Value);
        Ws.Range["A1"].Clear();
        Ws.Range["A1"].Value = 1;
        Assert.Equal(1.0, Ws.Range["A1"].Value);
    }

    [Fact]
    public void Text_uses_the_number_format()
    {
        Ws.Range["A1"].Value = new DateTime(2026, 12, 24);
        Ws.Range["A2"].Value = 1.5;
        Assert.Contains("2026", Ws.Range["A1"].Text);
        Assert.Equal(1.5.ToString(), Ws.Range["A2"].Text);
        Assert.Equal(string.Empty, Ws.Range["A3"].Text);
    }

    [Fact]
    public void End_walks_over_blocks_in_every_direction()
    {
        foreach (var address in new[] { "B2", "B3", "B4", "B7", "D2", "E2" })
        {
            Ws.Range[address].Value = 1;
        }

        Ws.Range["B9"].Font.Bold = true;

        Assert.Equal("$B$4", Ws.Range["B2"].End[XlDirection.xlDown].Address);
        Assert.Equal("$B$7", Ws.Range["B4"].End[XlDirection.xlDown].Address);
        Assert.Equal("$B$1048576", Ws.Range["B7"].End[XlDirection.xlDown].Address);
        Assert.Equal("$B$7", Ws.Cells[Ws.Rows.Count, 2].End[XlDirection.xlUp].Address);
        Assert.Equal("$B$4", Ws.Range["B7"].End[XlDirection.xlUp].Address);
        Assert.Equal("$B$2", Ws.Range["B4"].End[XlDirection.xlUp].Address);
        Assert.Equal("$B$1", Ws.Range["B2"].End[XlDirection.xlUp].Address);
        Assert.Equal("$D$2", Ws.Range["B2"].End[XlDirection.xlToRight].Address);
        Assert.Equal("$E$2", Ws.Cells[2, Ws.Columns.Count].End[XlDirection.xlToLeft].Address);
        Assert.Equal("$A$5", Ws.Range["E5"].End[XlDirection.xlToLeft].Address);
    }

    [Fact]
    public void Dates_are_shown_in_the_regional_format_and_must_be_known_to_Excel()
    {
        var culture = CultureInfo.CurrentCulture;
        try
        {
            CultureInfo.CurrentCulture = new CultureInfo("pl-PL");
            Ws.Range["A1"].Value = new DateTime(2026, 12, 24);
            Assert.Equal("24.12.2026", Ws.Range["A1"].Text);
        }
        finally
        {
            CultureInfo.CurrentCulture = culture;
        }

        Ws.Range["A2"].Value = new DateTime(1899, 12, 30, 12, 0, 0);
        Assert.Equal(0.5, Ws.Range["A2"].Value2);
        Ws.Range["A3"].Value = TimeSpan.FromHours(30);
        Ws.Range["A4"].Value = Ws.Range["A3"].Value;
        Assert.Equal(1.25, Ws.Range["A4"].Value2);
        Assert.Throws<ArgumentException>(() => Ws.Range["A1"].Value = default(DateTime));
        Assert.Throws<ArgumentException>(() => Ws.Range["A1"].Value = new DateTime(1899, 12, 29));
    }

    [Fact]
    public void Broken_formulas_do_not_reach_the_file()
    {
        Assert.Throws<ArgumentException>(() => Ws.Range["A1"].Formula = "=SUM(1;2)");
        Assert.Throws<ArgumentException>(() => Ws.Range["A1"].FormulaArray = "=SUM(1");
        Assert.Throws<ArgumentException>(() => Wb.Names.Add("Rate", "=1+"));
        Assert.Throws<ArgumentException>(() => Ws.Range["A1"].Validation.Add(XlDVType.xlValidateCustom, Formula1: "=AND(1;2)"));
        Assert.Null(Ws.Range["A1"].Formula);
    }

    [Fact]
    public void Errors_help_to_find_the_mistake()
    {
        Assert.Contains("'Sheet1'", Assert.Throws<KeyNotFoundException>(() => Wb.Worksheets["Data"]).Message);
        var folder = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N"));
        Assert.Contains(folder, Assert.Throws<DirectoryNotFoundException>(() => Wb.SaveAs(Path.Combine(folder, "a.xlsx"))).Message);
    }
}
