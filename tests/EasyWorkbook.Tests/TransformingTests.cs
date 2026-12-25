using System.Globalization;

namespace EasyWorkbook.Tests;

public class TransformingTests : SheetTest
{
    private static readonly DateTime Day = new(2026, 1, 30);

    [Fact]
    public void Duplicates_are_compared_as_displayed_and_formulas_follow_their_rows()
    {
        Ws.Range["A1:B6"].Value = new object?[,] { { "Name", "No" }, { "Ann", 1 }, { "ANN", 1.0 }, { "Bob", 1 }, { "Ann", 2 }, { "Bob", 1 } };
        Ws.Range["C2:C6"].Formula = "=B2*2";
        Ws.Range["A7:A8"].Value = "below";

        Assert.Equal(2, Ws.Range["A1:C6"].RemoveDuplicates([1, 2], XlYesNoGuess.xlYes));

        Assert.Equal(["Name", "Ann", "Bob", "Ann", "", "", "below", "below"], Ws.Range["A1:A8"].Select(cell => cell.Text));
        Assert.Equal("=B4*2", Ws.Range["C4"].Formula);
        Assert.True(Ws.Range["C5"].Value is null);
        Assert.Equal(1, Ws.Range["A2:A4"].RemoveDuplicates(1));
        Assert.Equal(0, Ws.Range["E1:F9"].RemoveDuplicates());
        Assert.Throws<ArgumentOutOfRangeException>(() => Ws.Range["A1:B2"].RemoveDuplicates(3));
        Assert.Throws<ArgumentOutOfRangeException>(() => Ws.Range["A1:B2"].RemoveDuplicates(0));
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void Table_without_duplicates_gets_smaller(bool withHeader)
    {
        Ws.Range["A1:B5"].Value = new object[,] { { "Name", "No" }, { "a", 1 }, { "a", 1 }, { "b", 1 }, { "a", 1 } };
        var table = Ws.ListObjects.Add(XlListObjectSourceType.xlSrcRange, Ws.Range["A1:B5"]);
        table.ShowTotals = true;
        Ws.Range["A8"].Value = "below";

        Assert.Equal(2, (withHeader ? table.Range : table.DataBodyRange!).RemoveDuplicates(Header: XlYesNoGuess.xlYes));

        Assert.Equal("$A$1:$B$4", table.Range.Address);
        Assert.Equal(["Name", "a", "b", "Total"], Ws.Range["A1:A4"].Select(cell => cell.Text));
        Assert.Equal("below", Ws.Range["A6"].Value);
        Wb.SaveValid();
    }

    [Fact]
    public void Special_cells_are_found_by_kind()
    {
        Ws.Range["A1:C1"].Value = new object[] { "text", 1, true };
        Ws.Range["A2"].Value = XlCVError.xlErrNA;
        Ws.Range["C4"].Formula = "=1+1";
        Ws.Range["A3"].AddComment("note");
        Ws.Range["B2:B3"].Validation.Add(XlDVType.xlValidateList, Formula1: "a,b");
        Ws.Range["A1:B9"].FormatConditions.Add(XlFormatConditionType.xlExpression, Formula1: "=A1>1");
        Ws.Range["B5:B6"].FormatConditions.Add(XlFormatConditionType.xlExpression, Formula1: "=B5>1");
        var all = Ws.Cells;

        Assert.Equal("$A$1:$C$1,$A$2", Find(XlCellType.xlCellTypeConstants));
        Assert.Equal("$A$1:$B$1", all.SpecialCells(XlCellType.xlCellTypeConstants, XlSpecialCellsValue.xlTextValues | XlSpecialCellsValue.xlNumbers)?.Address);
        Assert.Equal("$A$2", all.SpecialCells(XlCellType.xlCellTypeConstants, XlSpecialCellsValue.xlErrors)?.Address);
        Assert.Equal("$C$4", Find(XlCellType.xlCellTypeFormulas));
        Assert.Throws<InvalidOperationException>(() => all.SpecialCells(XlCellType.xlCellTypeFormulas, XlSpecialCellsValue.xlNumbers));
        Assert.Equal("$B$2:$C$2,$A$3:$C$3,$A$4:$B$4", Find(XlCellType.xlCellTypeBlanks));
        Assert.Equal("$C$4", Find(XlCellType.xlCellTypeLastCell));
        Assert.Equal("$A$3", Find(XlCellType.xlCellTypeComments));
        Assert.Equal("$B$2:$B$3", Find(XlCellType.xlCellTypeAllValidation));
        Assert.Equal(18, all.SpecialCells(XlCellType.xlCellTypeAllFormatConditions)!.Count);
        Assert.Null(Ws.Range["A1:C1"].SpecialCells(XlCellType.xlCellTypeBlanks));
        Assert.Equal("$B$2:$C$2,$A$3:$C$3,$A$4:$B$4", Ws.Range["A1"].SpecialCells(XlCellType.xlCellTypeBlanks)?.Address);

        string? Find(XlCellType type) => all.SpecialCells(type)?.Address;
    }

    [Fact]
    public void Blank_rows_can_be_deleted_even_when_found_in_several_columns()
    {
        Ws.Range["A1:C5"].Value = new object?[,] { { 1, 1, 1 }, { null, 2, null }, { 3, 3, 3 }, { 4, null, null }, { 5, 5, 5 } };

        Ws.UsedRange.SpecialCells(XlCellType.xlCellTypeBlanks)!.EntireRow.Delete();

        Assert.Equal([1.0, 3.0, 5.0], Ws.UsedRange.Columns[1].Cells.Select(cell => cell.Value));
    }

    [Fact]
    public void Visible_cells_are_copied_without_gaps()
    {
        Ws.Range["A1:C5"].Value = new object[,] { { "a", "b", "c" }, { 1, 2, 3 }, { 4, 5, 6 }, { 1, 8, 9 }, { 7, 7, 7 } };
        Ws.Range["C2:C5"].Formula = "=A2+1";
        Ws.Range["A1:C5"].AutoFilter(1, 1);
        Ws.Columns["B"].Hidden = true;
        var target = Wb.Worksheets.Add();

        var visible = Ws.Range["A1:C5"].SpecialCells(XlCellType.xlCellTypeVisible)!;
        visible.Copy(target.Range["A1"]);
        visible.Copy();
        target.Range["E1"].PasteSpecial(XlPasteType.xlPasteFormulas, Transpose: true);

        Assert.Equal("$A$1:$A$2,$C$1:$C$2,$A$4,$C$4", visible.Address);
        Assert.Equal(["a", "c", 1.0, "=#REF!+1", 1.0, "=#REF!+1"], ((object?[,])target.Range["A1:B3"].Formula!).Cast<object?>());
        Assert.Equal(["a", 1.0, 1.0], ((object?[,])target.Range["E1:G1"].Formula!).Cast<object?>());
        Assert.Equal("c", target.Range["E2"].Value);
        Assert.Throws<InvalidOperationException>(() => Ws.Range["A1:A2,C5"].Copy());
    }

    [Fact]
    public void Numbers_and_formulas_are_filled()
    {
        Ws.Range["A1:C1"].Value = new object[] { 5, 1, "x" };
        Ws.Range["B2"].Value = 1.1;
        Ws.Range["C2"].Formula = "=A1";
        Ws.Range["A1"].Font.Bold = true;

        Ws.Range["A1:C2"].AutoFill(Ws.Range["A1:C7"]);

        Assert.Equal([5.0, null, 5.0, null, 5.0, null, 5.0], Column("A1:A7"));
        Assert.True(Ws.Range["A7"].Font.Bold);
        Assert.Equal([1.0, 1.1, 1.2, 1.3, 1.4, 1.5, 1.6], Column("B1:B7"));
        Assert.Equal(["x", "=A1", "x", "=A3", "x", "=A5", "x"], Column("C1:C7"));

        Fill("E1", "E1:E3", XlAutoFillType.xlFillSeries, 5);
        Assert.Equal([5.0, 6.0, 7.0], Column("E1:E3"));
        Fill("F1:F2", "F1:F4", XlAutoFillType.xlGrowthTrend, 1, 2);
        Assert.Equal([1.0, 2.0, 4.0, 8.0], Column("F1:F4"));
        Fill("G1:G2", "G1:G4", XlAutoFillType.xlFillCopy, 1, 2);
        Assert.Equal([1.0, 2.0, 1.0, 2.0], Column("G1:G4"));
        Fill("H1:H2", "H1:H4", XlAutoFillType.xlFillFormats, 1, 2);
        Assert.Equal([1.0, 2.0, null, null], Column("H1:H4"));
    }

    [Fact]
    public void Cells_are_filled_in_every_direction()
    {
        Ws.Range["E5:F5"].Value = new object[] { 10, 12 };
        Ws.Range["E5:F5"].AutoFill(Ws.Range["B5:F5"]);
        Assert.Equal([4.0, 6.0, 8.0, 10.0, 12.0], Ws.Range["B5:F5"].Select(cell => cell.Value));

        Ws.Range["H9:H10"].Value = new[,] { { "a" }, { "b" } };
        Ws.Range["H9:H10"].AutoFill(Ws.Range["H6:H10"]);
        Assert.Equal(["b", "a", "b", "a", "b"], Column("H6:H10"));

        Assert.Throws<ArgumentException>(() => Ws.Range["B5"].AutoFill(Ws.Range["B6:B9"]));
        Assert.Throws<ArgumentException>(() => Ws.Range["B5"].AutoFill(Ws.Range["B5:C9"]));
    }

    [Theory]
    [InlineData(XlAutoFillType.xlFillDefault, "2026-01-31")]
    [InlineData(XlAutoFillType.xlFillWeekdays, "2026-02-02")]
    [InlineData(XlAutoFillType.xlFillMonths, "2026-02-28", "2026-03-30")]
    [InlineData(XlAutoFillType.xlFillYears, "2027-01-30")]
    public void Dates_are_continued(XlAutoFillType type, params string[] expected)
    {
        Fill("A1", "A1:A8", type, Day);

        Assert.Equal(expected, Ws.Range["A2:A8"].Take(expected.Length).Select(cell => ((DateTime)cell.Value!).ToString("yyyy-MM-dd", CultureInfo.InvariantCulture)));
        Wb.SaveValid();
    }

    [Fact]
    public void Dates_find_their_step_and_go_back()
    {
        Fill("A1:A2", "A1:A3", XlAutoFillType.xlFillDefault, new DateTime(2026, 1, 15), new DateTime(2026, 4, 15));
        Assert.Equal(new DateTime(2026, 7, 15), Ws.Range["A3"].Value);

        Fill("B1:B2", "B1:B3", XlAutoFillType.xlFillDefault, new DateTime(2026, 1, 1), new DateTime(2026, 1, 8));
        Assert.Equal(new DateTime(2026, 1, 15), Ws.Range["B3"].Value);

        Ws.Range["C9"].Value = new DateTime(2026, 2, 1);
        Ws.Range["C9"].AutoFill(Ws.Range["C3:C9"], XlAutoFillType.xlFillWeekdays);
        Assert.Equal([23, 26, 27, 28, 29, 30, 1], Ws.Range["C3:C9"].Select(cell => ((DateTime)cell.Value!).Day));
    }

    [Fact]
    public void Month_ends_and_steps_in_weekdays_are_kept()
    {
        Fill("A1:A2", "A1:A4", XlAutoFillType.xlFillDefault, new DateTime(2026, 4, 30), new DateTime(2026, 5, 31));
        Assert.Equal([new DateTime(2026, 6, 30), new DateTime(2026, 7, 31)], Ws.Range["A3:A4"].Select(cell => cell.Value));

        Fill("B1:B2", "B1:B4", XlAutoFillType.xlFillWeekdays, new DateTime(2026, 1, 5), new DateTime(2026, 1, 7));
        Assert.Equal([new DateTime(2026, 1, 9), new DateTime(2026, 1, 13)], Ws.Range["B3:B4"].Select(cell => cell.Value));
    }

    [Fact]
    public void Visible_cells_keep_one_rule()
    {
        Ws.Range["A1:A7"].Value = 1;
        Ws.Range["A1:A7"].FormatConditions.AddColorScale(3);
        Ws.Range["A2:A7"].Validation.Add(XlDVType.xlValidateList, Formula1: "a,b");
        Ws.Rows[3].Hidden = true;
        Ws.Rows[5].Hidden = true;
        var target = Wb.Worksheets.Add();

        Ws.Range["A1:A7"].SpecialCells(XlCellType.xlCellTypeVisible)!.Copy(target.Range["C2"]);

        Assert.Equal("$C$2:$C$6", target.Cells.SpecialCells(XlCellType.xlCellTypeAllFormatConditions)?.Address);
        Assert.Equal("$C$3:$C$6", target.Cells.SpecialCells(XlCellType.xlCellTypeAllValidation)?.Address);
        Assert.Equal(1, target.Range["C2:C6"].FormatConditions.Count);
        Wb.SaveValid();
    }

    [Fact]
    public void Numbers_and_dates_in_cells_are_not_read_from_their_format()
    {
        Ws.Range["A1"].Value = 1234.5678;
        Ws.Range["A2"].Value = Day;
        Ws.Range["A3"].Value = 20261224;
        Ws.Range["A1"].NumberFormat = "#,##0.00";
        Ws.Range["A2"].NumberFormat = "mmm yyyy";

        Ws.Range["A1:A2"].TextToColumns(Comma: true, Space: true);
        Ws.Range["A3"].TextToColumns(FieldInfo: [(1, XlColumnDataType.xlYMDFormat)]);

        Assert.Equal([1234.5678, Day, new DateTime(2026, 12, 24)], Ws.Range["A1:A3"].Select(cell => cell.Value));
        Assert.Null(Ws.Range["B1"].Value);
    }

    [Theory]
    [InlineData("Item 09", "Item 10", "Item 11")]
    [InlineData("1999999999", "2000000000", "2000000001")]
    [InlineData("12345678901234567890", "12345678901234567890", "12345678901234567890")]
    [InlineData("Q3", "Q4", "Q1")]
    [InlineData("2 days", "3 days", "4 days")]
    [InlineData("1st", "1st", "1st")]
    [InlineData("Friday", "Saturday", "Sunday")]
    [InlineData("NOV", "DEC", "JAN")]
    [InlineData("poniedziałek", "wtorek", "środa")]
    [InlineData("Grudzień", "Styczeń", "Luty")]
    public void Names_and_numbered_texts_are_continued(string first, string second, string third)
    {
        using var culture = new CultureScope("pl-PL");
        Fill("A1", "A1:A3", XlAutoFillType.xlFillDefault, first);

        Assert.Equal([first, second, third], Column("A1:A3"));
    }

    [Fact]
    public void Names_keep_their_step_over_the_end_of_the_year()
    {
        Fill("A1:A3", "A1:A5", XlAutoFillType.xlFillDefault, "Sep", "Dec", "Mar");

        Assert.Equal(["Sep", "Dec", "Mar", "Jun", "Sep"], Column("A1:A5"));
    }

    [Fact]
    public void Texts_are_divided_and_converted()
    {
        using var culture = new CultureScope("pl-PL");
        Ws.Range["A1:A3"].Value = new[,] { { "007;1 234,50;\"a;\"\"b\"\"\";24.12.2026" }, { "8;-5%;=1+1;TRUE" }, { "9;;x" } };

        Ws.Range["A:A"].TextToColumns(Semicolon: true, FieldInfo: [(1, XlColumnDataType.xlTextFormat)]);

        Assert.Equal(["007", 1234.5, "a;\"b\"", new DateTime(2026, 12, 24)], Ws.Range["A1:D1"].Select(cell => cell.Value));
        Assert.Equal(["8", -0.05, "=1+1", true], Ws.Range["A2:D2"].Select(cell => cell.Value));
        Assert.False(Ws.UsedRange.HasFormula);
        Assert.Equal(["9", null, "x", null], Ws.Range["A3:D3"].Select(cell => cell.Value));
        Assert.Equal("@", Ws.Range["A1"].NumberFormat);
        Wb.SaveValid();
    }

    [Fact]
    public void Texts_are_converted_as_the_arguments_say()
    {
        using var culture = new CultureScope("pl-PL");
        Ws.Range["A1:A5"].Value = new[,] { { "1,234.5" }, { "1,2" }, { "12-" }, { "NaN" }, { "1.5E3" } };
        Ws.Range["A1:A5"].TextToColumns(Ws.Range["C1"], DecimalSeparator: ".", ThousandsSeparator: ",");
        Assert.Equal([1234.5, "1,2", -12.0, "NaN", 1500.0], Column("C1:C5"));

        CultureInfo.CurrentCulture = CultureInfo.GetCultureInfo("en-US");
        Ws.Range["A1:A2"].Value = new[,] { { "1,234" }, { "1.\u0663" } };
        Ws.Range["A1:A2"].TextToColumns(Ws.Range["C1"], DecimalSeparator: ",");
        Assert.Equal([1.234, "1.\u0663"], Column("C1:C2"));
        Assert.Throws<ArgumentException>(() => Ws.Range["A1"].TextToColumns(DecimalSeparator: ",", ThousandsSeparator: ","));

        Ws.Range["A1:A3"].Value = new[,] { { "12/24/26 a" }, { "20261224 b" }, { "x  y" } };
        Ws.Range["A1"].TextToColumns(Space: true, FieldInfo: [(1, XlColumnDataType.xlMDYFormat), (2, XlColumnDataType.xlSkipColumn)]);
        Assert.Equal(new DateTime(2026, 12, 24), Ws.Range["A1"].Value);
        Assert.Null(Ws.Range["B1"].Value);
        Ws.Range["A2"].TextToColumns(
            DataType: XlTextParsingType.xlFixedWidth, FieldInfo: [(0, XlColumnDataType.xlYMDFormat), (8, XlColumnDataType.xlGeneralFormat)]);
        Assert.Equal([new DateTime(2026, 12, 24), "b"], Ws.Range["A2:B2"].Select(cell => cell.Value));
        Ws.Range["A3"].TextToColumns(Space: true, ConsecutiveDelimiter: true);
        Assert.Equal("y", Ws.Range["B3"].Value);
    }

    [Fact]
    public void Search_goes_back()
    {
        Ws.Range["A1:A3"].Value = "x";
        var first = Ws.Range["A1:A3"].Find("x");

        Assert.Equal("$A$2", first?.Address);
        Assert.Equal("$A$1", Ws.Range["A1:A3"].FindPrevious(first)?.Address);
        Assert.Equal("$A$3", Ws.Range["A1:A3"].FindPrevious(Ws.Range["A1"])?.Address);
        Assert.Equal("$A$3", Ws.Range["A1:A3"].FindNext(first)?.Address);
    }

    private object?[] Column(string address) => Ws.Range[address].Select(cell => cell.Formula).ToArray();

    private void Fill(string source, string destination, XlAutoFillType type, params object[] values)
    {
        for (var index = 0; index < values.Length; index++)
        {
            Ws.Range[source][index + 1].Value = values[index];
        }

        Ws.Range[source].AutoFill(Ws.Range[destination], type);
    }

    private sealed class CultureScope : IDisposable
    {
        private readonly CultureInfo _previous = CultureInfo.CurrentCulture;

        public CultureScope(string name) => CultureInfo.CurrentCulture = CultureInfo.GetCultureInfo(name);

        public void Dispose() => CultureInfo.CurrentCulture = _previous;
    }
}
