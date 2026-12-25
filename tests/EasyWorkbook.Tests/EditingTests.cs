namespace EasyWorkbook.Tests;

public class EditingTests : SheetTest
{
    [Fact]
    public void Copy_adjusts_formulas_and_tiles()
    {
        Ws.Range["A1:A2"].Value = new object[,] { { 1 }, { 2 } };
        Ws.Range["B1"].Formula = "=A1*2";
        Ws.Range["B1"].Copy(Ws.Range["B2:B4"]);
        Assert.Equal("=A4*2", Ws.Range["B4"].Formula);

        Ws.Range["A1:A2"].Copy(Ws.Range["D1:D4"]);
        Assert.Equal(2.0, Ws.Range["D4"].Value);

        Ws.Range["A1:A2"].Copy(Ws.Range["A2"]);
        Assert.Equal(1.0, Ws.Range["A2"].Value);
        Assert.Equal(2.0, Ws.Range["A3"].Value);
    }

    [Fact]
    public void Paste_special_values_and_transpose()
    {
        Ws.Range["A1:C1"].Value = new[] { 1, 2, 3 };
        Ws.Range["A1:C1"].Copy();
        Ws.Range["E1"].PasteSpecial(XlPasteType.xlPasteValues, Transpose: true);
        Assert.Equal(3.0, Ws.Range["E3"].Value);

        Ws.Range["A5"].Formula = "=1+1";
        Ws.Range["A5"].Copy();
        Assert.Throws<InvalidOperationException>(() => Ws.Range["B5"].PasteSpecial(XlPasteType.xlPasteValues));
    }

    [Fact]
    public void Copy_to_another_workbook_brings_the_format()
    {
        Ws.Range["A1"].Value = new DateTime(2026, 1, 1);
        var other = App.Workbooks.Add();
        Ws.Range["A1"].Copy(other.Worksheets[1].Range["B2"]);
        Assert.Equal(new DateTime(2026, 1, 1), other.Reopen().Worksheets[1].Range["B2"].Value);
    }

    [Fact]
    public void Inserting_rows_moves_data_formulas_and_names()
    {
        var other = Wb.Worksheets.Add(After: Ws);
        Ws.Range["A1:A5"].Value = 1;
        Ws.Range["B6"].Formula = "=SUM(A1:A5)";
        other.Range["A1"].Formula = "=Sheet1!A5+A5";
        Wb.Names.Add("Dane", Ws.Range["A1:A5"]);

        Ws.Rows["3:4"].Insert();

        Assert.Null(Ws.Range["A3"].Value);
        Assert.Equal(1.0, Ws.Range["A7"].Value);
        Assert.Equal("=SUM(A1:A7)", Ws.Range["B8"].Formula);
        Assert.Equal("=Sheet1!A7+A5", other.Range["A1"].Formula);
        Assert.Equal("=Sheet1!$A$1:$A$7", Wb.Names["Dane"].RefersTo);
        Assert.Equal("$A$1:$A$7", Wb.Names["Dane"].RefersToRange.Address);
        Wb.SaveValid();
    }

    [Fact]
    public void Deleting_breaks_references_to_deleted_cells()
    {
        Ws.Range["A1:A5"].Value = 1;
        Ws.Range["C1"].Formula = "=A3";
        Ws.Range["C2"].Formula = "=SUM(A1:A5)";
        Ws.Rows[3].Delete();
        Assert.Equal("=#REF!", Ws.Range["C1"].Formula);
        Assert.Equal("=SUM(A1:A4)", Ws.Range["C2"].Formula);
    }

    [Fact]
    public void Inserting_a_block_moves_only_its_columns()
    {
        Ws.Range["A1:B3"].Value = new object[,] { { 1, 10 }, { 2, 20 }, { 3, 30 } };
        Ws.Range["D1"].Formula = "=A2+B2";
        Ws.Range["A2"].Insert(XlInsertShiftDirection.xlShiftDown);
        Assert.Equal(2.0, Ws.Range["A3"].Value);
        Assert.Equal(20.0, Ws.Range["B2"].Value);
        Assert.Equal("=A3+B2", Ws.Range["D1"].Formula);

        Ws.Range["B1"].Delete(XlDeleteShiftDirection.xlShiftToLeft);
        Assert.Equal("=A3+B2", Ws.Range["C1"].Formula);
    }

    [Fact]
    public void Inserting_columns_and_the_edge_of_the_sheet()
    {
        Ws.Range["B1"].Value = 1;
        Ws.Columns["B"].Insert();
        Assert.Equal(1.0, Ws.Range["C1"].Value);
        Ws.Range["XFD1"].Value = 1;
        Assert.Throws<InvalidOperationException>(() => Ws.Columns[1].Insert());
    }

    [Fact]
    public void Deleting_several_areas()
    {
        Ws.Range["A1:A6"].Value = new object[,] { { 1 }, { 2 }, { 3 }, { 4 }, { 5 }, { 6 } };
        Ws.Range["A2,A4"].EntireRow.Delete();
        Assert.Equal([1.0, 3.0, 5.0, 6.0], Ws.Range["A1:A4"].Select(cell => cell.Value));
    }

    [Fact]
    public void Cut_moves_references()
    {
        var other = Wb.Worksheets.Add(After: Ws);
        Ws.Range["A1"].Value = 5;
        Ws.Range["A2"].Formula = "=A1+C1";
        Ws.Range["B1"].Formula = "=A1+A2";
        Ws.Range["A1:A2"].Cut(other.Range["D4"]);
        Assert.Equal("=Sheet2!D4+Sheet2!D5", Ws.Range["B1"].Formula);
        Assert.Equal("=D4+Sheet1!C1", other.Range["D5"].Formula);
        Assert.Null(Ws.Range["A1"].Value);

        other.Range["D4"].Cut(other.Range["A1"]);
        Assert.Equal("=A1+Sheet1!C1", other.Range["D5"].Formula);
    }

    [Fact]
    public void Sort_by_two_keys_moves_whole_rows()
    {
        Ws.Range["A1:C5"].Value = new object?[,]
        {
            { "Miasto", "Kwota", "Razem" },
            { "Łódź", 2, null },
            { "Gdańsk", 5, null },
            { null, 9, null },
            { "Łódź", 1, null },
        };
        Ws.Range["C2:C5"].Formula = "=B2*2";

        Ws.Range["A1:C5"].Sort(Key1: Ws.Range["A1"], Key2: Ws.Range["B1"], Header: XlYesNoGuess.xlYes);

        Assert.Equal(["Miasto", "Gdańsk", "Łódź", "Łódź", null], Ws.Range["A1:A5"].Select(cell => cell.Value));
        Assert.Equal([5.0, 1.0, 2.0, 9.0], Ws.Range["B2:B5"].Select(cell => cell.Value));
        Assert.Equal("=B3*2", Ws.Range["C3"].Formula);

        Ws.Range["A1:C5"].Sort(Ws.Range["B1"], XlSortOrder.xlDescending, Header: XlYesNoGuess.xlGuess);
        Assert.Equal([9.0, 5.0, 2.0, 1.0], Ws.Range["B2:B5"].Select(cell => cell.Value));
    }

    [Fact]
    public void Find_and_replace()
    {
        Ws.Range["A1:B2"].Value = new object[,] { { "Ala", "kot" }, { "kotek", 12 } };
        Assert.Equal("$B$1", Ws.UsedRange.Find("KOT")!.Address);
        Assert.Equal("$A$2", Ws.UsedRange.FindNext(Ws.Range["B1"])!.Address);
        Assert.Equal("$B$1", Ws.UsedRange.FindNext(Ws.Range["A2"])!.Address);
        Assert.Equal("$B$1", Ws.UsedRange.Find("kot", LookAt: XlLookAt.xlWhole)!.Address);
        Assert.Equal("$A$2", Ws.UsedRange.Find("k*k", MatchCase: true)!.Address);
        Assert.Equal("$A$2", Ws.UsedRange.Find("kot", SearchDirection: XlSearchDirection.xlPrevious)!.Address);
        Assert.Null(Ws.UsedRange.Find("~*"));
        Assert.True(Ws.UsedRange.Replace("kot", "pies"));
        Assert.Equal("piesek", Ws.Range["A2"].Value);
        Assert.True(Ws.UsedRange.Replace(1, 3));
        Assert.Equal(32.0, Ws.Range["B2"].Value);
    }

    [Fact]
    public void Fill_down()
    {
        Ws.Range["B1"].Formula = "=A1";
        Ws.Range["B1:B3"].FillDown();
        Assert.Equal("=A3", Ws.Range["B3"].Formula);
    }
}
