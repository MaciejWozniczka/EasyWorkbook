namespace EasyWorkbook.Tests;

public class WorkbookTests : SheetTest
{
    [Fact]
    public void Saves_and_opens_files()
    {
        var folder = Directory.CreateTempSubdirectory();
        try
        {
            var path = Path.Combine(folder.FullName, "raport.xlsx");
            Ws.Range["A1"].Value = "x";
            Assert.False(Wb.Saved);
            Assert.Throws<InvalidOperationException>(Wb.Save);
            Wb.SaveAs(path);
            Assert.True(Wb.Saved);
            Assert.Equal("raport.xlsx", Wb.Name);
            Assert.Equal(folder.FullName, Wb.Path);

            Ws.Range["A2"].Value = "y";
            Wb.Save();
            Wb.SaveCopyAs(Path.Combine(folder.FullName, "kopia.xlsx"));
            Assert.Equal(2, folder.GetFiles().Length);

            var opened = App.Workbooks.Open(path, ReadOnly: true);
            Assert.Equal("y", opened.Worksheets[1].Range["A2"].Value);
            Assert.Throws<InvalidOperationException>(opened.Save);
            opened.Close();

            Wb.SaveAs(Path.Combine(folder.FullName, "bez rozszerzenia"));
            Assert.EndsWith("bez rozszerzenia.xlsx", Wb.FullName);
            Wb.SaveAs(Path.Combine(folder.FullName, "makra.xlsm"));
            Assert.Equal(XlFileFormat.xlOpenXMLWorkbookMacroEnabled, App.Workbooks.Open(Wb.FullName).FileFormat);
            Assert.Throws<ArgumentException>(() => Wb.SaveAs(Path.Combine(folder.FullName, "stary.xls")));
            Assert.Throws<ArgumentException>(() => Wb.SaveAs(path, XlFileFormat.xlOpenXMLWorkbookMacroEnabled));
        }
        finally
        {
            folder.Delete(recursive: true);
        }
    }

    [Fact]
    public void Rejects_files_that_are_not_workbooks()
    {
        Assert.Throws<InvalidDataException>(() => App.Workbooks.Open(new MemoryStream([0xD0, 0xCF, 0x11, 0xE0])));
        Assert.Single(App.Workbooks);
    }

    [Fact]
    public void Sheets_are_added_moved_and_deleted()
    {
        var second = Wb.Worksheets.Add(After: Ws);
        second.Name = "Dane 2026";
        var first = Wb.Worksheets.Add(Before: Ws);
        Assert.Equal(["Sheet3", "Sheet1", "Dane 2026"], Wb.Worksheets.Select(sheet => sheet.Name));
        Assert.Same(first, Wb.ActiveSheet);
        second.Names.Add("Lokalna", second.Range["A1"]);

        second.Move(Before: first);
        Assert.Equal(1, second.Index);
        Assert.Equal("'Dane 2026'!Lokalna", Wb.Names[1].NameLocal);
        Assert.Same(first, Wb.ActiveSheet);
        Assert.Equal("A1", second.Range["Lokalna"].GetAddress(false, false));

        Ws.Range["A1"].Formula = "='Dane 2026'!A1";
        second.Delete();
        Assert.Equal("=#REF!", Ws.Range["A1"].Formula);
        Assert.Empty(Wb.Names);
        Assert.Equal(2, Wb.Reopen().Worksheets.Count);
        first.Delete();
        Assert.Throws<InvalidOperationException>(Ws.Delete);
    }

    [Fact]
    public void Renaming_updates_formulas()
    {
        var other = Wb.Worksheets.Add(After: Ws);
        other.Range["A1"].Formula = "=SUM(Sheet1!A1:A5)&\"Sheet1!A1\"";
        Ws.Name = "It's new";
        Assert.Equal("=SUM('It''s new'!A1:A5)&\"Sheet1!A1\"", other.Range["A1"].Formula);
        Assert.Throws<ArgumentException>(() => other.Name = "IT'S NEW");
        Assert.Throws<ArgumentException>(() => other.Name = "a/b");
        Assert.Throws<ArgumentException>(() => other.Name = new string('x', 32));
        Wb.SaveValid();
    }

    [Fact]
    public void Visibility()
    {
        var other = Wb.Worksheets.Add(After: Ws);
        other.Visible = XlSheetVisibility.xlSheetVeryHidden;
        Assert.Same(Ws, Wb.ActiveSheet);
        Assert.Throws<InvalidOperationException>(() => Ws.Visible = XlSheetVisibility.xlSheetHidden);
        Assert.Throws<InvalidOperationException>(other.Activate);
        Assert.Equal(XlSheetVisibility.xlSheetVeryHidden, Wb.Reopen().Worksheets[2].Visible);
    }

    [Fact]
    public void Copies_sheets_within_and_between_workbooks()
    {
        Ws.Range["A1"].Value = new DateTime(2026, 1, 1);
        Ws.Range["A2"].Value = "x";
        Ws.Names.Add("Lokalna", Ws.Range["A1"]);
        Ws.Copy(After: Ws);
        Assert.Equal("Sheet1 (2)", Wb.ActiveSheet.Name);
        Assert.Equal("='Sheet1 (2)'!$A$1", Wb.ActiveSheet.Names["Lokalna"].RefersTo);
        Wb.ActiveSheet.Range["A2"].Value = "y";
        Assert.Equal("x", Ws.Range["A2"].Value);

        Ws.Copy();
        var created = App.ActiveWorkbook!;
        Assert.NotSame(Wb, created);
        Assert.Equal(new DateTime(2026, 1, 1), created.Reopen().Worksheets["Sheet1"].Range["A1"].Value);
        Wb.SaveValid();
    }

    [Fact]
    public void Names_resolve_to_ranges()
    {
        Wb.Names.Add("Stawka", "=Sheet1!$B$2");
        Ws.Range["Stawka"].Value = 0.23;
        Assert.Equal(0.23, Ws.Range["B2"].Value);
        Wb.Names.Add("Stała", "=5");
        Assert.Throws<InvalidOperationException>(() => Wb.Names["Stała"].RefersToRange);
        Assert.Throws<ArgumentException>(() => Wb.Names.Add("A1", "=5"));
        Assert.Throws<KeyNotFoundException>(() => Wb.Names["brak"]);
        Assert.Equal(2, Wb.Reopen().Names.Count);
    }

    [Fact]
    public void Two_applications_work_in_parallel() => Parallel.For(0, 8, _ =>
    {
        using var app = new Application();
        var workbook = app.Workbooks.Add();
        workbook.Worksheets[1].Range["A1:C100"].Value = "x";
        Assert.Equal("x", workbook.Reopen().Worksheets[1].Range["C100"].Value);
    });
}
