using System.IO.Compression;
using System.Text;
using System.Text.RegularExpressions;
using DocumentFormat.OpenXml.Packaging;

namespace EasyWorkbook.Tests;

/// <summary>Members met in recorded macros: the selection, switches of the Excel window, page breaks, file properties.</summary>
public class MacroStyleTests : SheetTest
{
    [Fact]
    public void Active_cell_and_selection_are_known()
    {
        Assert.Equal("$A$1", App.ActiveCell.Address);
        Ws.Range["B2:C5,E1"].Select();

        Assert.Equal("$B$2", App.ActiveCell.Address);
        Assert.Equal("$B$2:$C$5,$E$1", App.Selection.Address);

        Ws.Range["C3"].Activate();
        Assert.Equal("$B$2:$C$5,$E$1", App.Selection.Address);
        var read = Wb.Reopen();
        Assert.Equal("$C$3", read.Application.ActiveWindow.ActiveCell.Address);

        App.Range["H8"].Activate();
        Assert.Equal("$H$8", App.Selection.Address);
        App.Cells[1, 2].Value = 5;
        Assert.Equal(5.0, read.Worksheets[1].Range["B1"].Value);
        Assert.Equal("$2:$2", App.Rows[2].Address);
        Assert.Equal("$B:$B", App.Columns["B"].Address);
    }

    [Fact]
    public void Selection_works_with_frozen_panes()
    {
        App.ActiveWindow.SplitRow = 1;
        App.ActiveWindow.SplitColumn = 1;
        Ws.Range["D4"].Select();

        Wb.Reopen();
        Assert.Equal("$D$4", App.ActiveCell.Address);
    }

    [Fact]
    public void Selection_stays_when_panes_are_frozen_and_rows_inserted()
    {
        Ws.Frame.RemoveAllChildren<DocumentFormat.OpenXml.Spreadsheet.SheetViews>();
        Ws.Rows[2].Select();
        App.Selection.Insert();
        Assert.Equal(("$2:$2", "$A$2"), (App.Selection.Address, App.ActiveCell.Address));

        Ws.Range["B3"].Select();
        App.ActiveWindow.FreezePanes = true;
        Assert.Equal("$B$3", App.Selection.Address);
        Assert.Equal((2, 1), (App.ActiveWindow.SplitRow, App.ActiveWindow.SplitColumn));
        App.ActiveWindow.FreezePanes = false;
        Assert.Equal("$B$3", App.Selection.Address);
    }

    [Fact]
    public void File_with_unreadable_properties_can_be_saved()
    {
        using var stream = Wb.SaveValid();
        using (var document = SpreadsheetDocument.Open(stream, isEditable: true))
        {
            using var content = new MemoryStream(Encoding.UTF8.GetBytes(
                "<cp:coreProperties xmlns:cp=\"http://schemas.openxmlformats.org/package/2006/metadata/core-properties\" "
                + "xmlns:dcterms=\"http://purl.org/dc/terms/\"><dcterms:created>2026</dcterms:created></cp:coreProperties>"));
            document.AddCoreFilePropertiesPart().FeedData(content);
        }

        stream.Position = 0;
        var workbook = App.Workbooks.Open(stream);
        workbook.Worksheets[1].Range["A1"].Value = 5;
        using var saved = new MemoryStream();
        workbook.SaveAs(saved);
        saved.Position = 0;
        Assert.Equal(5.0, App.Workbooks.Open(saved).Worksheets[1].Range["A1"].Value);
    }

    [Fact]
    public void Switches_of_the_window_are_accepted()
    {
        App.ScreenUpdating = false;
        App.DisplayAlerts = false;
        App.EnableEvents = false;
        App.Calculation = XlCalculation.xlCalculationManual;
        App.StatusBar = "Working";
        Ws.Range["A1"].Copy();
        Assert.True(App.CutCopyMode);
        App.CutCopyMode = false;

        Assert.Throws<InvalidOperationException>(() => Ws.Range["B1"].PasteSpecial());
    }

    [Fact]
    public void Page_breaks_are_saved_and_move_with_rows_and_columns()
    {
        Ws.HPageBreaks.Add(Before: Ws.Range["A30"]);
        Ws.HPageBreaks.Add(Ws.Range["C10"]);
        Ws.HPageBreaks.Add(Ws.Range["A10"]);
        Ws.VPageBreaks.Add(Ws.Range["F1"]);
        Ws.Rows[1].Insert();
        Ws.Columns[1].Delete();

        var sheet = Wb.Reopen().Worksheets[1];
        Assert.Equal(["$A$11", "$A$31"], sheet.HPageBreaks.Select(item => item.Location.Address));
        Assert.Equal("$E$1", sheet.VPageBreaks[1].Location.Address);

        sheet.HPageBreaks[1].Delete();
        sheet.Rows["1:30"].Delete();
        Assert.Equal(0, sheet.HPageBreaks.Count);
        sheet.ResetAllPageBreaks();
        Assert.Equal(0, sheet.VPageBreaks.Count);
        sheet.Parent.SaveValid();
        Assert.Throws<ArgumentException>(() => Ws.HPageBreaks.Add(Ws.Range["A1"]));
    }

    [Fact]
    public void First_and_even_pages_have_their_own_headers()
    {
        Ws.PageSetup.CenterHeader = "All";
        Ws.PageSetup.DifferentFirstPageHeaderFooter = true;
        Ws.PageSetup.OddAndEvenPagesHeaderFooter = true;
        Ws.PageSetup.FirstPage.LeftHeader.Text = "First";
        Ws.PageSetup.FirstPage.RightHeader.Text = "&D";
        Ws.PageSetup.FirstPage.CenterFooter.Text = "Cover";
        Ws.PageSetup.EvenPage.RightFooter.Text = "&P";

        var setup = Wb.Reopen().Worksheets[1].PageSetup;

        Assert.True(setup.DifferentFirstPageHeaderFooter);
        Assert.True(setup.OddAndEvenPagesHeaderFooter);
        Assert.Equal(("First", "&D", "Cover"), (setup.FirstPage.LeftHeader.Text, setup.FirstPage.RightHeader.Text, setup.FirstPage.CenterFooter.Text));
        Assert.Equal(("&P", "All", ""), (setup.EvenPage.RightFooter.Text, setup.CenterHeader, setup.EvenPage.CenterHeader.Text));
    }

    [Fact]
    public void Properties_of_the_file_are_saved()
    {
        var created = new DateTime(2026, 12, 24, 10, 30, 0, DateTimeKind.Local);
        Wb.Author = "Łucja";
        Wb.Title = "Report";
        Wb.BuiltinDocumentProperties["Company"].Value = "Firma";
        Wb.BuiltinDocumentProperties["creation date"].Value = created;

        var read = Wb.Reopen();

        Assert.Equal(("Łucja", "Report"), (read.Author, read.Title));
        Assert.Equal("Firma", read.BuiltinDocumentProperties["Company"].Value);
        Assert.Equal(created, read.BuiltinDocumentProperties["Creation Date"].Value);
        Assert.Equal(string.Empty, read.BuiltinDocumentProperties["Subject"].Value);
        read.Title = string.Empty;
        Assert.Equal(string.Empty, read.Reopen().Title);
        Assert.Throws<ArgumentException>(() => read.BuiltinDocumentProperties["Title"].Value = 5);
    }

    [Fact]
    public void Properties_written_by_LibreOffice_are_read_and_not_stored_twice()
    {
        const string Core = "http://schemas.openxmlformats.org/package/2006/metadata/core-properties";
        using var stream = Wb.SaveValid();
        using (var document = SpreadsheetDocument.Open(stream, isEditable: true))
        {
            var part = document.AddExtendedPart(
                "http://schemas.openxmlformats.org/officedocument/2006/relationships/metadata/core-properties",
                "application/vnd.openxmlformats-package.core-properties+xml", "xml");
            using var content = new MemoryStream(Encoding.UTF8.GetBytes(
                $"<cp:coreProperties xmlns:cp=\"{Core}\" xmlns:dc=\"http://purl.org/dc/elements/1.1/\"><dc:title>Old</dc:title></cp:coreProperties>"));
            part.FeedData(content);
        }

        stream.Position = 0;
        var workbook = App.Workbooks.Open(stream);
        Assert.Equal("Old", workbook.Title);
        workbook.Author = "Me";

        using var saved = workbook.SaveValid();
        using var archive = new ZipArchive(saved, ZipArchiveMode.Read, leaveOpen: true);
        using var types = new StreamReader(archive.GetEntry("[Content_Types].xml")!.Open());
        Assert.Single(Regex.Matches(types.ReadToEnd(), "core-properties"));
        saved.Position = 0;
        Assert.Equal(("Old", "Me"), (App.Workbooks.Open(saved).Title, App.ActiveWorkbook!.Author));
    }

    [Theory]
    [InlineData(MsoTextOrientation.msoTextOrientationHorizontal)]
    [InlineData(MsoTextOrientation.msoTextOrientationUpward)]
    public void Text_box_has_text_aligned_to_the_left(MsoTextOrientation orientation)
    {
        var box = Ws.Shapes.AddTextbox(orientation, 10, 20, 120, 60);
        box.TextFrame2.TextRange.Text = "First\nSecond";
        box.TextFrame2.TextRange.Font.Bold = true;

        var read = Wb.Reopen().Worksheets[1].Shapes[1];

        Assert.Equal(MsoShapeType.msoTextBox, read.Type);
        Assert.Equal("First\nSecond", read.TextFrame2.TextRange.Text);
        Assert.DoesNotContain("algn=\"ctr\"", read.Content.OuterXml, StringComparison.Ordinal);
    }
}
