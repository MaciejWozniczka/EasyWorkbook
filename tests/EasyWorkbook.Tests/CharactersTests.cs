using System.Drawing;
using DocumentFormat.OpenXml.Packaging;
using S = DocumentFormat.OpenXml.Spreadsheet;

namespace EasyWorkbook.Tests;

public class CharactersTests : SheetTest
{
    [Fact]
    public void Part_of_a_text_has_its_own_font()
    {
        var cell = Ws.Range["A1"];
        cell.Value = "Total: 100 zł";
        cell.Font.Italic = true;
        cell.Characters[8, 3].Font.Bold = true;
        cell.Characters[8].Font.Color = Color.Red;
        cell.Characters[1, 5].Font.Name = "Arial";

        var read = Wb.Reopen().Worksheets[1].Range["A1"];

        Assert.Equal("Total: 100 zł", read.Value);
        Assert.Equal("100", read.Characters[8, 3].Text);
        Assert.True(read.Characters[8, 3].Font.Bold);
        Assert.True(read.Characters[8, 3].Font.Italic);
        Assert.False(read.Characters[11].Font.Bold);
        Assert.Null(read.Characters.Font.Bold);
        Assert.Equal(Color.Red.ToArgb(), read.Characters[9].Font.Color?.ToArgb());
        Assert.Equal("Arial", read.Characters[1, 5].Font.Name);
        Assert.Equal(13, read.Characters.Count);
        Assert.Equal(6, read.Characters[8, 50].Count);
        Assert.Equal("00", read.Characters[8, 3][2].Text);
        Assert.Equal(string.Empty, read.Characters[50].Text);
    }

    [Fact]
    public void Text_is_changed_without_losing_formats()
    {
        var cell = Ws.Range["A1"];
        cell.Value = "one two";
        cell.Characters[5].Font.Bold = true;

        cell.Characters[5].Text = " three ";
        cell.Characters[1, 3].Delete();

        Assert.Equal("  three ", Wb.Reopen().Worksheets[1].Range["A1"].Value);
        Assert.True(cell.Characters[2].Font.Bold);
        cell.Characters.Text = string.Empty;
        Assert.Null(cell.Value);
        cell.Characters.Text = "new";
        Assert.Equal("new", cell.Value);
    }

    [Fact]
    public void Font_of_the_cell_changes_all_characters_and_clearing_formats_forgets_them()
    {
        var cell = Ws.Range["A1"];
        cell.Value = "one two";
        cell.Characters[1, 3].Font.Bold = true;

        cell.Font.Size = 20;
        Assert.Equal(20, cell.Characters.Font.Size);
        Assert.Null(cell.Characters.Font.Bold);

        cell.ClearFormats();
        Assert.False(cell.Characters.Font.Bold);
        Assert.Equal("one two", cell.Value);
    }

    [Fact]
    public void Only_texts_have_characters()
    {
        Ws.Range["A1"].Value = 5;
        Ws.Range["A2"].Formula = "=\"a\"";

        Assert.Throws<InvalidOperationException>(() => Ws.Range["A1"].Characters[1, 1].Font.Bold = true);
        Assert.Throws<InvalidOperationException>(() => Ws.Range["A2"].Characters.Text);
        Assert.Equal(0, Ws.Range["A3"].Characters.Count);
        Assert.Throws<ArgumentOutOfRangeException>(() => Ws.Range["A3"].Characters[0]);
        Assert.Throws<ArgumentException>(() => Ws.Range["A3"].Characters.Text = new string('x', 40_000));
    }

    [Fact]
    public void Formatted_text_stored_in_the_cell_is_saved_correctly()
    {
        using var stream = Wb.SaveValid();
        using (var document = SpreadsheetDocument.Open(stream, isEditable: true))
        {
            var data = document.WorkbookPart!.WorksheetParts.Single().Worksheet!.GetFirstChild<S.SheetData>()!;
            data.Append(new S.Row(new S.Cell(new S.InlineString(
                new S.Run(new S.RunProperties(new S.Bold()), new S.Text("bold")), new S.Run(new S.Text("plain"))))
            {
                CellReference = "A1", DataType = S.CellValues.InlineString,
            }) { RowIndex = 1 });
        }

        stream.Position = 0;
        var cell = App.Workbooks.Open(stream).Reopen().Worksheets[1].Range["A1"];

        Assert.Equal("boldplain", cell.Value);
        Assert.True(cell.Characters[1, 4].Font.Bold);
        Assert.False(cell.Characters[5].Font.Bold);
    }
}
