using DocumentFormat.OpenXml;

namespace EasyWorkbook.Tests;

public class ShapeTests : SheetTest
{
    /// <summary>A PNG picture of 1 x 1 pixel.</summary>
    private static readonly byte[] Pixel = Convert.FromBase64String(
        "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==");

    [Fact]
    public void Picture_has_natural_size_and_keeps_proportions()
    {
        Assert.Equal(0.75, AddPicture(null, null).Width, 6);
        var wide = AddPicture(90, null);
        Assert.Equal(90, wide.Height, 6);
        Assert.Equal(MsoShapeType.msoPicture, wide.Type);
        Assert.Equal("Picture 2", wide.Name);
        Wb.SaveValid();
    }

    [Theory]
    [InlineData(XlPlacement.xlMove)]
    [InlineData(XlPlacement.xlMoveAndSize)]
    [InlineData(XlPlacement.xlFreeFloating)]
    public void Position_survives_saving(XlPlacement placement)
    {
        var picture = AddPicture(100, 50);
        picture.Placement = placement;
        picture.Left = Ws.Range["C4"].Left + 10;
        picture.Top = Ws.Range["C4"].Top;
        picture.Name = "Logo";

        var read = Wb.Reopen().Worksheets[1].Shapes["logo"];

        Assert.Equal(placement, read.Placement);
        Assert.Equal(106, read.Left, 3);
        Assert.Equal(45, read.Top, 3);
        Assert.Equal(100, read.Width, 3);
        Assert.Equal(50, read.Height, 3);
        Assert.Equal("$C$4", read.TopLeftCell.Address);
    }

    [Fact]
    public void Picture_keeps_its_size_when_columns_are_resized()
    {
        var picture = AddPicture(100, 50);
        Ws.Columns["A:C"].ColumnWidth = 40;

        Assert.Equal(100, picture.Width, 3);
    }

    [Fact]
    public void Deleted_picture_leaves_no_file()
    {
        AddPicture(10, 10).Delete();

        Assert.Empty(Ws.Shapes);
        Assert.Empty(Ws.Part.DrawingsPart!.ImageParts);
        Wb.SaveValid();
    }

    [Fact]
    public void Unknown_picture_format_is_rejected()
    {
        Assert.Throws<InvalidDataException>(() => Ws.Shapes.AddPicture(new MemoryStream([1, 2, 3]), 0, 0));
        Assert.Throws<InvalidDataException>(() => Ws.Shapes.AddPicture(new MemoryStream(Pixel[..12]), 0, 0));
    }

    [Fact]
    public void Drawing_wrapped_for_older_versions_is_found()
    {
        AddPicture(10, 10).Name = "Object";
        var drawing = Ws.Part.DrawingsPart!.WorksheetDrawing!;
        var anchor = drawing.FirstChild!;
        anchor.Remove();
        drawing.Append(new AlternateContent(new AlternateContentChoice(anchor) { Requires = "a14" }, new AlternateContentFallback()));

        var shape = Ws.Shapes["Object"];
        Ws.Rows[1].Insert();
        Assert.Equal(15, shape.Top, 3);
        shape.Delete();

        Assert.False(drawing.HasChildren);
    }

    private Shape AddPicture(double? width, double? height) =>
        Ws.Shapes.AddPicture(new MemoryStream(Pixel), 0, 0, width, height);
}
