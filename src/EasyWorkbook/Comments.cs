using DocumentFormat.OpenXml.Packaging;
using EasyWorkbook.Addressing;
using EasyWorkbook.Storage;
using S = DocumentFormat.OpenXml.Spreadsheet;

namespace EasyWorkbook;

/// <summary>Comments of a worksheet, called notes in newer versions of Excel.</summary>
public sealed class Comments : VbaCollection<Comment>
{
    private readonly Worksheet _sheet;

    internal Comments(Worksheet sheet) => _sheet = sheet;

    private protected override IReadOnlyList<Comment> Items =>
        (_sheet.Part.WorksheetCommentsPart?.Comments?.CommentList?.Elements<S.Comment>() ?? [])
        .Select(element => new Comment(_sheet, element))
        .ToList();

    internal Comment? Find(int row, int column) =>
        this.FirstOrDefault(comment => comment.Position == (row, column));

    internal Comment Add(int row, int column, string text)
    {
        var part = _sheet.Part.WorksheetCommentsPart ?? _sheet.Part.AddNewPart<WorksheetCommentsPart>();
        var comments = part.Comments ??= new S.Comments();
        comments.Authors ??= new S.Authors(new S.Author());
        var list = comments.CommentList ??= new S.CommentList();
        var element = new S.Comment { Reference = A1.CellName(row, column), AuthorId = 0, CommentText = new S.CommentText() };
        list.Append(element);
        VmlNotes.Add(_sheet, row, column);
        var comment = new Comment(_sheet, element);
        comment.Text = text;
        return comment;
    }
}

/// <summary>A comment on a cell.</summary>
public sealed class Comment
{
    private readonly Worksheet _sheet;
    private readonly S.Comment _element;

    internal Comment(Worksheet sheet, S.Comment element)
    {
        _sheet = sheet;
        _element = element;
    }

    /// <summary>The cell with the comment.</summary>
    public Range Parent => _sheet.Cells[Position.Row, Position.Column];

    /// <summary>Text of the comment. Assigning it removes formatting inside the comment.</summary>
    public string Text
    {
        get => SharedStrings.Unescape(string.Concat(_element.CommentText?.Descendants<S.Text>().Select(item => item.Text) ?? []));
        set
        {
            ArgumentNullException.ThrowIfNull(value);
            _element.CommentText = new S.CommentText(new S.Run(
                new S.RunProperties(new S.FontSize { Val = 9 }, new S.Color { Indexed = 81 }, new S.RunFont { Val = "Tahoma" }),
                new S.Text(SharedStrings.Escape(value)) { Space = DocumentFormat.OpenXml.SpaceProcessingModeValues.Preserve }));
            _sheet.Workbook.Saved = false;
        }
    }

    /// <summary>Author, or an empty string.</summary>
    public string Author =>
        ((S.Comments?)_element.Parent?.Parent)?.Authors?.Elements<S.Author>().ElementAtOrDefault((int)(_element.AuthorId?.Value ?? 0))?.Text
        ?? string.Empty;

    internal (int Row, int Column) Position
    {
        get
        {
            var area = A1.Parse(_element.Reference!.Value!);
            return (area.Top, area.Left);
        }
    }

    /// <summary>Removes the comment.</summary>
    public void Delete()
    {
        var (row, column) = Position;
        VmlNotes.Remove(_sheet, row, column);
        _element.Remove();
        _sheet.Workbook.Saved = false;
    }
}
