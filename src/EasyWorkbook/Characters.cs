using EasyWorkbook.Addressing;
using EasyWorkbook.Formatting;
using EasyWorkbook.Storage;
using S = DocumentFormat.OpenXml.Spreadsheet;

namespace EasyWorkbook;

/// <summary>
/// Characters of a text in a cell, which can have a format of their own: <c>Characters[1, 5].Font.Bold = true</c>.
/// The cell must hold a text, not a number or a formula.
/// </summary>
public sealed class Characters
{
    private readonly Range _cell;
    private readonly int _start;
    private readonly int? _length;

    internal Characters(Range cell, int start = 0, int? length = null) => (_cell, _start, _length) = (cell, start, length);

    /// <summary>Number of characters.</summary>
    public int Count => Math.Max(0, Math.Min(_length ?? int.MaxValue, FullText.Length - _start));

    /// <summary>The characters. New text gets the format of the first character it replaces.</summary>
    public string Text
    {
        get => FullText.Substring(Math.Min(_start, FullText.Length), Count);
        set
        {
            ArgumentNullException.ThrowIfNull(value);
            var (before, selected, after) = Split();
            var font = selected.Concat(before.AsEnumerable().Reverse()).Select(run => run.Font).FirstOrDefault();
            Write([.. before, new TextRun(value, font), .. after]);
        }
    }

    /// <summary>Font of the characters. Its properties are null when characters differ.</summary>
    public Font Font => new(new FormatPart<S.Font>(
        Styles.Theme,
        () => Split().Selected.Select(run => run.Font ?? CellFont).DefaultIfEmpty(CellFont).ToHashSet(),
        change =>
        {
            var (before, selected, after) = Split();
            Write([.. before, .. selected.Select(run => run.WithFont(CellFont, change)), .. after]);
        }));

    private StyleRegistry Styles => _cell.Worksheet.Workbook.StyleRegistry;

    private Cell? Cell => _cell.Worksheet.Data.Find(_cell.Row, _cell.Column);

    private S.Font CellFont => Styles.FontOf(_cell.Worksheet.StyleAt(_cell.Row, _cell.Column));

    private string FullText => Cell switch
    {
        null or { IsEmpty: true } => string.Empty,
        { Formula: null, IsSpillResult: false, PlainValue: string text } => text,
        _ => throw new InvalidOperationException($"{A1.CellName(_cell.Row, _cell.Column)} does not hold a text. Only texts can have formatted characters."),
    };

    /// <summary>Returns part of these characters. Parts outside of the text are left out.</summary>
    /// <param name="Start">Position of the first character, counting from 1.</param>
    /// <param name="Length">Number of characters. When omitted, all that follow.</param>
    public Characters this[int Start, int? Length = null]
    {
        get
        {
            ArgumentOutOfRangeException.ThrowIfLessThan(Start, 1);
            ArgumentOutOfRangeException.ThrowIfNegative(Length ?? 0, nameof(Length));
            var rest = _length - (Start - 1);
            return new Characters(_cell, _start + Start - 1, rest is null || Length < rest ? Length ?? rest : Math.Max(0, rest.Value));
        }
    }

    /// <summary>Removes the characters.</summary>
    public void Delete() => Text = string.Empty;

    /// <summary>Divides the text into the parts before, inside and after these characters.</summary>
    private (List<TextRun> Before, List<TextRun> Selected, List<TextRun> After) Split()
    {
        var length = FullText.Length;
        var runs = Cell?.Value switch
        {
            RichText rich => rich.ToRuns(),
            string text => [new TextRun(text, null)],
            _ => [],
        };
        var (start, end) = (Math.Min(_start, length), Math.Min(_start, length) + Count);
        return (TextRun.Slice(runs, 0, start), TextRun.Slice(runs, start, end), TextRun.Slice(runs, end, length));
    }

    private void Write(List<TextRun> runs) => _cell.WriteText(RichText.FromRuns(runs));
}
