using System.Globalization;
using System.Text;

namespace EasyWorkbook.Storage;

/// <summary>Divides a line of text into values of columns.</summary>
internal sealed class TextSplitter(
    XlTextParsingType type,
    string delimiters,
    bool joinsDelimiters,
    XlTextQualifier qualifier,
    IReadOnlyList<(int Column, XlColumnDataType Type)> columns,
    TextParser parser)
{
    private readonly char? _quote = qualifier switch
    {
        XlTextQualifier.xlTextQualifierDoubleQuote => '"',
        XlTextQualifier.xlTextQualifierSingleQuote => '\'',
        _ => null,
    };

    /// <summary>Returns values, and tells which of them must stay text.</summary>
    public List<(object? Value, bool IsText)> Split(string line)
    {
        var fields = type == XlTextParsingType.xlFixedWidth
            ? SplitAtPositions(line)
            : SplitAtDelimiters(line).Select((text, index) => (Text: text, Type: TypeOf(index + 1)));
        return fields.Where(field => field.Type != XlColumnDataType.xlSkipColumn)
            .Select(field => (parser.Parse(field.Text, field.Type), field.Type == XlColumnDataType.xlTextFormat))
            .ToList();
    }

    /// <summary>
    /// Numbers have no delimiters, so they are only converted. Those without a chosen type stay as they are, whatever
    /// their number format shows.
    /// </summary>
    public List<(object? Value, bool IsText)> Split(double number)
    {
        var text = number.ToString(CultureInfo.CurrentCulture);
        return type == XlTextParsingType.xlFixedWidth ? Split(text)
            : TypeOf(1) switch
            {
                XlColumnDataType.xlGeneralFormat => [(number, false)],
                XlColumnDataType.xlSkipColumn => [],
                var chosen => [(parser.Parse(text, chosen), chosen == XlColumnDataType.xlTextFormat)],
            };
    }

    private XlColumnDataType TypeOf(int column) => columns.Where(item => item.Column == column).Select(item => item.Type)
        .DefaultIfEmpty(XlColumnDataType.xlGeneralFormat).First();

    private IEnumerable<(string Text, XlColumnDataType Type)> SplitAtPositions(string line)
    {
        var starts = columns.OrderBy(item => item.Column).ToList();
        if (starts.Count == 0 || starts[0].Column > 0)
        {
            starts.Insert(0, (0, XlColumnDataType.xlGeneralFormat));
        }

        for (var index = 0; index < starts.Count; index++)
        {
            var start = Math.Clamp(starts[index].Column, 0, line.Length);
            var end = index + 1 < starts.Count ? Math.Clamp(starts[index + 1].Column, start, line.Length) : line.Length;
            yield return (line[start..end].Trim(), starts[index].Type);
        }
    }

    private List<string> SplitAtDelimiters(string line)
    {
        var fields = new List<string>();
        var field = new StringBuilder();
        var isQuoted = false;
        for (var index = 0; index < line.Length; index++)
        {
            var character = line[index];
            if (isQuoted)
            {
                if (character != _quote)
                {
                    field.Append(character);
                }
                else if (index + 1 < line.Length && line[index + 1] == _quote)
                {
                    field.Append(character);
                    index++;
                }
                else
                {
                    isQuoted = false;
                }
            }
            else if (character == _quote && field.Length == 0)
            {
                isQuoted = true;
            }
            else if (!delimiters.Contains(character))
            {
                field.Append(character);
            }
            else if (!joinsDelimiters || index == 0 || !delimiters.Contains(line[index - 1]))
            {
                fields.Add(field.ToString());
                field.Clear();
            }
        }

        fields.Add(field.ToString());
        return fields;
    }
}
