namespace EasyWorkbook;

/// <summary>Header and footer of some pages of a worksheet.</summary>
public sealed class Page
{
    private readonly Func<char, HeaderFooter> _header;
    private readonly Func<char, HeaderFooter> _footer;

    internal Page(Func<char, HeaderFooter> header, Func<char, HeaderFooter> footer) => (_header, _footer) = (header, footer);

    /// <summary>Left part of the header.</summary>
    public HeaderFooter LeftHeader => _header('L');

    /// <summary>Center part of the header.</summary>
    public HeaderFooter CenterHeader => _header('C');

    /// <summary>Right part of the header.</summary>
    public HeaderFooter RightHeader => _header('R');

    /// <summary>Left part of the footer.</summary>
    public HeaderFooter LeftFooter => _footer('L');

    /// <summary>Center part of the footer.</summary>
    public HeaderFooter CenterFooter => _footer('C');

    /// <summary>Right part of the footer.</summary>
    public HeaderFooter RightFooter => _footer('R');
}

/// <summary>One part of a header or footer.</summary>
public sealed class HeaderFooter
{
    private readonly Func<string> _read;
    private readonly Action<string> _write;

    internal HeaderFooter(Func<string> read, Action<string> write) => (_read, _write) = (read, write);

    /// <summary>The text, with codes such as <c>&amp;P</c> for the page number.</summary>
    public string Text
    {
        get => _read();
        set
        {
            ArgumentNullException.ThrowIfNull(value);
            _write(value);
        }
    }
}
