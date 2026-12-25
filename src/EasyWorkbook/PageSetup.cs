using System.Text;
using DocumentFormat.OpenXml;
using EasyWorkbook.Addressing;
using EasyWorkbook.Formatting;
using EasyWorkbook.Storage;
using S = DocumentFormat.OpenXml.Spreadsheet;

namespace EasyWorkbook;

/// <summary>Print settings of a worksheet. Margins are in points; 72 points are one inch.</summary>
public sealed class PageSetup
{
    private const string PrintAreaName = "_xlnm.Print_Area";
    private const string PrintTitlesName = "_xlnm.Print_Titles";
    private const double PointsPerInch = 72;

    private readonly Worksheet _sheet;

    internal PageSetup(Worksheet sheet) => _sheet = sheet;

    /// <summary>Portrait or landscape.</summary>
    public XlPageOrientation Orientation
    {
        get => _sheet.Frame.GetFirstChild<S.PageSetup>()?.Orientation?.Value == S.OrientationValues.Landscape
            ? XlPageOrientation.xlLandscape
            : XlPageOrientation.xlPortrait;
        set => Setup.Orientation = value == XlPageOrientation.xlLandscape ? S.OrientationValues.Landscape : S.OrientationValues.Portrait;
    }

    /// <summary>Paper size.</summary>
    public XlPaperSize PaperSize
    {
        get => (XlPaperSize)(_sheet.Frame.GetFirstChild<S.PageSetup>()?.PaperSize?.Value ?? (uint)XlPaperSize.xlPaperLetter);
        set => Setup.PaperSize = (uint)value;
    }

    /// <summary>Scale in percent, from 10 to 400, or null when the sheet is fitted to pages.</summary>
    public int? Zoom
    {
        get => IsFitted ? null : (int)(_sheet.Frame.GetFirstChild<S.PageSetup>()?.Scale?.Value ?? 100);
        set
        {
            if (value is < 10 or > 400)
            {
                throw new ArgumentOutOfRangeException(nameof(value), "Zoom must be from 10 to 400.");
            }

            IsFitted = value is null;
            Setup.Scale = (uint?)value;
        }
    }

    /// <summary>Number of pages across, or null for any number. Setting it turns on fitting.</summary>
    public int? FitToPagesWide
    {
        get => ToPages(_sheet.Frame.GetFirstChild<S.PageSetup>()?.FitToWidth?.Value);
        set
        {
            Setup.FitToWidth = FromPages(value);
            IsFitted = true;
        }
    }

    /// <summary>Number of pages down, or null for any number. Setting it turns on fitting.</summary>
    public int? FitToPagesTall
    {
        get => ToPages(_sheet.Frame.GetFirstChild<S.PageSetup>()?.FitToHeight?.Value);
        set
        {
            Setup.FitToHeight = FromPages(value);
            IsFitted = true;
        }
    }

    /// <summary>Range to print, for example <c>$A$1:$D$50</c>. An empty string prints the whole sheet.</summary>
    public string PrintArea
    {
        get => _sheet.Names.Find(PrintAreaName)?.TryGetRange()?.Address ?? string.Empty;
        set => SetName(PrintAreaName, string.IsNullOrEmpty(value) ? null : _sheet.Range[value].QualifiedAddress);
    }

    /// <summary>Rows repeated at the top of each page, for example <c>$1:$1</c>.</summary>
    public string PrintTitleRows
    {
        get => Title(area => area.IsEntireRows);
        set => SetTitles(value, PrintTitleColumns);
    }

    /// <summary>Columns repeated at the left of each page, for example <c>$A:$A</c>.</summary>
    public string PrintTitleColumns
    {
        get => Title(area => area.IsEntireColumns);
        set => SetTitles(PrintTitleRows, value);
    }

    /// <summary>Left margin.</summary>
    public double LeftMargin
    {
        get => Margins.Left!.Value * PointsPerInch;
        set => Margins.Left = value / PointsPerInch;
    }

    /// <summary>Right margin.</summary>
    public double RightMargin
    {
        get => Margins.Right!.Value * PointsPerInch;
        set => Margins.Right = value / PointsPerInch;
    }

    /// <summary>Top margin.</summary>
    public double TopMargin
    {
        get => Margins.Top!.Value * PointsPerInch;
        set => Margins.Top = value / PointsPerInch;
    }

    /// <summary>Bottom margin.</summary>
    public double BottomMargin
    {
        get => Margins.Bottom!.Value * PointsPerInch;
        set => Margins.Bottom = value / PointsPerInch;
    }

    /// <summary>Distance of the header from the top of the page.</summary>
    public double HeaderMargin
    {
        get => Margins.Header!.Value * PointsPerInch;
        set => Margins.Header = value / PointsPerInch;
    }

    /// <summary>Distance of the footer from the bottom of the page.</summary>
    public double FooterMargin
    {
        get => Margins.Footer!.Value * PointsPerInch;
        set => Margins.Footer = value / PointsPerInch;
    }

    /// <summary>Centers the sheet between the left and right margins.</summary>
    public bool CenterHorizontally
    {
        get => Options.HorizontalCentered?.Value ?? false;
        set => Options.HorizontalCentered = value ? true : null;
    }

    /// <summary>Centers the sheet between the top and bottom margins.</summary>
    public bool CenterVertically
    {
        get => Options.VerticalCentered?.Value ?? false;
        set => Options.VerticalCentered = value ? true : null;
    }

    /// <summary>Prints gridlines.</summary>
    public bool PrintGridlines
    {
        get => Options.GridLines?.Value ?? false;
        set => Options.GridLines = value ? true : null;
    }

    /// <summary>Prints row and column headings.</summary>
    public bool PrintHeadings
    {
        get => Options.Headings?.Value ?? false;
        set => Options.Headings = value ? true : null;
    }

    /// <summary>Left part of the header. Codes such as <c>&amp;P</c> (page) and <c>&amp;D</c> (date) work as in VBA.</summary>
    public string LeftHeader
    {
        get => Section<S.OddHeader>('L').Text;
        set => Section<S.OddHeader>('L').Text = value;
    }

    /// <summary>Center part of the header.</summary>
    public string CenterHeader
    {
        get => Section<S.OddHeader>('C').Text;
        set => Section<S.OddHeader>('C').Text = value;
    }

    /// <summary>Right part of the header.</summary>
    public string RightHeader
    {
        get => Section<S.OddHeader>('R').Text;
        set => Section<S.OddHeader>('R').Text = value;
    }

    /// <summary>Left part of the footer.</summary>
    public string LeftFooter
    {
        get => Section<S.OddFooter>('L').Text;
        set => Section<S.OddFooter>('L').Text = value;
    }

    /// <summary>Center part of the footer.</summary>
    public string CenterFooter
    {
        get => Section<S.OddFooter>('C').Text;
        set => Section<S.OddFooter>('C').Text = value;
    }

    /// <summary>Right part of the footer.</summary>
    public string RightFooter
    {
        get => Section<S.OddFooter>('R').Text;
        set => Section<S.OddFooter>('R').Text = value;
    }

    /// <summary>Uses <see cref="FirstPage"/> for the first page. Otherwise it looks like the others.</summary>
    public bool DifferentFirstPageHeaderFooter
    {
        get => _sheet.Frame.GetFirstChild<S.HeaderFooter>()?.DifferentFirst?.Value ?? false;
        set => Edit<S.HeaderFooter>().DifferentFirst = value ? true : null;
    }

    /// <summary>Uses <see cref="EvenPage"/> for even pages. Otherwise they look like the others.</summary>
    public bool OddAndEvenPagesHeaderFooter
    {
        get => _sheet.Frame.GetFirstChild<S.HeaderFooter>()?.DifferentOddEven?.Value ?? false;
        set => Edit<S.HeaderFooter>().DifferentOddEven = value ? true : null;
    }

    /// <summary>Header and footer of the first page, for example <c>FirstPage.CenterHeader.Text</c>.</summary>
    public Page FirstPage => new(Section<S.FirstHeader>, Section<S.FirstFooter>);

    /// <summary>Header and footer of even pages.</summary>
    public Page EvenPage => new(Section<S.EvenHeader>, Section<S.EvenFooter>);

    private S.PageSetup Setup => Edit<S.PageSetup>();

    private S.PrintOptions Options => Edit<S.PrintOptions>();

    private S.PageMargins Margins
    {
        get
        {
            var margins = Edit<S.PageMargins>();
            margins.Left ??= 0.7;
            margins.Right ??= 0.7;
            margins.Top ??= 0.75;
            margins.Bottom ??= 0.75;
            margins.Header ??= 0.3;
            margins.Footer ??= 0.3;
            return margins;
        }
    }

    private bool IsFitted
    {
        get => _sheet.Frame.SheetProperties?.PageSetupProperties?.FitToPage?.Value ?? false;
        set
        {
            var properties = Edit<S.SheetProperties>();
            (properties.PageSetupProperties ??= new S.PageSetupProperties()).FitToPage = value ? true : null;
        }
    }

    private static int? ToPages(uint? stored) => stored == 0 ? null : (int)(stored ?? 1);

    private static uint FromPages(int? pages) => pages is null or > 0
        ? (uint)(pages ?? 0)
        : throw new ArgumentOutOfRangeException(nameof(pages), "The number of pages must be positive, or null for any number.");

    /// <summary>Splits stored text such as <c>&amp;LLeft&amp;CCenter</c> into its parts.</summary>
    private static Dictionary<char, string> Split(string? text)
    {
        var parts = new Dictionary<char, string>();
        var section = 'C';
        var current = new StringBuilder();
        for (var index = 0; index < text?.Length; index++)
        {
            if (text[index] != '&' || index + 1 == text.Length)
            {
                current.Append(text[index]);
                continue;
            }

            var code = text[++index];
            if (code is 'L' or 'C' or 'R')
            {
                parts[section] = current.ToString();
                current.Clear();
                section = code;
            }
            else
            {
                current.Append('&').Append(code);
            }
        }

        parts[section] = current.ToString();
        return parts;
    }

    private T Edit<T>()
        where T : OpenXmlElement, new()
    {
        _sheet.Workbook.Saved = false;
        return _sheet.Frame.GetOrAddChild<T>();
    }

    private HeaderFooter Section<T>(char section)
        where T : OpenXmlLeafTextElement, new() => new(
            () => Split(_sheet.Frame.GetFirstChild<S.HeaderFooter>()?.GetFirstChild<T>()?.Text).GetValueOrDefault(section, string.Empty),
            value =>
            {
                var stored = Edit<S.HeaderFooter>();
                var parts = Split(stored.GetFirstChild<T>()?.Text);
                parts[section] = value;
                var text = string.Concat("LCR".Where(key => parts.GetValueOrDefault(key, string.Empty).Length > 0).Select(key => $"&{key}{parts[key]}"));
                if (text.Length > 255)
                {
                    throw new ArgumentException("A header or footer can have at most 255 characters.");
                }

                stored.SetChild(text.Length == 0 ? null : new T { Text = text });
            });

    private string Title(Func<CellArea, bool> isWanted) => string.Join(',',
        (_sheet.Names.Find(PrintTitlesName)?.TryGetRange()?.CellAreas ?? []).Where(isWanted).Select(area => A1.Format(area, true, true)));

    private void SetTitles(string rows, string columns)
    {
        var parts = new[] { columns, rows }.Where(part => !string.IsNullOrEmpty(part)).Select(part => _sheet.Range[part].QualifiedAddress).ToList();
        SetName(PrintTitlesName, parts.Count == 0 ? null : string.Join(',', parts));
    }

    private void SetName(string name, string? target)
    {
        if (target is null)
        {
            _sheet.Names.Find(name)?.Delete();
        }
        else
        {
            _sheet.Names.Add(name, target);
        }

        _sheet.Workbook.Saved = false;
    }
}
