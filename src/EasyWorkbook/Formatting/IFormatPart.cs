using DocumentFormat.OpenXml;
using EasyWorkbook.Storage;

namespace EasyWorkbook.Formatting;

/// <summary>
/// One aspect of a format (font, fill or border) of whatever owns it: cells, a named style or a conditional
/// format. It lets <see cref="Font"/>, <see cref="Interior"/> and <see cref="Borders"/> work on all of them.
/// </summary>
internal interface IFormatPart<T>
    where T : OpenXmlCompositeElement
{
    ThemeColors Theme { get; }

    /// <summary>The different values used by the owner; a range may have several.</summary>
    IReadOnlyCollection<T> Read();

    void Change(Action<T> change);
}

internal static class FormatPartExtensions
{
    /// <summary>Returns the value shared by all parts, or the default value when they differ, as Null does in VBA.</summary>
    public static TResult? Common<T, TResult>(this IFormatPart<T> part, Func<T, TResult?> read)
        where T : OpenXmlCompositeElement
    {
        var values = part.Read().Select(read).Distinct().Take(2).ToList();
        return values.Count == 1 ? values[0] : default;
    }
}

/// <summary>A format part given by two functions.</summary>
internal sealed class FormatPart<T>(ThemeColors theme, Func<IReadOnlyCollection<T>> read, Action<Action<T>> change) : IFormatPart<T>
    where T : OpenXmlCompositeElement
{
    public ThemeColors Theme => theme;

    public IReadOnlyCollection<T> Read() => read();

    public void Change(Action<T> action) => change(action);
}
