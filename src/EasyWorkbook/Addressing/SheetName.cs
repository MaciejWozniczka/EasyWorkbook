using System.Text.RegularExpressions;

namespace EasyWorkbook.Addressing;

/// <summary>Rules for worksheet names and for quoting them in formulas.</summary>
internal static partial class SheetName
{
    private const int MaxLength = 31;

    private static readonly char[] ForbiddenCharacters = ['[', ']', ':', '*', '?', '/', '\\'];

    public static void Validate(string name)
    {
        if (string.IsNullOrWhiteSpace(name) || name.Length > MaxLength)
        {
            throw new ArgumentException($"A sheet name must have 1 to {MaxLength} characters: '{name}'.");
        }

        if (name.IndexOfAny(ForbiddenCharacters) >= 0 || name[0] == '\'' || name[^1] == '\'')
        {
            throw new ArgumentException(
                $"A sheet name cannot contain [ ] : * ? / \\ or start or end with an apostrophe: '{name}'.");
        }
    }

    public static string Quote(string name) =>
        PlainName().IsMatch(name) && !LooksLikeReference().IsMatch(name)
            ? name
            : $"'{name.Replace("'", "''")}'";

    [GeneratedRegex(@"^[\p{L}_][\p{L}\p{N}_.]*$")]
    private static partial Regex PlainName();

    [GeneratedRegex(@"^([A-Z]{1,3}\d+|R\d*(C\d*)?|C\d*|TRUE|FALSE)$", RegexOptions.IgnoreCase | RegexOptions.CultureInvariant)]
    private static partial Regex LooksLikeReference();
}
