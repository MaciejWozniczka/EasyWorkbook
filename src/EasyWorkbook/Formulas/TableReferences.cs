using System.Text.RegularExpressions;

namespace EasyWorkbook.Formulas;

/// <summary>Works on structured references such as <c>Orders[Price]</c> and <c>[@Price]</c>.</summary>
internal static partial class TableReferences
{
    private const string ThisRow = "[#This Row]";

    /// <summary>Turns <c>[@Price]</c> into the form stored in files: <c>Orders[[#This Row],[Price]]</c>.</summary>
    /// <param name="formula">Formula text.</param>
    /// <param name="table">Returns the name of the table with the formula, or null outside of tables.</param>
    public static string ExpandThisRow(string formula, Func<string?> table) => !formula.Contains("[@")
        ? formula
        : Rewrite(formula, (name, specifier) =>
        {
            if (!specifier.StartsWith("[@"))
            {
                return name + specifier;
            }

            var owner = name.Length > 0 ? name : table() ?? throw new ArgumentException($"'{specifier}' can be used only in a table.");
            var column = specifier[2..^1];
            return column.Length == 0 ? owner + ThisRow
                : column[0] == '[' ? $"{owner}[{ThisRow},{column}]"
                : $"{owner}[{ThisRow},[{column}]]";
        });

    public static string RenameTable(string formula, string oldName, string newName) => Rewrite(
        formula, (name, specifier) => (name.Equals(oldName, StringComparison.OrdinalIgnoreCase) ? newName : name) + specifier);

    public static string RenameColumn(string formula, string table, string oldName, string newName)
    {
        var (from, to) = ($"[{EscapeColumn(oldName)}]", $"[{EscapeColumn(newName)}]");
        return Rewrite(formula, (name, specifier) => name + (
            !name.Equals(table, StringComparison.OrdinalIgnoreCase) ? specifier
            : specifier.Equals(from, StringComparison.OrdinalIgnoreCase) ? to
            : specifier.StartsWith("[[") ? "[" + specifier[1..^1].Replace(from, to, StringComparison.OrdinalIgnoreCase) + "]"
            : specifier));
    }

    /// <summary>Escapes characters that have a meaning inside brackets.</summary>
    public static string EscapeColumn(string name) => SpecialCharacter().Replace(name, "'$0");

    public static string UnescapeColumn(string name) => EscapedCharacter().Replace(name, "$1");

    private static string Rewrite(string formula, Func<string, string, string> map) => Reference().Replace(
        formula, match => match.Groups["specifier"].Success ? map(match.Groups["table"].Value, match.Groups["specifier"].Value) : match.Value);

    /// <summary>A structured reference, or text in quotes, which is matched only to be left alone.</summary>
    [GeneratedRegex(
        @"""(?:[^""]|"""")*""|'(?:[^']|'')*'!"
        + @"|(?<table>(?<![\p{L}\p{N}_.\\])[\p{L}_\\][\p{L}\p{N}_.\\]*)?(?<specifier>\[(?:[^\[\]']|'.|\[(?:[^\[\]']|'.)*\])*\])",
        RegexOptions.CultureInvariant)]
    private static partial Regex Reference();

    [GeneratedRegex(@"[\[\]#'@]")]
    private static partial Regex SpecialCharacter();

    [GeneratedRegex("'(.)")]
    private static partial Regex EscapedCharacter();
}
