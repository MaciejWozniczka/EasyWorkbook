using System.Text.RegularExpressions;

namespace EasyWorkbook.Formulas;

/// <summary>
/// Names defined by LET and LAMBDA are stored with the prefix <c>_xlpm.</c>, and optional parameters, written as
/// <c>[name]</c>, are declared with <c>_xlop.</c>.
/// </summary>
internal static class LambdaParameters
{
    private const string Prefix = "_xlpm.";
    private const string OptionalPrefix = "_xlop.";

    public static string AddPrefixes(string formula)
    {
        if (!formula.Contains("LET(", StringComparison.OrdinalIgnoreCase) && !formula.Contains("LAMBDA(", StringComparison.OrdinalIgnoreCase))
        {
            return formula;
        }

        var tokens = FutureFunctions.Token().Matches(formula).Where(match => !match.Groups["other"].Success).ToList();
        var changes = new SortedDictionary<int, (int Length, string Text)>();
        var open = new Stack<(int Token, List<int> Arguments)>();
        for (var index = 0; index < tokens.Count; index++)
        {
            switch (tokens[index].Value)
            {
                case "(" or "{":
                    open.Push((index, [index + 1]));
                    break;
                case "," when open.Count > 0:
                    open.Peek().Arguments.Add(index + 1);
                    break;
                case ")" or "}" when open.Count > 0:
                    var (start, arguments) = open.Pop();
                    var function = start > 0 && tokens[start].Value == "(" ? tokens[start - 1].Value.ToUpperInvariant() : null;
                    if (function is "LET" or "LAMBDA")
                    {
                        Mark(tokens.GetRange(start, index - start), Declared(function, tokens, arguments));
                    }

                    break;
            }
        }

        foreach (var (position, change) in changes.Reverse())
        {
            formula = formula.Remove(position, change.Length).Insert(position, change.Text);
        }

        return formula;

        void Mark(List<Match> scope, Dictionary<string, bool> names)
        {
            foreach (var token in scope)
            {
                if (token.Groups["optional"].Success && names.ContainsKey(token.Value))
                {
                    changes[token.Index] = (token.Length, OptionalPrefix + token.Value[1..^1]);
                }
                else if (token.Groups["name"].Success && names.TryGetValue(token.Value, out var isFunction))
                {
                    // The same word can also be a sheet, a table or a function.
                    var next = formula.ElementAtOrDefault(token.Index + token.Length);
                    if (next is not ('!' or '[') && (next != '(' || isFunction))
                    {
                        changes[token.Index] = (token.Length, Prefix + token.Value);
                    }
                }
            }
        }
    }

    /// <summary>Names defined by the function, each with the answer to whether it can be called like a function.</summary>
    private static Dictionary<string, bool> Declared(string function, List<Match> tokens, List<int> arguments)
    {
        // The last argument is the result. In LET, names and their values alternate.
        var names = new Dictionary<string, bool>(StringComparer.OrdinalIgnoreCase);
        for (var index = 0; index < arguments.Count - 1; index += function == "LET" ? 2 : 1)
        {
            var token = tokens[arguments[index]];
            if (token.Groups["name"].Success)
            {
                names[token.Value] = function == "LET"
                    ? tokens[arguments[index + 1]].Value.Equals("LAMBDA", StringComparison.OrdinalIgnoreCase)
                    : !FutureFunctions.Contains(token.Value);
            }
            else if (token.Groups["optional"].Success && function == "LAMBDA")
            {
                names[token.Value] = false;
                names[token.Value[1..^1]] = !FutureFunctions.Contains(token.Value[1..^1]);
            }
        }

        return names;
    }
}
