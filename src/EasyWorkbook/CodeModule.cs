using System.Text;
using System.Text.RegularExpressions;
using EasyWorkbook.Macros;

namespace EasyWorkbook;

/// <summary>Code of a module. Lines are counted from 1.</summary>
public sealed partial class CodeModule
{
    private readonly VBProject _project;
    private readonly VbaModule _module;

    internal CodeModule(VBProject project, VbaModule module)
    {
        _project = project;
        _module = module;
    }

    /// <summary>Name of the module.</summary>
    public string Name => _module.Name;

    /// <summary>Number of lines.</summary>
    public int CountOfLines => _module.Code.Count;

    /// <summary>Number of lines before the first procedure.</summary>
    public int CountOfDeclarationLines
    {
        get
        {
            var code = _module.Code;
            var count = code.TakeWhile(line => !ProcedurePattern().IsMatch(line)).Count();

            // Comments directly above a procedure belong to it.
            while (count < code.Count && count > 0 && code[count - 1].TrimStart().StartsWith('\''))
            {
                count--;
            }

            return count;
        }
    }

    /// <summary>Text of lines: <c>Lines[1, 3]</c> returns the first three.</summary>
    public CodeLines Lines => new(_module);

    /// <summary>Adds code before the first procedure, or at the end when there are none.</summary>
    /// <param name="String">Code.</param>
    public void AddFromString(string String) => InsertLines(CountOfDeclarationLines + 1, String);

    /// <summary>Adds code from a text file, as <see cref="AddFromString"/> does.</summary>
    /// <param name="FileName">Path of a file in UTF-8.</param>
    public void AddFromFile(string FileName) => AddFromString(File.ReadAllText(FileName, Encoding.UTF8));

    /// <summary>Inserts code before a line.</summary>
    /// <param name="Line">Number of the line; a number after the last line adds the code at the end.</param>
    /// <param name="String">Code of one or more lines.</param>
    public void InsertLines(int Line, string String)
    {
        ArgumentNullException.ThrowIfNull(String);
        ArgumentOutOfRangeException.ThrowIfLessThan(Line, 1);
        _module.Insert(Line, String);
        _project.MarkChanged();
    }

    /// <summary>Replaces a line.</summary>
    /// <param name="Line">Number of the line.</param>
    /// <param name="String">New code of one or more lines.</param>
    public void ReplaceLine(int Line, string String)
    {
        ArgumentNullException.ThrowIfNull(String);
        CheckLines(Line, 1);
        _module.Replace(Line, String);
        _project.MarkChanged();
    }

    /// <summary>Deletes lines.</summary>
    /// <param name="StartLine">Number of the first line.</param>
    /// <param name="Count">Number of lines.</param>
    public void DeleteLines(int StartLine, int Count = 1)
    {
        CheckLines(StartLine, Count);
        _module.Delete(StartLine, Count);
        _project.MarkChanged();
    }

    private void CheckLines(int start, int count)
    {
        ArgumentOutOfRangeException.ThrowIfLessThan(start, 1);
        ArgumentOutOfRangeException.ThrowIfLessThan(count, 1);
        if (start > CountOfLines - count + 1)
        {
            throw new ArgumentOutOfRangeException(nameof(start), $"The module '{Name}' has only {CountOfLines} lines.");
        }
    }

    [GeneratedRegex(@"^\s*(?:(?:Public|Private|Friend|Static)\s+)*(?:Sub|Function|Property\s+(?:Get|Let|Set))\s", RegexOptions.IgnoreCase)]
    private static partial Regex ProcedurePattern();
}

/// <summary>Reads lines of a module.</summary>
public sealed class CodeLines
{
    private readonly VbaModule _module;

    internal CodeLines(VbaModule module) => _module = module;

    /// <summary>Returns lines separated with a line break. Lines after the end are left out.</summary>
    /// <param name="StartLine">Number of the first line.</param>
    /// <param name="Count">Number of lines.</param>
    public string this[int StartLine, int Count]
    {
        get
        {
            ArgumentOutOfRangeException.ThrowIfLessThan(StartLine, 1);
            ArgumentOutOfRangeException.ThrowIfNegative(Count);
            return string.Join("\r\n", _module.Code.Skip(StartLine - 1).Take(Count));
        }
    }
}
