using System.Text.RegularExpressions;

namespace EasyWorkbook.Macros;

/// <summary>A module of a macro project with its complete source, also the attributes that the editor hides.</summary>
internal sealed partial class VbaModule
{
    private const string NewLine = "\r\n";

    private const string DocumentAttributes = """
        Attribute VB_GlobalNameSpace = False
        Attribute VB_Creatable = False
        Attribute VB_PredeclaredId = True
        Attribute VB_Exposed = True
        Attribute VB_TemplateDerived = False
        Attribute VB_Customizable = True
        """;

    private const string ClassAttributes = """
        Attribute VB_Base = "0{FCFB3D2A-A0FA-1068-A738-08002B3371B5}"
        Attribute VB_GlobalNameSpace = False
        Attribute VB_Creatable = False
        Attribute VB_PredeclaredId = False
        Attribute VB_Exposed = False
        Attribute VB_TemplateDerived = False
        Attribute VB_Customizable = False
        """;

    private const string ClassFileHeader = """
        VERSION 1.0 CLASS
        BEGIN
          MultiUse = -1  'True
        END
        """;

    private readonly List<string> _lines;

    public VbaModule(vbext_ComponentType type, string name, IReadOnlyList<VbaRecord> records, string source)
    {
        Type = type;
        Name = name;
        Records = records;
        _lines = SplitLines(source);
    }

    public vbext_ComponentType Type { get; }

    public string Name { get; private set; }

    /// <summary>Records read from the project. Those with names and positions are replaced when the project is written.</summary>
    public IReadOnlyList<VbaRecord> Records { get; }

    public string Source => string.Join(NewLine, _lines) + NewLine;

    /// <summary>Lines shown in the editor.</summary>
    public IReadOnlyList<string> Code => _lines.Where(line => !IsAttribute(line)).ToList();

    public static VbaModule Create(vbext_ComponentType type, string name, string? baseClass = null)
    {
        var attributes = type switch
        {
            vbext_ComponentType.vbext_ct_StdModule => string.Empty,
            vbext_ComponentType.vbext_ct_ClassModule => ClassAttributes,
            _ => $"Attribute VB_Base = \"0{{{baseClass}}}\"{NewLine}{DocumentAttributes}",
        };
        return new VbaModule(type, name, CreateRecords(type), $"{NameAttribute(name)}{NewLine}{attributes}");
    }

    /// <summary>Reads a module exported from the editor. Its name is null when the file does not give one.</summary>
    public static (VbaModule Module, string? Name) Parse(string text)
    {
        var lines = SplitLines(text);
        var isClass = lines.Count > 0 && lines[0].StartsWith("VERSION ", StringComparison.OrdinalIgnoreCase);
        if (isClass)
        {
            var end = lines.FindIndex(line => line.Trim().Equals("END", StringComparison.OrdinalIgnoreCase));
            if (!lines[0].TrimEnd().EndsWith("CLASS", StringComparison.OrdinalIgnoreCase) || end < 0)
            {
                throw new NotSupportedException("Only standard modules (.bas) and class modules (.cls) can be imported.");
            }

            lines.RemoveRange(0, end + 1);
        }

        var name = lines.Select(line => NamePattern().Match(line)).FirstOrDefault(match => match.Success)?.Groups["name"].Value;
        var module = Create(isClass ? vbext_ComponentType.vbext_ct_ClassModule : vbext_ComponentType.vbext_ct_StdModule, name ?? string.Empty);

        // Attributes from the file replace the default ones, and those that describe procedures stay in their places.
        var header = lines.TakeWhile(IsAttribute).ToList();
        foreach (var attribute in header)
        {
            var key = attribute[..(attribute.IndexOf('=') + 1)];
            var index = module._lines.FindIndex(line => line.StartsWith(key, StringComparison.OrdinalIgnoreCase));
            if (index >= 0)
            {
                module._lines[index] = attribute;
            }
            else
            {
                module._lines.Add(attribute);
            }
        }

        module._lines.AddRange(lines.Skip(header.Count));
        return (module, name);
    }

    /// <summary>Text of a file such as the editor exports.</summary>
    public string ToFile() => Type == vbext_ComponentType.vbext_ct_StdModule
        ? Source
        : ClassFileHeader.ReplaceLineEndings(NewLine) + NewLine + string.Join(NewLine, _lines.Where(line => !IsLeftOutOfFile(line))) + NewLine;

    public void Rename(string name)
    {
        Name = name;
        var index = _lines.FindIndex(line => NamePattern().IsMatch(line));
        if (index >= 0)
        {
            _lines[index] = NameAttribute(name);
        }
        else
        {
            _lines.Insert(0, NameAttribute(name));
        }
    }

    /// <summary>Inserts text before a visible line counted from 1, or after the last one.</summary>
    public void Insert(int line, string text) => _lines.InsertRange(IndexOf(line), CodeOf(text));

    /// <summary>Replaces a visible line and keeps attributes that describe it.</summary>
    public void Replace(int line, string text)
    {
        var index = IndexOf(line);
        _lines.RemoveAt(index);
        _lines.InsertRange(index, CodeOf(text));
    }

    /// <summary>Deletes visible lines with attributes that describe them.</summary>
    public void Delete(int line, int count)
    {
        var first = IndexOf(line);
        var end = IndexOf(line + count - 1) + 1;
        while (end < _lines.Count && IsAttribute(_lines[end]))
        {
            end++;
        }

        _lines.RemoveRange(first, end - first);
    }

    private static List<VbaRecord> CreateRecords(vbext_ComponentType type) =>
    [
        new(VbaRecord.ModuleName, []),
        new(VbaRecord.ModuleNameUnicode, []),
        new(VbaRecord.ModuleStreamName, []),
        new(VbaRecord.ModuleStreamNameUnicode, []),
        new(0x1C, []), // description
        new(0x48, []), // description in Unicode
        new(VbaRecord.ModuleSourceOffset, []),
        VbaRecord.Number(0x1E, 0), // help topic
        VbaRecord.ShortNumber(0x2C, 0xFFFF), // cookie
        new(type == vbext_ComponentType.vbext_ct_StdModule ? (ushort)0x21 : (ushort)0x22, []), // kind
        new(VbaRecord.ModuleEnd, []),
    ];

    private static List<string> SplitLines(string text)
    {
        var lines = text.ReplaceLineEndings("\n").Split('\n').ToList();
        if (lines[^1].Length == 0)
        {
            lines.RemoveAt(lines.Count - 1);
        }

        return lines;
    }

    /// <summary>Lines of code without attributes of a whole module, which files have at the top.</summary>
    private static IEnumerable<string> CodeOf(string text) =>
        SplitLines(text).Where(line => !line.StartsWith("Attribute VB_", StringComparison.OrdinalIgnoreCase));

    private static string NameAttribute(string name) => $"Attribute VB_Name = \"{name}\"";

    private static bool IsAttribute(string line) => AttributePattern().IsMatch(line);

    /// <summary>The editor does not export these attributes.</summary>
    private static bool IsLeftOutOfFile(string line) =>
        line.StartsWith("Attribute VB_Base ", StringComparison.Ordinal)
        || line.StartsWith("Attribute VB_TemplateDerived ", StringComparison.Ordinal)
        || line.StartsWith("Attribute VB_Customizable ", StringComparison.Ordinal);

    /// <summary>Position of a visible line in the complete source.</summary>
    private int IndexOf(int line)
    {
        var visible = 0;
        for (var index = 0; index < _lines.Count; index++)
        {
            if (!IsAttribute(_lines[index]) && ++visible == line)
            {
                return index;
            }
        }

        return _lines.Count;
    }

    [GeneratedRegex(@"^Attribute [\p{L}\p{N}_.]+ = ", RegexOptions.IgnoreCase)]
    private static partial Regex AttributePattern();

    [GeneratedRegex(@"^Attribute VB_Name = ""(?<name>[^""]*)""", RegexOptions.IgnoreCase)]
    private static partial Regex NamePattern();
}
