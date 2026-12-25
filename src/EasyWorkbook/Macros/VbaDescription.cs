using System.Text.RegularExpressions;

namespace EasyWorkbook.Macros;

/// <summary>The "PROJECT" stream: a text with kinds of modules, protection and state of windows (MS-OVBA 2.3.1).</summary>
internal sealed partial class VbaDescription
{
    /// <summary>
    /// A project without a password. The last three values are encrypted with the identifier, so all four belong together
    /// (MS-OVBA 2.4.3).
    /// </summary>
    private const string Template = """
        ID="{5B2F6E0C-3D47-4A8E-9C15-7E60B1A4D293}"
        Name="VBAProject"
        HelpContextID="0"
        VersionCompatible32="393222000"
        CMG="5A58B144BC48BC48BC48BC48"
        DPB="3735DC27E429EA2AEA2AEA"
        GC="C1C32AAF2BAF2B50"

        [Host Extender Info]
        &H00000001={3832D640-CF90-11CF-8E43-00A0C911005A};VBE;&H00000000

        [Workspace]
        """;

    /// <summary>Longest text of the password field when there is no password: up to 11 bytes, while a password takes at least 36.</summary>
    private const int MaxLengthWithoutPassword = 22;

    private const string WorkspaceHeader = "[Workspace]";

    private readonly List<string> _lines;

    private VbaDescription(string text) => _lines = [.. text.ReplaceLineEndings("\n").TrimEnd('\n').Split('\n')];

    public bool IsLocked => _lines.Select(line => PasswordPattern().Match(line)).Any(match => match.Success && match.Groups["value"].Length > MaxLengthWithoutPassword);

    public static VbaDescription Create() => new(Template);

    public static VbaDescription Parse(string text) => new(text);

    public vbext_ComponentType TypeOf(string module) => Find(module) is { Success: true } match
        ? match.Groups["kind"].Value.ToUpperInvariant() switch
        {
            "DOCUMENT" => vbext_ComponentType.vbext_ct_Document,
            "CLASS" => vbext_ComponentType.vbext_ct_ClassModule,
            "BASECLASS" => vbext_ComponentType.vbext_ct_MSForm,
            _ => vbext_ComponentType.vbext_ct_StdModule,
        }
        : vbext_ComponentType.vbext_ct_StdModule;

    public void SetName(string name)
    {
        var index = _lines.FindIndex(line => line.StartsWith("Name=", StringComparison.OrdinalIgnoreCase));
        _lines[index < 0 ? throw new InvalidDataException("The macro project has no name.") : index] = $"Name=\"{name}\"";
    }

    public void Add(VbaModule module)
    {
        var line = module.Type switch
        {
            vbext_ComponentType.vbext_ct_Document => $"Document={module.Name}/&H00000000",
            vbext_ComponentType.vbext_ct_ClassModule => $"Class={module.Name}",
            _ => $"Module={module.Name}",
        };

        // Modules follow the identifier, which is the first line.
        _lines.Insert(Math.Max(0, _lines.FindLastIndex(item => ModulePattern().IsMatch(item))) + 1, line);
        var workspace = _lines.IndexOf(WorkspaceHeader);
        if (workspace >= 0)
        {
            _lines.Add($"{module.Name}=0, 0, 0, 0, C");
        }
    }

    public void Remove(string module)
    {
        _lines.RemoveAll(line => ModulePattern().Match(line) is { Success: true } match && IsSame(match.Groups["name"].Value, module));
        RemoveWindow(module);
    }

    public void Rename(string oldName, string newName)
    {
        var index = _lines.FindIndex(line => ModulePattern().Match(line) is { Success: true } match && IsSame(match.Groups["name"].Value, oldName));
        if (index >= 0)
        {
            _lines[index] = ModulePattern().Replace(_lines[index], match => $"{match.Groups["kind"].Value}={newName}");
        }

        if (RemoveWindow(oldName))
        {
            _lines.Add($"{newName}=0, 0, 0, 0, C");
        }
    }

    public override string ToString() => string.Join("\r\n", _lines) + "\r\n";

    private static bool IsSame(string left, string right) => left.Equals(right, StringComparison.OrdinalIgnoreCase);

    private Match? Find(string module) =>
        _lines.Select(line => ModulePattern().Match(line)).FirstOrDefault(match => match.Success && IsSame(match.Groups["name"].Value, module));

    private bool RemoveWindow(string module)
    {
        var workspace = _lines.IndexOf(WorkspaceHeader);
        var index = workspace < 0 ? -1 : _lines.FindIndex(workspace, line => line.StartsWith(module + "=", StringComparison.OrdinalIgnoreCase));
        if (index < 0)
        {
            return false;
        }

        _lines.RemoveAt(index);
        return true;
    }

    [GeneratedRegex(@"^(?<kind>Document|Module|Class|BaseClass)=(?<name>[^/]+)", RegexOptions.IgnoreCase)]
    private static partial Regex ModulePattern();

    [GeneratedRegex(@"^DPB=""(?<value>[^""]*)""", RegexOptions.IgnoreCase)]
    private static partial Regex PasswordPattern();
}
