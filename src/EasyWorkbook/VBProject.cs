using System.Text;
using System.Text.RegularExpressions;
using DocumentFormat.OpenXml.Packaging;
using EasyWorkbook.Macros;
using S = DocumentFormat.OpenXml.Spreadsheet;

namespace EasyWorkbook;

/// <summary>
/// Code of macros in a workbook. The code can be read and changed, but not run. A workbook with macros must be saved as .xlsm or
/// .xltm.
/// </summary>
/// <remarks>Changing the code removes a digital signature.</remarks>
public sealed partial class VBProject
{
    private const string WorkbookClass = "00020819-0000-0000-C000-000000000046";
    private const string SheetClass = "00020820-0000-0000-C000-000000000046";
    private const string DefaultWorkbookModule = "ThisWorkbook";

    private readonly Workbook _workbook;

    internal VBProject(Workbook workbook)
    {
        _workbook = workbook;
        if (workbook.Part.VbaProjectPart is { } part)
        {
            using var stream = part.GetStream(FileMode.Open, FileAccess.Read);
            using var data = new MemoryStream();
            stream.CopyTo(data);
            File = VbaProjectFile.Read(data.ToArray());
        }
        else
        {
            File = VbaProjectFile.Create();
        }
    }

    /// <summary>Name of the project.</summary>
    public string Name
    {
        get => File.Name;
        set
        {
            RequireUnlocked();
            CheckName(value);
            File.Name = value;
            MarkChanged();
        }
    }

    /// <summary>Tells whether the project is protected with a password. A protected project is kept, but cannot be read or changed.</summary>
    public vbext_ProjectProtection Protection => File.IsLocked ? vbext_ProjectProtection.vbext_pp_locked : vbext_ProjectProtection.vbext_pp_none;

    /// <summary>Modules.</summary>
    /// <exception cref="InvalidOperationException">The project is protected with a password.</exception>
    public VBComponents VBComponents
    {
        get
        {
            RequireUnlocked();
            AddMissingDocuments();
            return new VBComponents(this);
        }
    }

    internal VbaProjectFile File { get; }

    internal bool IsChanged { get; private set; }

    internal void MarkChanged()
    {
        IsChanged = true;
        _workbook.Saved = false;
    }

    /// <summary>Throws when a name cannot be given to a module.</summary>
    internal void CheckName(string name)
    {
        ArgumentNullException.ThrowIfNull(name);
        if (!NamePattern().IsMatch(name))
        {
            throw new ArgumentException($"'{name}' is not a valid name. Use up to 31 letters, digits and underscores, starting with a letter.");
        }

        if (IsUsed(name))
        {
            throw new ArgumentException($"The macro project already uses the name '{name}'.");
        }
    }

    /// <summary>Returns the first free name made of a text and a number.</summary>
    internal string NextName(string prefix) =>
        Enumerable.Range(1, int.MaxValue).Select(number => prefix + number).First(name => !IsUsed(name));

    internal void Rename(VbaModule module, string name)
    {
        CheckName(name);
        if (module.Type == vbext_ComponentType.vbext_ct_MSForm)
        {
            throw new NotSupportedException("Forms cannot be renamed.");
        }

        if (module.Type == vbext_ComponentType.vbext_ct_Document)
        {
            if (IsSame(WorkbookModule, module.Name))
            {
                Properties.CodeName = name;
            }
            else if (_workbook.Worksheets.FirstOrDefault(sheet => IsSame(sheet.CodeName, module.Name)) is { } sheet)
            {
                sheet.CodeName = name;
            }
        }

        File.Rename(module, name);
        MarkChanged();
    }

    /// <summary>Removes the module of a deleted sheet.</summary>
    internal void RemoveDocument(string codeName)
    {
        if (!File.IsLocked && File.Modules.FirstOrDefault(module => IsSame(module.Name, codeName)) is { } module)
        {
            File.Remove(module);
            MarkChanged();
        }
    }

    /// <summary>Gives a copied sheet the code of the original.</summary>
    internal void CopyDocument(Worksheet source, Worksheet copy)
    {
        if (File.IsLocked || File.Modules.FirstOrDefault(module => IsSame(module.Name, source.CodeName)) is not { Code.Count: > 0 } original)
        {
            return;
        }

        AddMissingDocuments();
        File.Modules.First(module => module.Name == copy.CodeName).Insert(1, string.Join('\n', original.Code));
        MarkChanged();
    }

    /// <summary>Writes the project to its part when it was changed.</summary>
    internal void Save()
    {
        if (!IsChanged)
        {
            return;
        }

        AddMissingDocuments();
        var data = File.Write();
        var part = _workbook.Part.VbaProjectPart ?? _workbook.Part.AddNewPart<VbaProjectPart>();
        foreach (var signature in part.Parts.Where(pair => pair.OpenXmlPart.RelationshipType.Contains("vbaProjectSignature", StringComparison.OrdinalIgnoreCase)).ToList())
        {
            part.DeletePart(signature.OpenXmlPart);
        }

        using var stream = new MemoryStream(data);
        part.FeedData(stream);
        IsChanged = false;
    }

    private static bool IsSame(string left, string right) => left.Equals(right, StringComparison.OrdinalIgnoreCase);

    private S.WorkbookProperties Properties => _workbook.Document.WorkbookProperties ??= new S.WorkbookProperties();

    private string WorkbookModule => _workbook.Document.WorkbookProperties?.CodeName?.Value ?? DefaultWorkbookModule;

    private bool IsUsed(string name) => IsSame(Name, name) || File.Modules.Any(module => IsSame(module.Name, name));

    private void RequireUnlocked()
    {
        if (File.IsLocked)
        {
            throw new InvalidOperationException("The macro project is protected with a password. It is kept in the file, but cannot be read or changed.");
        }
    }

    /// <summary>The workbook and every sheet have a module, connected with them by a code name.</summary>
    private void AddMissingDocuments()
    {
        var name = WorkbookModule;
        Properties.CodeName ??= name;
        AddDocument(name, WorkbookClass);
        var used = _workbook.Worksheets.Select(sheet => sheet.CodeName).ToHashSet(StringComparer.OrdinalIgnoreCase);
        used.Add(name);
        foreach (var sheet in _workbook.Worksheets)
        {
            if (sheet.CodeName.Length == 0)
            {
                // A file made by another program can have modules without connecting them with sheets.
                var expected = $"Sheet{sheet.Index}";
                var isWaiting = !used.Contains(expected)
                    && File.Modules.Any(module => module.Type == vbext_ComponentType.vbext_ct_Document && IsSame(module.Name, expected));
                sheet.CodeName = isWaiting
                    ? expected
                    : Enumerable.Range(sheet.Index, int.MaxValue - sheet.Index).Select(number => $"Sheet{number}").First(item => !used.Contains(item) && !IsUsed(item));
                used.Add(sheet.CodeName);
            }

            AddDocument(sheet.CodeName, SheetClass);
        }
    }

    private void AddDocument(string name, string baseClass)
    {
        if (!File.Modules.Any(module => IsSame(module.Name, name)))
        {
            File.Add(VbaModule.Create(vbext_ComponentType.vbext_ct_Document, name, baseClass));
            if (_workbook.Part.VbaProjectPart is not null)
            {
                // Code names of sheets and modules in the file must match.
                MarkChanged();
            }
        }
    }

    [GeneratedRegex(@"^\p{L}[\p{L}\p{N}_]{0,30}$")]
    private static partial Regex NamePattern();
}

/// <summary>Modules of a macro project.</summary>
public sealed class VBComponents : VbaNamedCollection<VBComponent>
{
    private readonly VBProject _project;

    internal VBComponents(VBProject project) => _project = project;

    private protected override IReadOnlyList<VBComponent> Items => _project.File.Modules.Select(module => new VBComponent(_project, module)).ToList();

    /// <summary>Adds an empty module.</summary>
    /// <param name="ComponentType">A standard module or a class module.</param>
    public VBComponent Add(vbext_ComponentType ComponentType)
    {
        var prefix = ComponentType switch
        {
            vbext_ComponentType.vbext_ct_StdModule => "Module",
            vbext_ComponentType.vbext_ct_ClassModule => "Class",
            _ => throw new NotSupportedException("Only standard modules and class modules can be added."),
        };
        return Add(VbaModule.Create(ComponentType, _project.NextName(prefix)));
    }

    /// <summary>Adds a module from a .bas or .cls file. When its name is already used, a number is added.</summary>
    /// <param name="Filename">Path of a file exported from the Visual Basic Editor, or a text file in UTF-8.</param>
    public VBComponent Import(string Filename)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(Filename);
        if (Path.GetExtension(Filename).Equals(".frm", StringComparison.OrdinalIgnoreCase))
        {
            throw new NotSupportedException("Forms cannot be imported.");
        }

        var (module, name) = VbaModule.Parse(ReadText(Filename));
        name ??= Path.GetFileNameWithoutExtension(Filename);
        if (this.Any(component => component.Name.Equals(name, StringComparison.OrdinalIgnoreCase)))
        {
            name = _project.NextName(name[..Math.Min(name.Length, 28)]);
        }

        _project.CheckName(name);
        module.Rename(name);
        return Add(module);
    }

    /// <summary>Removes a module. Modules of the workbook and of sheets cannot be removed.</summary>
    /// <param name="VBComponent">The module.</param>
    public void Remove(VBComponent VBComponent)
    {
        ArgumentNullException.ThrowIfNull(VBComponent);
        if (VBComponent.Type == vbext_ComponentType.vbext_ct_Document)
        {
            throw new InvalidOperationException($"'{VBComponent.Name}' belongs to the workbook or to a sheet and cannot be removed.");
        }

        if (!_project.File.Modules.Contains(VBComponent.Module))
        {
            throw new ArgumentException($"The module '{VBComponent.Name}' is not in this project.");
        }

        _project.File.Remove(VBComponent.Module);
        _project.MarkChanged();
    }

    private protected override string NameOf(VBComponent item) => item.Name;

    /// <summary>The editor writes files in the code page of the system, while most other programs use UTF-8.</summary>
    private string ReadText(string filename)
    {
        var data = File.ReadAllBytes(filename);
        try
        {
            using var reader = new StreamReader(new MemoryStream(data), new UTF8Encoding(false, throwOnInvalidBytes: true));
            return reader.ReadToEnd();
        }
        catch (DecoderFallbackException)
        {
            return _project.File.Encoding.GetString(data);
        }
    }

    private VBComponent Add(VbaModule module)
    {
        _project.File.Add(module);
        _project.MarkChanged();
        return new VBComponent(_project, module);
    }
}

/// <summary>A module of a macro project.</summary>
public sealed class VBComponent
{
    private readonly VBProject _project;

    internal VBComponent(VBProject project, VbaModule module)
    {
        _project = project;
        Module = module;
    }

    /// <summary>Name of the module. For a sheet it is its code name.</summary>
    public string Name
    {
        get => Module.Name;
        set
        {
            if (value != Name)
            {
                _project.Rename(Module, value);
            }
        }
    }

    /// <summary>Kind of the module.</summary>
    public vbext_ComponentType Type => Module.Type;

    /// <summary>Code of the module.</summary>
    public CodeModule CodeModule => new(_project, Module);

    internal VbaModule Module { get; }

    /// <summary>Writes the module to a file that the Visual Basic Editor can import, replacing an existing one.</summary>
    /// <param name="Filename">Path of the file, usually .bas or .cls.</param>
    public void Export(string Filename)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(Filename);
        if (Type == vbext_ComponentType.vbext_ct_MSForm)
        {
            throw new NotSupportedException("Forms cannot be exported.");
        }

        var text = Module.ToFile();
        File.WriteAllBytes(Filename, _project.File.EncodingFor(text).GetBytes(text));
    }
}
