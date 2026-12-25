using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using EasyWorkbook.Encryption;
using EasyWorkbook.Storage;
using S = DocumentFormat.OpenXml.Spreadsheet;

namespace EasyWorkbook;

/// <summary>An open workbook. Changes stay in memory until it is saved.</summary>
public sealed partial class Workbook : IDisposable
{
    /// <summary>Days between the 1900 and 1904 date systems.</summary>
    private const int Date1904Offset = 1462;

    /// <summary>The date stored as 0. Values that hold only a time have it, as in VBA.</summary>
    private static readonly DateTime DayZero = new(1899, 12, 30);

    private static readonly Dictionary<XlFileFormat, (string Extension, SpreadsheetDocumentType Type)> Formats = new()
    {
        [XlFileFormat.xlOpenXMLWorkbook] = (".xlsx", SpreadsheetDocumentType.Workbook),
        [XlFileFormat.xlOpenXMLWorkbookMacroEnabled] = (".xlsm", SpreadsheetDocumentType.MacroEnabledWorkbook),
        [XlFileFormat.xlOpenXMLTemplate] = (".xltx", SpreadsheetDocumentType.Template),
        [XlFileFormat.xlOpenXMLTemplateMacroEnabled] = (".xltm", SpreadsheetDocumentType.MacroEnabledTemplate),
    };

    private readonly SpreadsheetDocument _package;
    private readonly string _defaultName;
    private VBProject? _macros;
    private bool _isClosed;

    internal Workbook(Application application, SpreadsheetDocument package, string defaultName, string? path = null, bool readOnly = false, string? password = null)
    {
        Application = application;
        _package = package;
        _defaultName = defaultName;
        FileFormat = Formats.Where(pair => pair.Value.Type == package.DocumentType).Select(pair => (XlFileFormat?)pair.Key).FirstOrDefault()
            ?? throw new InvalidDataException("Only regular workbooks and templates are supported.");
        Part = package.WorkbookPart ?? throw new InvalidDataException("The file does not contain a workbook.");
        DocumentProperties.Normalize(package);
        StyleRegistry = new StyleRegistry(Part);
        Styles = new Styles(StyleRegistry);
        SharedStrings = Storage.SharedStrings.Read(Part);
        FilePath = path;
        ReadOnly = readOnly;
        _password = password;
        Worksheets = new Sheets(this);
        Names = new Names(this, sheet: null);
    }

    /// <summary>The application that holds this workbook.</summary>
    public Application Application { get; }

    /// <summary>File name with extension, or a temporary name such as Book1 before the first save.</summary>
    public string Name => FilePath is null ? _defaultName : System.IO.Path.GetFileName(FilePath);

    /// <summary>Full path of the file, or the temporary name before the first save.</summary>
    public string FullName => FilePath ?? _defaultName;

    /// <summary>Folder of the file, or an empty string before the first save.</summary>
    public string Path => System.IO.Path.GetDirectoryName(FilePath) ?? string.Empty;

    /// <summary>True when the workbook was opened as read-only.</summary>
    public bool ReadOnly { get; }

    /// <summary>False when there are unsaved changes.</summary>
    public bool Saved { get; set; } = true;

    /// <summary>Worksheets in tab order.</summary>
    public Sheets Worksheets { get; }

    /// <summary>The same collection as <see cref="Worksheets"/>. Chart sheets are kept in the file but not listed.</summary>
    public Sheets Sheets => Worksheets;

    /// <summary>Defined names, including names that belong to a single worksheet.</summary>
    public Names Names { get; }

    /// <summary>Cell styles.</summary>
    public Styles Styles { get; }

    /// <summary>True when the workbook has macros.</summary>
    public bool HasVBProject => Part.VbaProjectPart is not null || _macros is { IsChanged: true };

    /// <summary>Code of macros. In a workbook without macros, a project is created with the first change.</summary>
    /// <exception cref="InvalidDataException">The project is damaged.</exception>
    public VBProject VBProject => _macros ??= new VBProject(this);

    /// <summary>Sources of pivot tables.</summary>
    public PivotCaches PivotCaches => new(this);

    /// <summary>Title, author and other properties of the file, for example <c>BuiltinDocumentProperties["Company"].Value</c>.</summary>
    public DocumentProperties BuiltinDocumentProperties => new(this, _package);

    /// <summary>Title of the file.</summary>
    public string Title
    {
        get => (string)BuiltinDocumentProperties[nameof(Title)].Value!;
        set => BuiltinDocumentProperties[nameof(Title)].Value = value;
    }

    /// <summary>Author of the file.</summary>
    public string Author
    {
        get => (string)BuiltinDocumentProperties[nameof(Author)].Value!;
        set => BuiltinDocumentProperties[nameof(Author)].Value = value;
    }

    /// <summary>The worksheet shown when the file is opened.</summary>
    public Worksheet ActiveSheet => Worksheets.Active;

    /// <summary>True when the workbook counts dates from 1904, as old Mac versions did.</summary>
    public bool Date1904 => Document.WorkbookProperties?.Date1904?.Value ?? false;

    /// <summary>Format in which the workbook is saved.</summary>
    public XlFileFormat FileFormat { get; private set; }

    internal string? FilePath { get; private set; }

    internal WorkbookPart Part { get; }

    internal S.Workbook Document => Part.Workbook!;

    internal StyleRegistry StyleRegistry { get; }

    internal IReadOnlyList<object> SharedStrings { get; }

    /// <summary>Set when a pivot table was deleted or a cache was created, so that caches are cleaned before saving.</summary>
    internal bool HasUnusedPivotCaches { get; set; }

    internal bool IsCalculationPending { get; private set; }

    /// <summary>Makes this the active workbook.</summary>
    public void Activate() => Application.ActiveWorkbook = this;

    /// <summary>Saves the workbook to the file it was opened from.</summary>
    public void Save()
    {
        if (ReadOnly)
        {
            throw new InvalidOperationException("The workbook was opened as read-only. Use SaveAs.");
        }

        if (FilePath is null)
        {
            throw new InvalidOperationException("The workbook has no file yet. Use SaveAs.");
        }

        WriteFile(FilePath, _password);
        Saved = true;
    }

    /// <summary>Saves the workbook to a file, replacing an existing one, and keeps working on that file.</summary>
    /// <param name="Filename">Path of the file. Without an extension, the one of the format is added.</param>
    /// <param name="FileFormat">Format; when omitted, it follows from the extension.</param>
    /// <param name="Password">Encrypts the file. When omitted, the current password stays; an empty text removes it.</param>
    /// <remarks>Saving as .xlsx or .xltx removes macros.</remarks>
    public void SaveAs(string Filename, XlFileFormat? FileFormat = null, string? Password = null)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(Filename);
        var (path, format) = ResolveTarget(Filename, FileFormat);
        var password = Password is null ? _password : ToPassword(Password);
        ChangeFormat(format);
        WriteFile(path, password);
        FilePath = path;
        _password = password;
        Saved = true;
    }

    /// <summary>Writes the workbook to a stream.</summary>
    /// <param name="stream">Writable stream. It is left open.</param>
    /// <param name="FileFormat">Format; when omitted, the current one stays.</param>
    /// <param name="Password">Encrypts the stream; an empty text leaves it without encryption. When omitted, the password of
    /// the workbook is used. The workbook itself keeps its password.</param>
    /// <remarks>Saving as .xlsx or .xltx removes macros.</remarks>
    public void SaveAs(Stream stream, XlFileFormat? FileFormat = null, string? Password = null)
    {
        ArgumentNullException.ThrowIfNull(stream);
        var password = Password is null ? _password : ToPassword(Password);
        if (FileFormat is { } format)
        {
            ChangeFormat(format);
        }

        Write(stream, password);
        Saved = true;
    }

    /// <summary>Writes a copy to a file without changing the name or state of this workbook.</summary>
    /// <param name="Filename">Path of the copy.</param>
    public void SaveCopyAs(string Filename)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(Filename);
        WriteFile(System.IO.Path.GetFullPath(Filename), _password);
    }

    /// <summary>Closes the workbook.</summary>
    /// <param name="SaveChanges">When true, saves the workbook first. By default changes are discarded.</param>
    public void Close(bool SaveChanges = false)
    {
        if (_isClosed)
        {
            return;
        }

        if (SaveChanges)
        {
            Save();
        }

        _isClosed = true;
        Application.Workbooks.Remove(this);
        _package.Dispose();
    }

    /// <inheritdoc />
    public void Dispose() => Close();

    /// <summary>Records a change of cell contents.</summary>
    internal void MarkChanged()
    {
        Saved = false;
        IsCalculationPending = true;
    }

    internal DateTime? ToDate(double serial)
    {
        var value = Date1904 ? serial + Date1904Offset : serial;
        return value is >= 0 and < 2958466 ? DateTime.FromOADate(value) : null;
    }

    /// <exception cref="ArgumentException">Excel cannot show the date, because it is before the first day it knows.</exception>
    internal double ToSerial(DateTime date)
    {
        var serial = date < DayZero ? -1 : date.ToOADate() - (Date1904 ? Date1904Offset : 0);
        return serial >= 0
            ? serial
            : throw new ArgumentException($"Excel does not support dates before {(Date1904 ? 1904 : 1900)}: {date:yyyy-MM-dd}. Use null for an empty cell.");
    }

    private static (string Path, XlFileFormat Format) ResolveTarget(string filename, XlFileFormat? format)
    {
        var path = System.IO.Path.GetFullPath(filename);
        var extension = System.IO.Path.GetExtension(path);
        if (extension.Length == 0)
        {
            var chosen = format ?? XlFileFormat.xlOpenXMLWorkbook;
            return (path + Formats[chosen].Extension, chosen);
        }

        var byExtension = Formats.Where(pair => pair.Value.Extension.Equals(extension, StringComparison.OrdinalIgnoreCase))
            .Select(pair => (XlFileFormat?)pair.Key)
            .FirstOrDefault();
        if (byExtension is null || (format is not null && format != byExtension))
        {
            throw new ArgumentException(format is null
                ? $"The extension '{extension}' is not supported. Use .xlsx, .xlsm, .xltx or .xltm."
                : $"The extension '{extension}' does not match the format {format}.");
        }

        return (path, byExtension.Value);
    }

    private static bool AllowsMacros(XlFileFormat format) =>
        format is XlFileFormat.xlOpenXMLWorkbookMacroEnabled or XlFileFormat.xlOpenXMLTemplateMacroEnabled;

    private void ChangeFormat(XlFileFormat format)
    {
        if (!Formats.ContainsKey(format))
        {
            throw new ArgumentOutOfRangeException(nameof(format));
        }

        if (!AllowsMacros(format))
        {
            _macros = null;
            if (Part.VbaProjectPart is { } macros)
            {
                Part.DeletePart(macros);
            }
        }

        FileFormat = format;
    }

    private void WriteFile(string path, string? password)
    {
        if (System.IO.Path.GetDirectoryName(path) is { } folder && !Directory.Exists(folder))
        {
            throw new DirectoryNotFoundException($"The folder '{folder}' does not exist.");
        }

        // Written next to the target and moved, so a failed save never damages the existing file.
        var temporary = path + "." + Guid.NewGuid().ToString("N") + ".tmp";
        try
        {
            using (var file = new FileStream(temporary, FileMode.CreateNew, FileAccess.ReadWrite))
            {
                Write(file, password);
            }

            File.Move(temporary, path, overwrite: true);
        }
        finally
        {
            File.Delete(temporary);
        }
    }

    private void Write(Stream target, string? password)
    {
        ObjectDisposedException.ThrowIf(_isClosed, this);
        if (HasVBProject && !AllowsMacros(FileFormat))
        {
            throw new InvalidOperationException("A workbook with macros must be saved as .xlsm or .xltm. Use SaveAs with such a name or format.");
        }

        _macros?.Save();
        if (HasUnusedPivotCaches)
        {
            PivotCaches.RemoveUnused();
            HasUnusedPivotCaches = false;
        }

        var strings = new SharedStringWriter();
        var hasFormulas = false;
        foreach (var sheet in Worksheets)
        {
            hasFormulas |= sheet.Write(strings);
        }

        strings.Save(Part);
        if (IsCalculationPending)
        {
            if (Part.CalculationChainPart is { } chain)
            {
                Part.DeletePart(chain);
            }

            if (hasFormulas)
            {
                (Document.CalculationProperties ??= new S.CalculationProperties()).FullCalculationOnLoad = true;
            }
        }

        using var buffer = new MemoryStream();
        using (var copy = _package.Clone(buffer, isEditable: true))
        {
            DocumentProperties.Copy(_package, copy);

            // Changing the type replaces the workbook part, so it is done on the copy.
            var type = Formats[FileFormat].Type;
            if (copy.DocumentType != type)
            {
                copy.ChangeDocumentType(type);
            }
        }

        if (password is not null)
        {
            EncryptedFile.Encrypt(buffer, password, target);
            return;
        }

        buffer.Position = 0;
        buffer.CopyTo(target);
    }
}
