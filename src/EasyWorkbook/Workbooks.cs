using System.IO.Compression;
using System.Xml;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using EasyWorkbook.Encryption;
using EasyWorkbook.Storage;
using S = DocumentFormat.OpenXml.Spreadsheet;

namespace EasyWorkbook;

/// <summary>Open workbooks of an <see cref="Application"/>.</summary>
public sealed class Workbooks : VbaNamedCollection<Workbook>
{
    /// <summary>Files that unpack to more than this are rejected as damaged or malicious.</summary>
    private const long MaxUnpackedSize = 2L * 1024 * 1024 * 1024;

    /// <summary>The deflate algorithm cannot compress more than this, so small files need no measuring.</summary>
    private const long MaxCompressionRatio = 1032;

    private readonly Application _application;
    private readonly List<Workbook> _items = [];
    private int _created;

    internal Workbooks(Application application) => _application = application;

    private protected override IReadOnlyList<Workbook> Items => _items;

    /// <summary>Creates a workbook with one empty worksheet.</summary>
    public Workbook Add()
    {
        var workbook = CreateEmpty();
        workbook.Worksheets.Append("Sheet1");
        return workbook;
    }

    /// <summary>Opens a file. The file is read into memory and not locked.</summary>
    /// <param name="Filename">Path of an .xlsx, .xlsm, .xltx or .xltm file.</param>
    /// <param name="ReadOnly">When true, <see cref="Workbook.Save"/> is not allowed.</param>
    /// <param name="Password">Password of an encrypted file. It is kept when the workbook is saved.</param>
    /// <exception cref="UnauthorizedAccessException">The file is encrypted and the password is missing or wrong.</exception>
    public Workbook Open(string Filename, bool ReadOnly = false, string? Password = null)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(Filename);
        var path = Path.GetFullPath(Filename);
        using var file = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite);
        return Open(file, path, ReadOnly, Password);
    }

    /// <summary>Opens a workbook from a stream. The stream is copied and can be closed afterwards.</summary>
    /// <param name="stream">Readable stream with the file contents.</param>
    /// <param name="Password">Password of an encrypted file. It is kept when the workbook is saved.</param>
    /// <exception cref="UnauthorizedAccessException">The file is encrypted and the password is missing or wrong.</exception>
    public Workbook Open(Stream stream, string? Password = null)
    {
        ArgumentNullException.ThrowIfNull(stream);
        return Open(stream, path: null, readOnly: false, Password);
    }

    /// <summary>Closes all workbooks without saving them.</summary>
    public void Close()
    {
        foreach (var workbook in this)
        {
            workbook.Close();
        }
    }

    internal Workbook CreateEmpty()
    {
        var memory = new MemoryStream();
        var document = SpreadsheetDocument.Create(memory, SpreadsheetDocumentType.Workbook);
        var part = document.AddWorkbookPart();
        part.Workbook = new S.Workbook(new S.BookViews(new S.WorkbookView()), new S.Sheets());
        part.AddNewPart<ThemePart>().Theme = DefaultTheme.Create();
        return Register(new Workbook(_application, document, $"Book{++_created}"));
    }

    internal void Remove(Workbook workbook)
    {
        _items.Remove(workbook);
        if (_application.ActiveWorkbook == workbook)
        {
            _application.ActiveWorkbook = _items.LastOrDefault();
        }
    }

    private protected override string NameOf(Workbook item) => item.Name;

    private Workbook Open(Stream source, string? path, bool readOnly, string? password)
    {
        var memory = new MemoryStream();
        source.CopyTo(memory);
        password = EncryptedFile.IsEncrypted(memory) ? EncryptedFile.Decrypt(ref memory, password) : null;
        SpreadsheetDocument? document = null;
        try
        {
            CheckUnpackedSize(memory);
            memory.Position = 0;
            document = SpreadsheetDocument.Open(memory, isEditable: true);
            return Register(new Workbook(_application, document, $"Book{++_created}", path, readOnly, password));
        }
        catch (Exception exception) when (exception is InvalidDataException or FileFormatException or OpenXmlPackageException or XmlException)
        {
            document?.Dispose();
            throw new InvalidDataException(
                "The file is damaged or is not in the .xlsx or .xlsm format. The .xls and .xlsb formats are not supported.",
                exception);
        }
    }

    private Workbook Register(Workbook workbook)
    {
        _items.Add(workbook);
        _application.ActiveWorkbook = workbook;
        return workbook;
    }

    private static void CheckUnpackedSize(MemoryStream file)
    {
        file.Position = 0;
        using var archive = new ZipArchive(file, ZipArchiveMode.Read, leaveOpen: true);
        if (file.Length * MaxCompressionRatio > MaxUnpackedSize && UnpackedSize(archive) > MaxUnpackedSize)
        {
            throw new InvalidOperationException("The file unpacks to more than 2 GB and was not opened.");
        }
    }

    /// <summary>Unpacks the entries to measure them, because sizes declared in the file can be false.</summary>
    private static long UnpackedSize(ZipArchive archive)
    {
        var buffer = new byte[81_920];
        var total = 0L;
        foreach (var entry in archive.Entries)
        {
            using var stream = entry.Open();
            int read;
            while (total <= MaxUnpackedSize && (read = stream.Read(buffer)) > 0)
            {
                total += read;
            }
        }

        return total;
    }
}
