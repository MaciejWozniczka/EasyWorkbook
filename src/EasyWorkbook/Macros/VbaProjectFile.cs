using System.Buffers.Binary;
using System.Globalization;
using System.Text;
using OpenMcdf;

namespace EasyWorkbook.Macros;

/// <summary>
/// A macro project stored in vbaProject.bin (MS-OVBA). Only the source is written: without compiled code Office compiles the
/// project again when it opens the file.
/// </summary>
internal sealed class VbaProjectFile
{
    private const string CodeStorage = "VBA";
    private const string DirectoryStream = "dir";
    private const string VersionStream = "_VBA_PROJECT";
    private const string DescriptionStream = "PROJECT";
    private const string NamesStream = "PROJECTwm";

    /// <summary>Tells Office that there is no compiled code.</summary>
    private static readonly byte[] NoCompiledCode = [0xCC, 0x61, 0xFF, 0xFF, 0x00, 0x00, 0x00];

    /// <summary>Code pages tried when the text does not fit the one of the project; central European first.</summary>
    private static readonly int[] CodePages = [1250, 1252, 1251, 1253, 1254, 1257];

    private readonly byte[]? _original;
    private readonly List<VbaRecord> _records;
    private readonly VbaDescription _description;
    private readonly List<VbaModule> _modules;
    private Encoding _encoding;

    private VbaProjectFile(byte[]? original, List<VbaRecord> records, VbaDescription description, List<VbaModule> modules, Encoding encoding)
    {
        _original = original;
        _records = records;
        _description = description;
        _modules = modules;
        _encoding = encoding;
    }

    public IReadOnlyList<VbaModule> Modules => _modules;

    public Encoding Encoding => _encoding;

    public bool IsLocked => _description.IsLocked;

    public string Name
    {
        get => _encoding.GetString(_records.Find(record => record.Id == VbaRecord.ProjectName)?.Data ?? []);
        set
        {
            var index = _records.FindIndex(record => record.Id == VbaRecord.ProjectName);
            _description.SetName(value);
            _records[index] = new VbaRecord(VbaRecord.ProjectName, _encoding.GetBytes(value));
        }
    }

    public static VbaProjectFile Create()
    {
        var codePage = CultureInfo.CurrentCulture.TextInfo.ANSICodePage;
        var encoding = GetEncoding(CodePages.Contains(codePage) ? codePage : 1252);
        List<VbaRecord> records =
        [
            VbaRecord.Number(0x01, 3), // 64-bit Windows
            VbaRecord.Number(0x02, 0x409), // language
            VbaRecord.Number(0x14, 0x409), // language of calls
            VbaRecord.ShortNumber(VbaRecord.CodePage, encoding.CodePage),
            new(VbaRecord.ProjectName, encoding.GetBytes("VBAProject")),
            new(0x05, []), // description
            new(0x40, []), // description in Unicode
            new(0x06, []), // help file
            new(0x3D, []), // help file, repeated
            VbaRecord.Number(0x07, 0), // help topic
            VbaRecord.Number(0x08, 0), // flags
            new(0x09, [1, 0, 0, 0, 1, 0]), // version
            new(0x0C, []), // constants
            new(0x3C, []), // constants in Unicode
            .. Reference("stdole", @"*\G{00020430-0000-0000-C000-000000000046}#2.0#0#C:\Windows\System32\stdole2.tlb#OLE Automation"),
            .. Reference("Office", @"*\G{2DF8D04C-5BFA-101B-BDE5-00AA0044DE52}#2.0#0#C:\Program Files\Common Files\Microsoft Shared\OFFICE16\MSO.DLL#Microsoft Office 16.0 Object Library"),
        ];
        return new VbaProjectFile(original: null, records, VbaDescription.Create(), [], encoding);
    }

    /// <exception cref="InvalidDataException">The project is damaged.</exception>
    public static VbaProjectFile Read(byte[] file)
    {
        try
        {
            using var stream = new MemoryStream(file, writable: false);
            using var root = RootStorage.Open(stream);
            var code = root.OpenStorage(CodeStorage);
            var records = VbaRecord.ReadAll(VbaCompressor.Decompress(ReadStream(code, DirectoryStream)));
            var encoding = GetEncoding(records.Find(record => record.Id == VbaRecord.CodePage) is { Data.Length: 2 } page
                ? BinaryPrimitives.ReadUInt16LittleEndian(page.Data)
                : 1252);
            var description = VbaDescription.Parse(encoding.GetString(ReadStream(root, DescriptionStream)));
            var modulesStart = records.FindIndex(record => record.Id == VbaRecord.ModuleCount);
            if (modulesStart < 0)
            {
                throw new InvalidDataException("The macro project has no list of modules.");
            }

            var modules = new List<VbaModule>();
            var current = new List<VbaRecord>();
            foreach (var record in records.Skip(modulesStart).Where(record => record.Id is not (VbaRecord.ModuleCount or VbaRecord.Cookie or VbaRecord.End)))
            {
                current.Add(record);
                if (record.Id == VbaRecord.ModuleEnd)
                {
                    modules.Add(ReadModule(code, current, description, encoding));
                    current = [];
                }
            }

            return new VbaProjectFile(file, records[..modulesStart], description, modules, encoding);
        }
        catch (Exception exception) when (exception is IOException or FormatException or ArgumentException or KeyNotFoundException
            or InvalidOperationException or NotSupportedException)
        {
            throw new InvalidDataException("The macro project is damaged.", exception);
        }
    }

    public void Add(VbaModule module)
    {
        _modules.Add(module);
        _description.Add(module);
    }

    public void Remove(VbaModule module)
    {
        _modules.Remove(module);
        _description.Remove(module.Name);
    }

    public void Rename(VbaModule module, string name)
    {
        _description.Rename(module.Name, name);
        module.Rename(name);
    }

    /// <summary>Returns the code page of the project, or another one when the text needs it.</summary>
    /// <exception cref="InvalidOperationException">No code page has all characters of the text.</exception>
    public Encoding EncodingFor(string text) => Array.Find([_encoding, .. CodePages.Select(GetEncoding)], candidate => CanEncode(candidate, text))
        ?? throw new InvalidOperationException(
            "The code contains characters that VBA cannot store, because they are not in one Windows code page. Use ChrW in the code instead.");

    public byte[] Write()
    {
        ChooseEncoding();
        using var result = new MemoryStream();
        using (var root = RootStorage.Create(result, flags: StorageModeFlags.LeaveOpen))
        {
            CopyOtherEntries(root);
            var code = root.CreateStorage(CodeStorage);
            foreach (var module in _modules)
            {
                WriteStream(code, module.Name, VbaCompressor.Compress(_encoding.GetBytes(module.Source)));
            }

            WriteStream(code, VersionStream, NoCompiledCode);
            WriteStream(code, DirectoryStream, VbaCompressor.Compress(WriteDirectory()));
            WriteStream(root, NamesStream, WriteNames());
            WriteStream(root, DescriptionStream, _encoding.GetBytes(_description.ToString()));
        }

        return result.ToArray();
    }

    private static VbaRecord[] Reference(string name, string library)
    {
        using var data = new MemoryStream();
        using var writer = new BinaryWriter(data);
        writer.Write(library.Length);
        writer.Write(Encoding.ASCII.GetBytes(library));
        writer.Write(new byte[6]); // reserved
        return [new(0x16, Encoding.ASCII.GetBytes(name)), new(0x3E, Encoding.Unicode.GetBytes(name)), new(0x0D, data.ToArray())];
    }

    /// <summary>An encoding that reports characters it does not have instead of replacing them with question marks.</summary>
    private static Encoding GetEncoding(int codePage) =>
        CodePagesEncodingProvider.Instance.GetEncoding(codePage, EncoderFallback.ExceptionFallback, DecoderFallback.ReplacementFallback)
        ?? Encoding.GetEncoding(codePage, EncoderFallback.ExceptionFallback, DecoderFallback.ReplacementFallback);

    private static VbaModule ReadModule(OpenMcdf.Storage code, List<VbaRecord> records, VbaDescription description, Encoding encoding)
    {
        var name = NameIn(VbaRecord.ModuleNameUnicode, VbaRecord.ModuleName);
        var stream = ReadStream(code, NameIn(VbaRecord.ModuleStreamNameUnicode, VbaRecord.ModuleStreamName));
        var offset = records.Find(record => record.Id == VbaRecord.ModuleSourceOffset) is { Data.Length: 4 } position
            ? BinaryPrimitives.ReadUInt32LittleEndian(position.Data)
            : 0;
        if (offset > stream.Length)
        {
            throw new InvalidDataException($"The module '{name}' is damaged.");
        }

        var source = encoding.GetString(VbaCompressor.Decompress(stream.AsSpan((int)offset)));
        return new VbaModule(description.TypeOf(name), name, records, source);

        string NameIn(ushort unicode, ushort ansi) =>
            records.Find(record => record.Id == unicode) is { Data.Length: > 0 } wide ? Encoding.Unicode.GetString(wide.Data)
            : records.Find(record => record.Id == ansi) is { Data.Length: > 0 } narrow ? encoding.GetString(narrow.Data)
            : throw new InvalidDataException("A module of the macro project has no name.");
    }

    private static byte[] ReadStream(OpenMcdf.Storage storage, string name)
    {
        using var stream = storage.OpenStream(name);
        using var result = new MemoryStream();
        stream.CopyTo(result);
        return result.ToArray();
    }

    private static void WriteStream(OpenMcdf.Storage storage, string name, byte[] data)
    {
        using var stream = storage.CreateStream(name);
        stream.Write(data);
    }

    /// <summary>Copies forms, which have their own storages, and anything else that is not written here.</summary>
    private void CopyOtherEntries(RootStorage target)
    {
        if (_original is null)
        {
            return;
        }

        using var stream = new MemoryStream(_original, writable: false);
        using var root = RootStorage.Open(stream);
        foreach (var entry in root.EnumerateEntries().Where(entry => entry.Name is not (CodeStorage or DescriptionStream or NamesStream)))
        {
            if (entry.Type == EntryType.Stream)
            {
                WriteStream(target, entry.Name, ReadStream(root, entry.Name));
                continue;
            }

            // The storage of a form has the name of its module and is not needed after the module is removed.
            if (_description.TypeOf(entry.Name) == vbext_ComponentType.vbext_ct_MSForm)
            {
                var copy = target.CreateStorage(entry.Name);
                copy.CLSID = entry.CLSID;
                root.OpenStorage(entry.Name).CopyTo(copy);
            }
        }
    }

    private byte[] WriteDirectory()
    {
        using var result = new MemoryStream();
        using var writer = new BinaryWriter(result);
        List<VbaRecord> records =
        [
            .. _records,
            VbaRecord.ShortNumber(VbaRecord.ModuleCount, _modules.Count),
            VbaRecord.ShortNumber(VbaRecord.Cookie, 0xFFFF),
            .. _modules.SelectMany(module => module.Records.Select(record => record.Id switch
            {
                VbaRecord.ModuleName or VbaRecord.ModuleStreamName => new VbaRecord(record.Id, _encoding.GetBytes(module.Name)),
                VbaRecord.ModuleNameUnicode or VbaRecord.ModuleStreamNameUnicode => new VbaRecord(record.Id, Encoding.Unicode.GetBytes(module.Name)),
                VbaRecord.ModuleSourceOffset => VbaRecord.Number(record.Id, 0),
                _ => record,
            })),
            new(VbaRecord.End, []),
        ];
        records.ForEach(record => record.Write(writer));
        return result.ToArray();
    }

    /// <summary>Pairs of names in the code page of the project and in Unicode.</summary>
    private byte[] WriteNames()
    {
        using var result = new MemoryStream();
        foreach (var module in _modules)
        {
            result.Write([.. _encoding.GetBytes(module.Name), 0, .. Encoding.Unicode.GetBytes(module.Name), 0, 0]);
        }

        result.Write([0, 0]);
        return result.ToArray();
    }

    /// <summary>
    /// Code is stored in the code page of the project. When it does not fit, another one is chosen, but only if other texts
    /// of the project are the same in every code page.
    /// </summary>
    private void ChooseEncoding()
    {
        var text = _description + string.Concat(_modules.Select(module => module.Name + module.Source));
        var canChange = _records.TrueForAll(HasOnlyAscii);
        var encoding = EncodingFor(text);
        if (encoding.CodePage != _encoding.CodePage && !canChange)
        {
            throw new InvalidOperationException($"The code contains characters that are not in the code page {_encoding.CodePage} of the project. Use ChrW in the code instead.");
        }

        _encoding = encoding;
        var index = _records.FindIndex(record => record.Id == VbaRecord.CodePage);
        if (index >= 0)
        {
            _records[index] = VbaRecord.ShortNumber(VbaRecord.CodePage, _encoding.CodePage);
        }
    }

    private static bool HasOnlyAscii(VbaRecord record) => record.Id switch
    {
        // Names, descriptions, the help file and constants.
        >= 0x04 and <= 0x06 or 0x0C or 0x16 => Ascii.IsValid(record.Data),

        // A reference to a library, which starts with the length of its text.
        0x0D => Ascii.IsValid(record.Data.AsSpan(Math.Min(sizeof(int), record.Data.Length))),

        // Other references are not taken apart.
        0x0E or 0x2F or 0x30 or 0x33 => false,
        _ => true,
    };

    private static bool CanEncode(Encoding encoding, string text)
    {
        try
        {
            return encoding.GetByteCount(text) >= 0;
        }
        catch (EncoderFallbackException)
        {
            return false;
        }
    }
}
