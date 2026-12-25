using System.Xml;
using DocumentFormat.OpenXml.ExtendedProperties;
using DocumentFormat.OpenXml.Packaging;
using EasyWorkbook.Storage;

namespace EasyWorkbook;

/// <summary>Properties of a file shown by Windows and Excel, such as its title and author.</summary>
public sealed class DocumentProperties : VbaNamedCollection<DocumentProperty>
{
    /// <summary>LibreOffice links the properties with this type, which other programs do not recognize.</summary>
    private const string LibreOfficeType = "http://schemas.openxmlformats.org/officedocument/2006/relationships/metadata/core-properties";

    private readonly IReadOnlyList<DocumentProperty> _items;

    internal DocumentProperties(Workbook workbook, SpreadsheetDocument package)
    {
        var core = package.PackageProperties;
        _items =
        [
            Text("Title", () => core.Title, value => core.Title = value),
            Text("Subject", () => core.Subject, value => core.Subject = value),
            Text("Author", () => core.Creator, value => core.Creator = value),
            Text("Keywords", () => core.Keywords, value => core.Keywords = value),
            Text("Comments", () => core.Description, value => core.Description = value),
            Text("Last Author", () => core.LastModifiedBy, value => core.LastModifiedBy = value),
            Date("Creation Date", () => core.Created, value => core.Created = value),
            Date("Last Save Time", () => core.Modified, value => core.Modified = value),
            Text("Category", () => core.Category, value => core.Category = value),
            Text("Manager", () => Extended()?.Manager?.Text, value => Edit().SetChild(value is null ? null : new Manager(value))),
            Text("Company", () => Extended()?.Company?.Text, value => Edit().SetChild(value is null ? null : new Company(value))),
        ];

        Properties? Extended() => package.ExtendedFilePropertiesPart?.Properties;

        Properties Edit() => (package.ExtendedFilePropertiesPart ?? package.AddExtendedFilePropertiesPart()).Properties ??= new Properties();

        DocumentProperty Text(string name, Func<string?> read, Action<string?> write) => new(
            workbook, name, () => read() ?? string.Empty, value => write(value switch
            {
                null or "" => null,
                string text => text,
                _ => throw new ArgumentException($"{name} must be a text."),
            }));

        DocumentProperty Date(string name, Func<DateTime?> read, Action<DateTime?> write) => new(
            workbook, name, () => read()?.ToLocalTime(), value => write(value switch
            {
                null => null,
                DateTime date => date.ToUniversalTime(),
                _ => throw new ArgumentException($"{name} must be a date."),
            }));
    }

    /// <summary>Gives properties written by LibreOffice their usual link, so that they are read and never stored twice.</summary>
    internal static void Normalize(SpreadsheetDocument package)
    {
        if (package.CoreFilePropertiesPart is null
            && package.Parts.Select(pair => pair.OpenXmlPart).FirstOrDefault(part => part.RelationshipType == LibreOfficeType) is { } properties)
        {
            using (var stream = properties.GetStream(FileMode.Open, FileAccess.Read))
            {
                package.AddCoreFilePropertiesPart().FeedData(stream);
            }

            package.DeletePart(properties);
        }
    }

    /// <summary>The SDK does not clone these properties with the package, unless they were in the file from the beginning.</summary>
    internal static void Copy(SpreadsheetDocument from, SpreadsheetDocument to)
    {
        var target = to.PackageProperties;
        try
        {
            var source = from.PackageProperties;
            target.Category = source.Category;
            target.ContentStatus = source.ContentStatus;
            target.ContentType = source.ContentType;
            target.Created = source.Created;
            target.Creator = source.Creator;
            target.Description = source.Description;
            target.Identifier = source.Identifier;
            target.Keywords = source.Keywords;
            target.Language = source.Language;
            target.LastModifiedBy = source.LastModifiedBy;
            target.LastPrinted = source.LastPrinted;
            target.Modified = source.Modified;
            target.Revision = source.Revision;
            target.Subject = source.Subject;
            target.Title = source.Title;
            target.Version = source.Version;
        }
        catch (Exception exception) when (exception is XmlException or FormatException)
        {
            // Some programs write properties that .NET does not accept. The clone has them unchanged.
        }
    }

    private protected override IReadOnlyList<DocumentProperty> Items => _items;

    private protected override string NameOf(DocumentProperty item) => item.Name;
}

/// <summary>A property of a file.</summary>
public sealed class DocumentProperty
{
    private readonly Workbook _workbook;
    private readonly Func<object?> _read;
    private readonly Action<object?> _write;

    internal DocumentProperty(Workbook workbook, string name, Func<object?> read, Action<object?> write) =>
        (_workbook, Name, _read, _write) = (workbook, name, read, write);

    /// <summary>Name of the property.</summary>
    public string Name { get; }

    /// <summary>A text, empty when it is not set, or a local date, null when it is not set.</summary>
    public object? Value
    {
        get => _read();
        set
        {
            _write(value);
            _workbook.Saved = false;
        }
    }
}
