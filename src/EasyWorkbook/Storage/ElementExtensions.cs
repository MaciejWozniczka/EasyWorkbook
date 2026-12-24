using DocumentFormat.OpenXml;

namespace EasyWorkbook.Storage;

/// <summary>Inserts child elements where the schema wants them.</summary>
internal static class ElementExtensions
{
    /// <summary>
    /// Leaves out an attribute without text. Assigning a null string directly would write an empty attribute.
    /// </summary>
    public static StringValue? ToAttribute(this string? text) => string.IsNullOrEmpty(text) ? null : new StringValue(text);

    /// <summary>Replaces the child element of the given type; null removes it.</summary>
    public static void SetChild<T>(this OpenXmlCompositeElement parent, T? child)
        where T : OpenXmlElement
    {
        parent.RemoveAllChildren<T>();
        if (child is not null)
        {
            parent.AddChild(child);
        }
    }

    /// <summary>Returns the child element of the given type, adding it when it is missing.</summary>
    public static T GetOrAddChild<T>(this OpenXmlCompositeElement parent)
        where T : OpenXmlElement, new()
    {
        if (parent.GetFirstChild<T>() is { } existing)
        {
            return existing;
        }

        var child = new T();
        parent.AddChild(child);
        return child;
    }

    /// <summary>Adds one more element of a type that can repeat, which AddChild would replace.</summary>
    public static void AddNext<T>(this OpenXmlCompositeElement parent, T child)
        where T : OpenXmlElement
    {
        if (parent.Elements<T>().LastOrDefault() is { } last)
        {
            last.InsertAfterSelf(child);
        }
        else
        {
            parent.AddChild(child);
        }
    }
}
