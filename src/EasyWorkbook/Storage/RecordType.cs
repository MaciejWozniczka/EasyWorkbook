using System.ComponentModel;
using System.Reflection;

namespace EasyWorkbook.Storage;

/// <summary>Columns of a class: its public properties, named with <see cref="DisplayNameAttribute"/> when present.</summary>
internal sealed class RecordType
{
    private readonly Type _type;
    private readonly PropertyInfo[] _properties;

    public RecordType(Type type)
    {
        _type = type;
        _properties = type.GetProperties(BindingFlags.Public | BindingFlags.Instance)
            .Where(property => property.GetIndexParameters().Length == 0
                && property.GetMethod is { IsPublic: true }
                && property.GetCustomAttribute<BrowsableAttribute>() is not { Browsable: false })
            .DistinctBy(property => property.Name)
            .ToArray();
        if (_properties.Length == 0)
        {
            throw new ArgumentException($"The type {type.Name} has no public properties to use as columns.");
        }
    }

    public string[] Headers => Array.ConvertAll(_properties, HeaderOf);

    public object?[] ValuesOf(object? item) =>
        Array.ConvertAll(_properties, property => item is null ? null : property.GetValue(item));

    /// <summary>
    /// Prepares a function that builds an object from the values of a row. Columns are matched by name, ignoring case
    /// and spaces; other columns are skipped.
    /// </summary>
    /// <param name="headers">Names of the columns.</param>
    /// <param name="convert">Converts the value from the given column to a type.</param>
    /// <exception cref="ArgumentException">No column matches or the type cannot be created.</exception>
    public Func<object?[], object> Reader(IReadOnlyList<string> headers, Func<object?[], int, Type, object?> convert)
    {
        var columns = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
        for (var index = 0; index < headers.Count; index++)
        {
            columns.TryAdd(WithoutSpaces(headers[index]), index);
        }

        // Records have no empty constructor; their parameters are named like the properties.
        var constructor = _type.GetConstructor(Type.EmptyTypes)
            ?? _type.GetConstructors().MaxBy(item => item.GetParameters().Length);
        if (_type.IsAbstract || (constructor is null && !_type.IsValueType))
        {
            throw new ArgumentException($"The type {_type.Name} cannot be created, because it has no public constructor.");
        }

        var parameters = Array.ConvertAll(
            constructor?.GetParameters() ?? [],
            parameter => (parameter.ParameterType, Column: ColumnOf(parameter.Name!), Default: DefaultOf(parameter)));
        var names = (constructor?.GetParameters() ?? []).Select(parameter => parameter.Name).ToHashSet(StringComparer.OrdinalIgnoreCase);
        var setters = _properties
            .Where(property => property.SetMethod is { IsPublic: true } && !names.Contains(property.Name))
            .Select(property => (Property: property, Column: ColumnOf(property.Name)))
            .Where(item => item.Column >= 0)
            .ToArray();
        if (setters.Length == 0 && Array.TrueForAll(parameters, parameter => parameter.Column < 0))
        {
            throw new ArgumentException(
                $"No column matches a property of {_type.Name}. Expected some of: {string.Join(", ", Headers)}. Found: {string.Join(", ", headers)}.");
        }

        return row =>
        {
            var arguments = Array.ConvertAll(parameters, parameter => parameter.Column >= 0
                ? convert(row, parameter.Column, parameter.ParameterType)
                : parameter.Default);
            var item = constructor is null ? Activator.CreateInstance(_type)! : constructor.Invoke(BindingFlags.DoNotWrapExceptions, null, arguments, null);
            foreach (var (property, column) in setters)
            {
                property.SetValue(item, convert(row, column, property.PropertyType));
            }

            return item;
        };

        int ColumnOf(string name)
        {
            var property = Array.Find(_properties, item => item.Name.Equals(name, StringComparison.OrdinalIgnoreCase));
            return columns.TryGetValue(WithoutSpaces(property is null ? name : HeaderOf(property)), out var column) ? column : -1;
        }
    }

    private static object? DefaultOf(ParameterInfo parameter)
    {
        var type = parameter.ParameterType;
        if (parameter is not { HasDefaultValue: true, DefaultValue: { } value })
        {
            return type.IsValueType ? Activator.CreateInstance(type) : null;
        }

        // Reflection gives the default of a nullable enumeration as a number.
        return Nullable.GetUnderlyingType(type) is { IsEnum: true } enumeration ? Enum.ToObject(enumeration, value) : value;
    }

    private static string HeaderOf(PropertyInfo property) =>
        property.GetCustomAttribute<DisplayNameAttribute>()?.DisplayName is { Length: > 0 } name ? name : property.Name;

    private static string WithoutSpaces(string text) => string.Concat(text.Where(character => !char.IsWhiteSpace(character)));
}
