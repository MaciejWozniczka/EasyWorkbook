using System.Collections;

namespace EasyWorkbook;

/// <summary>A collection indexed from 1, as in VBA.</summary>
/// <typeparam name="T">Type of the items.</typeparam>
public abstract class VbaCollection<T> : IEnumerable<T>
{
    /// <summary>Number of items.</summary>
    public int Count => Items.Count;

    /// <summary>Returns the item at the given position, counting from 1.</summary>
    /// <param name="index">Position from 1 to <see cref="Count"/>.</param>
    public T this[int index]
    {
        get
        {
            var items = Items;
            return index >= 1 && index <= items.Count
                ? items[index - 1]
                : throw new ArgumentOutOfRangeException(nameof(index), $"Index {index} is outside 1..{items.Count}.");
        }
    }

    private protected abstract IReadOnlyList<T> Items { get; }

    /// <inheritdoc />
    public IEnumerator<T> GetEnumerator() => Items.ToList().GetEnumerator();

    IEnumerator IEnumerable.GetEnumerator() => GetEnumerator();
}

/// <summary>A collection whose items can also be found by name, ignoring case.</summary>
/// <typeparam name="T">Type of the items.</typeparam>
public abstract class VbaNamedCollection<T> : VbaCollection<T>
    where T : class
{
    /// <summary>Returns the item with the given name.</summary>
    /// <param name="name">Name of the item; case is ignored.</param>
    public T this[string name] =>
        Find(name) ?? throw new KeyNotFoundException($"There is no {typeof(T).Name} named '{name}'. {ExistingNames()}");

    private protected abstract string NameOf(T item);

    internal T? Find(string name) =>
        Items.FirstOrDefault(item => string.Equals(NameOf(item), name, StringComparison.OrdinalIgnoreCase));

    private string ExistingNames()
    {
        const int Limit = 10;
        var names = Items.Select(item => $"'{NameOf(item)}'").ToList();
        return names.Count == 0 ? "The collection is empty."
            : $"Existing: {string.Join(", ", names.Take(Limit))}{(names.Count > Limit ? ", ..." : ".")}";
    }
}
