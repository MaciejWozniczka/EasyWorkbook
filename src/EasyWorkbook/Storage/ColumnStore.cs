using EasyWorkbook.Addressing;
using EasyWorkbook.Formulas;
using S = DocumentFormat.OpenXml.Spreadsheet;

namespace EasyWorkbook.Storage;

/// <summary>Column widths, visibility and formats, stored in the worksheet's <c>cols</c> element as ranges of columns.</summary>
internal sealed class ColumnStore(S.Worksheet frame)
{
    public S.Column? Find(int column) =>
        Items.FirstOrDefault(item => item.Min!.Value <= column && item.Max!.Value >= column);

    public IEnumerable<S.Column> In(int first, int last) =>
        Items.Where(item => item.Max!.Value >= first && item.Min!.Value <= last);

    public uint StyleOf(int column) => Find(column)?.Style?.Value ?? 0;

    /// <summary>Formats of the given columns; 0 stands for columns without one.</summary>
    public IEnumerable<uint> StylesIn(int first, int last)
    {
        var covered = 0;
        foreach (var item in In(first, last))
        {
            covered += Math.Min((int)item.Max!.Value, last) - Math.Max((int)item.Min!.Value, first) + 1;
            yield return item.Style?.Value ?? 0;
        }

        if (covered < last - first + 1)
        {
            yield return 0;
        }
    }

    /// <summary>Applies a change to exactly the given columns, splitting ranges at the edges and filling gaps.</summary>
    public void Update(int first, int last, Action<S.Column> change)
    {
        var next = first;
        foreach (var item in In(first, last).ToList())
        {
            AddGap(next, (int)item.Min!.Value - 1, change);
            var target = Isolate(item, Math.Max(first, (int)item.Min.Value), Math.Min(last, (int)item.Max!.Value));
            change(target);
            next = (int)target.Max!.Value + 1;
        }

        AddGap(next, last, change);
        Sort();
    }

    public void Apply(StructuralEdit edit)
    {
        foreach (var item in Items.ToList())
        {
            if (edit.Apply((int)item.Min!.Value, (int)item.Max!.Value) is { } moved)
            {
                item.Min = (uint)moved.Low;
                item.Max = (uint)moved.High;
            }
            else
            {
                item.Remove();
            }
        }

        Sort();
    }

    private IEnumerable<S.Column> Items => frame.GetFirstChild<S.Columns>()?.Elements<S.Column>() ?? [];

    private void AddGap(int first, int last, Action<S.Column> change)
    {
        if (first > last)
        {
            return;
        }

        var item = new S.Column { Min = (uint)first, Max = (uint)last };
        change(item);
        frame.GetOrAddChild<S.Columns>().Append(item);
    }

    private static S.Column Isolate(S.Column item, int first, int last)
    {
        if (item.Min!.Value < first)
        {
            var before = (S.Column)item.CloneNode(true);
            before.Max = (uint)(first - 1);
            item.InsertBeforeSelf(before);
            item.Min = (uint)first;
        }

        if (item.Max!.Value > last)
        {
            var after = (S.Column)item.CloneNode(true);
            after.Min = (uint)(last + 1);
            item.InsertAfterSelf(after);
            item.Max = (uint)last;
        }

        return item;
    }

    private void Sort()
    {
        if (frame.GetFirstChild<S.Columns>() is not { } container)
        {
            return;
        }

        var items = Items.Where(item => item.Max!.Value <= CellArea.MaxColumn).OrderBy(item => item.Min!.Value).ToList();
        container.RemoveAllChildren();
        if (items.Count == 0)
        {
            container.Remove();
            return;
        }

        container.Append(items);
    }
}
