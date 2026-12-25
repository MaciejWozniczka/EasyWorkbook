using DocumentFormat.OpenXml;
using EasyWorkbook.Addressing;
using EasyWorkbook.Formulas;
using S = DocumentFormat.OpenXml.Spreadsheet;

namespace EasyWorkbook.Storage;

/// <summary>Merged cells, conditional formats and data validation of an area, ready to be pasted elsewhere.</summary>
internal sealed class RuleBlock
{
    private readonly Worksheet _source;
    private readonly IReadOnlyList<BlockPart> _parts;
    private readonly List<CellArea> _merged;
    private readonly List<CopiedRule> _rules;

    public RuleBlock(Worksheet source, IReadOnlyList<BlockPart> parts)
    {
        _source = source;
        _parts = parts;
        _merged = MergedAreas.In(source.Frame).SelectMany(merged => parts.Where(part => part.Area.Contains(merged)).Select(part => part.Locate(merged)!.Value)).ToList();
        _rules = source.Frame.Elements<S.ConditionalFormatting>().Cast<OpenXmlElement>().Concat(source.Frame.Descendants<S.DataValidation>())
            .Select(rule => new CopiedRule(source, rule, parts))
            .Where(rule => rule.Areas.Count > 0)
            .ToList();
    }

    /// <summary>Pastes the rules to an area that holds one or more copies of the block.</summary>
    public void Paste(Worksheet target, CellArea area, bool transpose, bool withValidation)
    {
        var bounds = BlockPart.Bounds(_parts);
        MergedAreas.Remove(target.Frame, area);
        RuleStore.ClearFormats(target.Frame, [area]);
        if (withValidation)
        {
            RuleStore.ClearValidations(target.Frame, [area]);
        }

        foreach (var merged in _merged)
        {
            foreach (var copy in Place(merged))
            {
                MergedAreas.Add(target.Frame, copy);
            }
        }

        foreach (var rule in _rules.Where(rule => withValidation || !rule.IsValidation))
        {
            rule.Paste(target, [.. AreaList.Join(rule.Areas.SelectMany(Place).OrderBy(item => item.Top).ThenBy(item => item.Left))]);
        }

        IEnumerable<CellArea> Place(CellArea part)
        {
            if (part == bounds)
            {
                return [area];
            }

            var (top, left) = (part.Top - 1, part.Left - 1);
            return BlockPart.Tiles(bounds, area, transpose).Select(copy => transpose
                ? new CellArea(copy.Top + left, copy.Left + top, copy.Top + left + part.ColumnCount - 1, copy.Left + top + part.RowCount - 1)
                : part.Offset(copy.Top - 1, copy.Left - 1));
        }
    }

    /// <summary>Removes the rules from their source, after they were moved.</summary>
    public void Clear()
    {
        var areas = _parts.Select(part => part.Area).ToList();
        areas.ForEach(area => MergedAreas.Remove(_source.Frame, area));
        RuleStore.ClearFormats(_source.Frame, areas);
        RuleStore.ClearValidations(_source.Frame, areas);
    }

    private sealed class CopiedRule
    {
        private Worksheet _sheet;
        private OpenXmlElement _rule;
        private OpenXmlElement _content;
        private (int Row, int Column) _anchor;

        public CopiedRule(Worksheet sheet, OpenXmlElement rule, IReadOnlyList<BlockPart> parts)
        {
            _sheet = sheet;
            _rule = rule;
            _content = rule.CloneNode(true);
            var areas = RuleStore.AreasOf(rule);
            _anchor = AnchorOf(areas);
            Areas = [.. AreaList.Join(parts.SelectMany(part => areas.Select(part.Locate)).OfType<CellArea>())];
        }

        /// <summary>Cells of the block with this rule.</summary>
        public List<CellArea> Areas { get; }

        public bool IsValidation => _rule is S.DataValidation;

        /// <summary>
        /// Formulas of a rule are relative to its first cell, so copies further down or to the right only extend its
        /// areas. Other places get their own rule.
        /// </summary>
        public void Paste(Worksheet target, List<CellArea> areas)
        {
            var anchor = AnchorOf(areas);
            if (target == _sheet && _rule.Parent is not null && anchor.Row >= _anchor.Row && anchor.Column >= _anchor.Column
                && AnchorOf(RuleStore.AreasOf(_rule)) == _anchor)
            {
                var extended = RuleStore.AreasOf(_rule);
                areas.ForEach(area => AreaList.Add(extended, area));
                RuleStore.SetAreas(_rule, extended);
                return;
            }

            var copy = _content.CloneNode(true);
            foreach (var formula in copy.Descendants<OpenXmlLeafTextElement>())
            {
                formula.Text = FormulaText.Shift(formula.Text, anchor.Row - _anchor.Row, anchor.Column - _anchor.Column);
            }

            if (target.Workbook != _sheet.Workbook)
            {
                foreach (var rule in copy.Elements<S.ConditionalFormattingRule>().Where(rule => rule.FormatId is not null))
                {
                    rule.FormatId = target.Workbook.StyleRegistry.ImportDifferential(_sheet.Workbook.StyleRegistry, rule.FormatId!.Value);
                }
            }

            RuleStore.SetAreas(copy, areas);
            RuleStore.Append(target.Frame, copy);
            (_sheet, _rule, _content, _anchor) = (target, copy, copy.CloneNode(true), anchor);
        }

        private static (int Row, int Column) AnchorOf(List<CellArea> areas) =>
            areas.Count == 0 ? (1, 1) : (areas.Min(area => area.Top), areas.Min(area => area.Left));
    }
}
