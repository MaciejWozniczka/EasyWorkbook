using DocumentFormat.OpenXml;
using EasyWorkbook.Addressing;
using EasyWorkbook.Formulas;
using S = DocumentFormat.OpenXml.Spreadsheet;

namespace EasyWorkbook.Storage;

/// <summary>Merged cells, conditional formats and data validation of an area, ready to be pasted elsewhere.</summary>
internal sealed class RuleBlock
{
    private readonly Worksheet _source;
    private readonly CellArea _area;
    private readonly List<CellArea> _merged;
    private readonly List<CopiedRule> _rules;

    public RuleBlock(Worksheet source, CellArea area)
    {
        _source = source;
        _area = area;
        _merged = MergedAreas.In(source.Frame).Where(area.Contains).ToList();
        _rules = source.Frame.Elements<S.ConditionalFormatting>().Cast<OpenXmlElement>().Concat(source.Frame.Descendants<S.DataValidation>())
            .Select(rule => new CopiedRule(source, rule, area))
            .Where(rule => rule.Areas.Count > 0)
            .ToList();
    }

    public void Paste(Worksheet target, CellArea area, bool transpose, bool withValidation)
    {
        MergedAreas.Remove(target.Frame, area);
        RuleStore.ClearFormats(target.Frame, [area]);
        if (withValidation)
        {
            RuleStore.ClearValidations(target.Frame, [area]);
        }

        foreach (var merged in _merged)
        {
            MergedAreas.Add(target.Frame, Place(merged));
        }

        foreach (var rule in _rules.Where(rule => withValidation || !rule.IsValidation))
        {
            rule.Paste(target, rule.Areas.ConvertAll(Place));
        }

        CellArea Place(CellArea part)
        {
            var (top, left) = (part.Top - _area.Top, part.Left - _area.Left);
            return transpose
                ? new CellArea(area.Top + left, area.Left + top, area.Top + left + part.ColumnCount - 1, area.Left + top + part.RowCount - 1)
                : part.Offset(area.Top - _area.Top, area.Left - _area.Left);
        }
    }

    /// <summary>Removes the rules from their source, after they were moved.</summary>
    public void Clear()
    {
        MergedAreas.Remove(_source.Frame, _area);
        RuleStore.ClearFormats(_source.Frame, [_area]);
        RuleStore.ClearValidations(_source.Frame, [_area]);
    }

    private sealed class CopiedRule
    {
        private Worksheet _sheet;
        private OpenXmlElement _rule;
        private OpenXmlElement _content;
        private (int Row, int Column) _anchor;

        public CopiedRule(Worksheet sheet, OpenXmlElement rule, CellArea area)
        {
            _sheet = sheet;
            _rule = rule;
            _content = rule.CloneNode(true);
            var areas = RuleStore.AreasOf(rule);
            _anchor = AnchorOf(areas);
            Areas = areas.Select(item => item.Intersect(area)).OfType<CellArea>().ToList();
        }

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
