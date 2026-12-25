using System.Globalization;
using System.Xml.Linq;
using static CellBridge.Client.Excel.ExcelPackage;

namespace CellBridge.Client.Excel;

internal sealed partial class ExcelWorksheet
{
    private const int MaxEditableSharedFormulaCells = 1_000;
    private const long MaxSharedFormulaEditingWork = 4L * 1024 * 1024;

    private sealed record EditableSharedGroup(uint Index, CellRange Range, SharedMember[] Members);
    private readonly record struct SharedMember(CellAddress Address, XElement Formula, string Text);
    private Dictionary<CellRange, EditableSharedGroup>? _editableSharedFormulas;

    internal void PrepareSharedFormulaEditing(CellRange grid, Func<CellAddress, string, bool> canAuthor)
    {
        if (_editableSharedFormulas is not null)
            return;
        _editableSharedFormulas = [];
        if (_plainEditing is not { ReadOnly: false } restrictions || _calculableSharedFormulas is not { Count: > 0 } shared)
            return;

        var blocked = _merged.Concat(restrictions.Hyperlinks).Concat(restrictions.Locked).Concat(restrictions.Tables)
            .Concat(restrictions.Validations.SelectMany(rule => rule.Ranges)).ToArray();
        var remainingWork = MaxSharedFormulaEditingWork;
        foreach (var (index, master) in shared)
        {
            var range = master.Range;
            var count = (long)(range.End.Row - range.Start.Row + 1) * (range.End.Column - range.Start.Column + 1);
            if (count > MaxEditableSharedFormulaCells || !grid.Contains(range.Start) || !grid.Contains(range.End) ||
                master.Address != range.Start || blocked.Any(other => ExcelPlainTable.Intersects(range, other)) ||
                _formulaRanges.Any(other => other != (range, "shared") && ExcelPlainTable.Intersects(range, other.Range)))
                continue;

            var work = count * (64L + master.Text.Length * 2L);
            if (work > remainingWork)
                continue;
            remainingWork -= work;

            if (ReadEditableSharedMembers(index, master, (int)count, canAuthor) is { } members)
                _editableSharedFormulas.Add(range, new EditableSharedGroup(index, range, members));
        }
    }

    private SharedMember[]? ReadEditableSharedMembers(uint index, SharedFormula master, int count,
        Func<CellAddress, string, bool> canAuthor)
    {
        var members = new List<SharedMember>();
        foreach (var address in master.Range.Enumerate(count))
        {
            if (Find(address) is not { } cell || cell.Element(S + "f") is not { } formula ||
                (string?)formula.Attribute("t") != "shared" ||
                !uint.TryParse((string?)formula.Attribute("si"), NumberStyles.None, CultureInfo.InvariantCulture,
                    out var memberIndex) || memberIndex != index ||
                formula.Nodes().Any(node => node is not XText) || ExcelPlainTable.HasText(cell) ||
                !IsPlainSharedFormulaCache(cell))
                return null;
            var style = Style(address, cell);
            if (style != 0 && _package.Styles.CellFormat(style) is null)
                return null;

            // The calculation index verifies the master and every declared follower. The full range walk also
            // rules out gaps, literal overrides, or members belonging to another group.
            var text = address == master.Address ? master.Text : ExcelFormula.Translate(master.Text, master.Address, address);
            if (text.Length > ExcelFormula.MaxLength || !canAuthor(address, text))
                return null;
            members.Add(new SharedMember(address, formula, text));
        }

        _package.Charge(64L + members.Sum(member => 32L + member.Text.Length * 2L));
        return members.ToArray();
    }

    private static bool IsPlainSharedFormulaCache(XElement cell)
    {
        var type = (string?)cell.Attribute("t");
        if (type is not (null or "n" or "str" or "b" or "e"))
            return false;
        if (cell.Element(S + "v") is not { } cache)
            return true;
        if (!ExcelPlainTable.HasOnlyAttributes(cache) || cache.Nodes().Any(node => node is not XText))
            return false;

        var text = cache.Value;
        return text.Length == 0 || (type switch
        {
            null or "n" => ExcelPlainValidation.TryExcelNumber(text, out _, stored: true),
            "b" => text is "0" or "1" or "false" or "true",
            _ => true
        });
    }

    private EditableSharedGroup? EditableSharedFormula(XElement? cell, CellAddress address) =>
        _editableSharedFormulas is { Count: > 0 } groups && cell?.Element(S + "f") is { } formula &&
        SharedFormulaForCalculation(formula, address) is { } master ? groups.GetValueOrDefault(master.Range) : null;

    internal HashSet<CellAddress> NormalizeEditedSharedFormulas(IReadOnlyDictionary<CellAddress, ExcelCellValue> edits)
    {
        var changed = new HashSet<CellAddress>();
        if (_editableSharedFormulas is not { Count: > 0 } groups)
            return changed;

        var ranges = new HashSet<CellRange>();
        foreach (var (address, value) in edits)
        {
            var cell = Find(address);
            if (EditableSharedFormula(cell, address) is { } group && !ranges.Contains(group.Range) &&
                !Equivalent(Value(cell, address), value))
                ranges.Add(group.Range);
        }

        foreach (var range in ranges)
        {
            var group = groups[range];
            _sharedFormulaMasters.Remove(Required(group.Members[0].Formula, "si"));
            foreach (var member in group.Members)
            {
                member.Formula.Attribute("t")!.Remove();
                member.Formula.Attribute("si")!.Remove();
                member.Formula.Attribute("ref")?.Remove();
                member.Formula.Value = member.Text;
                changed.Add(member.Address);
            }
            _calculableSharedFormulas!.Remove(group.Index);
            groups.Remove(range);
        }

        if (ranges.Count > 0)
        {
            _formulaRanges = Array.FindAll(_formulaRanges, entry => entry.Type != "shared" || !ranges.Contains(entry.Range));
            var restrictions = _plainEditing!;
            _plainEditing = restrictions with { Shared = Array.FindAll(restrictions.Shared, range => !ranges.Contains(range)) };
        }
        return changed;
    }
}
