namespace CellBridge.Lists;

/// <summary>Presentation tokens for a row or a cell identified by its field ID.</summary>
public sealed record ListViewFormatting(Guid? TargetFieldId, ListViewStyle Style, ListViewColor Color);

public static class ListViewFormattingEvaluator
{
    /// <summary>Evaluates a materialized record. The first matching rule for each target wins.</summary>
    public static IReadOnlyList<ListViewFormatting> Evaluate(ListDefinition definition, ListRecord record,
        ListViewPresentation? presentation, ListLimits limits)
    {
        ListValidation.Require(record.WorkspaceId == definition.WorkspaceId && record.ListId == definition.Id,
            "The record must belong to the list.");
        if (presentation is null) return [];
        var fields = definition.Fields.ToDictionary(field => field.Id);
        ListValidation.ValidateViewPresentation(fields, presentation, limits);
        if (presentation.FormattingRules is not { Count: > 0 } rules) return [];
        var matched = new HashSet<Guid?>();
        var result = new List<ListViewFormatting>();
        foreach (var rule in rules)
        {
            if (matched.Contains(rule.TargetFieldId)) continue;
            var condition = rule.Condition;
            var value = record.Values[condition.FieldId.ToString("D")];
            if (!ListQueryEvaluator.Matches(fields[condition.FieldId], value, condition)) continue;
            matched.Add(rule.TargetFieldId);
            result.Add(new(rule.TargetFieldId, rule.Style, rule.Color));
        }
        return result;
    }
}
