using System.Text.Json;
using CellBridge.FssHttpB.OfficeCollaboration;

namespace CellBridge.AspNetCore;

internal sealed class OcsBlobOptions
{
    private const int MaxPatternLength = 1024;
    private const int MaxAlternatives = 32;
    internal HashSet<string> Known { get; } = new(StringComparer.Ordinal);
    internal bool NoBlobs { get; private set; }
    private long? minimum;
    private bool onlyOnHost;
    private KeyFilter? keyFilter;

    internal static OcsBlobOptions Parse(JsonElement json, bool update = false)
    {
        var result = new OcsBlobOptions();
        if (!json.TryGetProperty("BlobOptions", out var value)) return result;
        if (update)
        {
            if (OcsControl.Optional(json, "BlobOptions") is not { } item) return result;
            value = item;
        }
        if (value.ValueKind != JsonValueKind.Object) throw new InvalidDataException("Invalid OCS blob options.");
        foreach (var field in value.EnumerateObject())
        {
            switch (field.Name)
            {
                case "AlreadyKnownBlobs":
                    AddIds(result.Known, field.Value);
                    break;
                case "NoBlobsInResponse":
                    result.NoBlobs = OcsControl.Boolean(field.Value);
                    break;
                case "ExclusionFilter":
                    if (OcsControl.Optional(value, field.Name) is { } filter) result.ReadFilter(filter);
                    break;
                default: throw new OcsUnsupportedException();
            }
        }
        return result;
    }

    private void ReadFilter(JsonElement filter)
    {
        if (filter.ValueKind != JsonValueKind.Object) throw new InvalidDataException("Invalid OCS blob filter.");
        bool unsupportedKeyFilter = false;
        foreach (var property in filter.EnumerateObject())
        {
            if (property.Name is not ("MinimumBlobSize" or "OnlyBlobsKnownToBeOnHost" or "KeyRegex"))
                throw new OcsUnsupportedException();
            if (OcsControl.Optional(filter, property.Name) is not { } field) continue;
            switch (property.Name)
            {
                case "MinimumBlobSize": minimum = OcsControl.Number(field); break;
                case "OnlyBlobsKnownToBeOnHost": onlyOnHost = OcsControl.Boolean(field); break;
                case "KeyRegex":
                    if (field.ValueKind != JsonValueKind.String) throw new InvalidDataException("Invalid OCS blob key filter.");
                    keyFilter = ParseKeyFilter(field.GetString()!);
                    unsupportedKeyFilter = keyFilter is null;
                    break;
            }
        }
        minimum = unsupportedKeyFilter ? null : minimum ?? 0;
    }

    internal bool ShouldSend(string reference) => !NoBlobs && !Known.Contains(reference);

    internal bool Include(string key, OcsValue value)
    {
        if (!ShouldSend(value.BlobReference)) return false;
        bool host = key.StartsWith("main/", StringComparison.Ordinal);
        if (minimum is null || value.BlobSize < minimum || onlyOnHost && !host) return true;
        if (keyFilter is null) return false;
        if (!host && !key.StartsWith("alt/", StringComparison.Ordinal)) return true;
        var path = key.AsSpan(host ? 5 : 4);
        if (path.IndexOfAny("\r\n\u2028\u2029") >= 0) return true;
        return keyFilter.Matches(path) == keyFilter.Negated;
    }

    // Interpret only whole-path alternatives and literal suffixes. A negative lookahead
    // excludes paths outside its alternatives, which is how Excel asks to keep its startup parts.
    private static KeyFilter? ParseKeyFilter(string pattern)
    {
        if (pattern.Length > MaxPatternLength) return null;
        var alternatives = pattern.AsSpan();
        bool negated = alternatives.StartsWith("^(?!(", StringComparison.Ordinal) &&
            alternatives.EndsWith(")$)", StringComparison.Ordinal);
        bool grouped = negated || alternatives.StartsWith("^(", StringComparison.Ordinal) &&
            alternatives.EndsWith(")$", StringComparison.Ordinal);
        if (negated)
        {
            alternatives = alternatives[5..^3];
        }
        else if (grouped)
        {
            alternatives = alternatives[2..^2];
        }
        else if (alternatives.Length >= 2 && alternatives[0] == '^' && alternatives[^1] == '$' &&
            !alternatives.Contains('|'))
        {
            alternatives = alternatives[1..^1];
        }
        else
        {
            return null;
        }

        if (grouped && alternatives.StartsWith("?:", StringComparison.Ordinal)) alternatives = alternatives[2..];
        var parsed = new List<KeyAlternative>();
        Span<char> literal = stackalloc char[alternatives.Length];
        foreach (var range in alternatives.Split('|'))
        {
            var part = alternatives[range];
            bool suffix = part.StartsWith(".*", StringComparison.Ordinal);
            if (suffix) part = part[2..];
            if (part.IsEmpty || parsed.Count == MaxAlternatives) return null;

            int written = 0;
            for (int i = 0; i < part.Length; i++)
            {
                char character = part[i];
                if (character == '\\')
                {
                    if (++i == part.Length || !@".[](){}^$*+?\/-".Contains(part[i])) return null;
                    character = part[i];
                }
                else if (char.IsControl(character) || ".[](){}^$*+?".Contains(character))
                {
                    return null;
                }
                literal[written++] = character;
            }
            parsed.Add(new(new string(literal[..written]), suffix));
        }
        return new(negated, parsed);
    }

    private readonly record struct KeyAlternative(string Literal, bool Suffix);

    private sealed record KeyFilter(bool Negated, List<KeyAlternative> Alternatives)
    {
        internal bool Matches(ReadOnlySpan<char> path)
        {
            foreach (var alternative in Alternatives)
            {
                if (alternative.Suffix
                    ? path.EndsWith(alternative.Literal, StringComparison.Ordinal)
                    : path.SequenceEqual(alternative.Literal))
                    return true;
            }
            return false;
        }
    }

    internal static void AddIds(HashSet<string> target, JsonElement ids)
    {
        if (ids.ValueKind != JsonValueKind.Array || ids.GetArrayLength() > 4096)
            throw new InvalidDataException("Invalid OCS blob list.");
        foreach (var id in ids.EnumerateArray())
        {
            if (id.ValueKind != JsonValueKind.String || id.GetString() is not { Length: 24 } value ||
                !target.Add(value)) throw new InvalidDataException("Invalid or duplicate OCS blob ID.");
            OcsFrameCodec.ValidateBlobReference(value);
        }
    }
}
