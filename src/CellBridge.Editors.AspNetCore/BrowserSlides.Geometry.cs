using System.Globalization;
using System.Xml.Linq;

namespace CellBridge.Editors.AspNetCore;

internal static partial class BrowserSlides
{
    private sealed partial class Deck
    {
        private const int MaxGeometryGuides = 256;
        private const int MaxGuideNameLength = 64;
        private const int MaxGuideFormulaLength = 256;
        private const int MaxGeometryExtentRatio = 16;
        private const int GeometryHalfTurn = 10_800_000;
        private const int GeometryFullTurn = 2 * GeometryHalfTurn;

        private Dictionary<string, string?>? ReadGeometryGuides(XElement geometry, ref bool incomplete)
        {
            Dictionary<string, string?>? guides = null;
            foreach (var listName in new[] { "avLst", "gdLst" })
            {
                var list = geometry.Element(A + listName);
                if (list is null)
                    continue;
                if (list.ElementsAfterSelf(list.Name).Any())
                {
                    incomplete = true;
                    return null;
                }

                foreach (var guide in list.Elements())
                {
                    if (guides?.Count >= MaxGeometryGuides || _remainingArtwork <= 0)
                    {
                        incomplete = true;
                        return null;
                    }
                    _remainingArtwork--;

                    var name = GuideName((string?)guide.Attribute("name"));
                    if (guide.Name != A + "gd" || guide.HasElements || name is null ||
                        GuideInteger(name) is not null || BuiltInGuide(name, 1, 1) is not null ||
                        !(guides ??= new(StringComparer.Ordinal)).TryAdd(name, (string?)guide.Attribute("fmla")))
                    {
                        incomplete = true;
                        return null;
                    }
                }
            }
            return guides;
        }

        private static string? GuideName(string? token) => token is { Length: > 0 and <= MaxGuideNameLength } &&
            token.Trim() is { Length: > 0 } name && !name.Any(char.IsWhiteSpace) ? name : null;

        private static double? GuideInteger(string? token) =>
            long.TryParse(token, NumberStyles.Integer, CultureInfo.InvariantCulture, out var value) ? value : null;

        private static double? BuiltInGuide(string name, double width, double height) => name switch
        {
            "l" or "t" => 0,
            "w" or "r" => width,
            "h" or "b" => height,
            "hc" or "wd2" => width / 2,
            "wd3" => width / 3,
            "wd4" => width / 4,
            "wd5" => width / 5,
            "wd6" => width / 6,
            "wd8" => width / 8,
            "wd10" => width / 10,
            "wd12" => width / 12,
            "wd32" => width / 32,
            "vc" or "hd2" => height / 2,
            "hd3" => height / 3,
            "hd4" => height / 4,
            "hd5" => height / 5,
            "hd6" => height / 6,
            "hd8" => height / 8,
            "hd10" => height / 10,
            "hd12" => height / 12,
            "hd32" => height / 32,
            "ls" => Math.Max(width, height),
            "ss" => Math.Min(width, height),
            "ssd2" => Math.Min(width, height) / 2,
            "ssd4" => Math.Min(width, height) / 4,
            "ssd6" => Math.Min(width, height) / 6,
            "ssd8" => Math.Min(width, height) / 8,
            "ssd16" => Math.Min(width, height) / 16,
            "ssd32" => Math.Min(width, height) / 32,
            "cd2" => GeometryHalfTurn,
            "cd4" => GeometryFullTurn / 4,
            "cd8" => GeometryFullTurn / 8,
            "3cd4" => 3 * GeometryFullTurn / 4,
            "3cd8" => 3 * GeometryFullTurn / 8,
            "5cd8" => 5 * GeometryFullTurn / 8,
            "7cd8" => 7 * GeometryFullTurn / 8,
            _ => null
        };

        private sealed class GeometryGuideResolver(Deck deck, Dictionary<string, string?>? guides, double width, double height)
        {
            // A path and a text rectangle can use different dimensions and need separate caches.
            private Dictionary<string, double?>? _values;

            public double? Resolve(string? token)
            {
                if (GuideName(token) is not { } name)
                    return null;
                if (BuiltInGuide(name, width, height) is { } builtIn)
                    return builtIn;
                if (guides is null || !guides.TryGetValue(name, out var formula))
                    return null;

                var values = _values ??= new(StringComparer.Ordinal);
                if (values.TryGetValue(name, out var value))
                    return value;
                if (deck._remainingArtwork <= 0)
                    return null;
                deck._remainingArtwork--;

                // A reference to a guide already under evaluation is a cycle.
                // MaxGeometryGuides also caps the number of recursive calls.
                values[name] = null;
                return values[name] = Evaluate(formula);
            }

            private double? Evaluate(string? formula)
            {
                if (formula is not { Length: > 0 and <= MaxGuideFormulaLength })
                    return null;

                var tokens = formula.Split([' ', '\t', '\r', '\n'], 5, StringSplitOptions.RemoveEmptyEntries);
                if (tokens.Length < 2)
                    return null;
                var operation = tokens[0];
                var arity = operation switch
                {
                    "val" or "abs" or "sqrt" => 1,
                    "at2" or "cos" or "sin" or "tan" or "min" or "max" => 2,
                    "*/" or "+-" or "+/" or "?:" or "cat2" or "sat2" or "mod" or "pin" => 3,
                    _ => 0
                };
                if (tokens.Length != arity + 1)
                    return null;

                double? Operand(int index) => GuideInteger(tokens[index]) ?? Resolve(tokens[index]);

                if (Operand(1) is not { } x || (arity >= 2 ? Operand(2) : 0) is not { } y ||
                    (arity == 3 ? Operand(3) : 0) is not { } z)
                    return null;

                // DrawingML angles are in 1/60000 degrees. The Pi functions take half turns.
                var value = operation switch
                {
                    "val" => x,
                    "*/" => x * y / z,
                    "+-" => x + y - z,
                    "+/" => (x + y) / z,
                    "?:" => x > 0 ? y : z,
                    "abs" => Math.Abs(x),
                    "at2" => Math.Atan2(y, x) / Math.PI * GeometryHalfTurn,
                    "cat2" => x * double.CosPi(Math.Atan2(z, y) / Math.PI),
                    "sat2" => x * double.SinPi(Math.Atan2(z, y) / Math.PI),
                    "cos" => x * double.CosPi(y % GeometryFullTurn / GeometryHalfTurn),
                    "sin" => x * double.SinPi(y % GeometryFullTurn / GeometryHalfTurn),
                    "tan" => x * double.TanPi(y % GeometryFullTurn / GeometryHalfTurn),
                    "min" => Math.Min(x, y),
                    "max" => Math.Max(x, y),
                    "mod" => double.Hypot(double.Hypot(x, y), z),
                    "pin" => y < x ? x : y > z ? z : y,
                    "sqrt" => Math.Sqrt(x),
                    _ => double.NaN
                };
                return double.IsFinite(value) ? value : null;
            }
        }
    }
}
