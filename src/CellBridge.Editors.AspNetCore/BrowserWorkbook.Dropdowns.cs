using System.Xml;

namespace CellBridge.Editors.AspNetCore;

internal static partial class BrowserWorkbook
{
    private const int MaxDropdownPayload = 255;
    private const string DropdownValueError = "Choose a value from the dropdown or clear the cell.";
    private const string DropdownChoiceError = "Enter one nonempty dropdown option per line. Commas and control characters are unsupported.";
    private const string DropdownLengthError = "Dropdown options must fit in 255 characters after joining with commas and escaping quotes.";

    private static string[] ReadDropdownChoices(string? text)
    {
        if (string.IsNullOrEmpty(text))
            throw InputError(DropdownChoiceError);
        if (text.Length > MaxDropdownPayload * 2)
            throw InputError(DropdownLengthError);
        return text.Replace("\r\n", "\n", StringComparison.Ordinal).Split('\n');
    }

    private static string WriteDropdownFormula(string[] choices)
    {
        if (choices.Length == 0)
            throw InputError(DropdownChoiceError);
        if (choices.Length > MaxDropdownPayload || choices.Any(choice => choice?.Length > MaxDropdownPayload))
            throw InputError(DropdownLengthError);
        if (choices.Any(choice => string.IsNullOrWhiteSpace(choice) || choice.Contains(',') || choice.Any(char.IsControl)))
            throw InputError(DropdownChoiceError);

        var payload = string.Join(',', choices.Select(choice => choice.Replace("\"", "\"\"", StringComparison.Ordinal)));
        if (payload.Length > MaxDropdownPayload)
            throw InputError(DropdownLengthError);
        try
        {
            XmlConvert.VerifyXmlChars(payload);
        }
        catch (XmlException exception)
        {
            throw InputError(DropdownChoiceError, exception);
        }
        return $"\"{payload}\"";
    }
}
