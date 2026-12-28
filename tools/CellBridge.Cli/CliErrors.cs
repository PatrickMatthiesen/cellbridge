using System.Net;
using System.Net.WebSockets;
using System.Text.Json;
using System.Xml;
using CellBridge.Client;
using DocumentFormat.OpenXml.Packaging;

internal sealed class CliUsageException(string message) : ArgumentException(message);
internal sealed class SignInException(string message) : Exception(message);

internal static class CliErrors
{
    internal static bool IsExpected(Exception error) => error is ArgumentException or FormatException or InvalidOperationException
        or UnauthorizedAccessException or InvalidDataException or IOException or HttpRequestException or JsonException
        or TimeoutException or OperationCanceledException or AggregateException or WebSocketException or XmlException
        or OpenXmlPackageException or NotSupportedException or OverflowException or KeyNotFoundException or SignInException;

    // Server reason phrases, protocol details, URLs and parser messages may contain private data.
    internal static string Describe(Exception error) => error switch
    {
        AggregateException { InnerException: { } first } => Describe(first),
        HttpRequestException { StatusCode: HttpStatusCode.Unauthorized or HttpStatusCode.Forbidden } http =>
            $"The server denied sign-in or document access (HTTP {(int)http.StatusCode.Value}).",
        HttpRequestException { StatusCode: HttpStatusCode.NotFound } => "Document or endpoint not found (HTTP 404).",
        HttpRequestException { StatusCode: HttpStatusCode.RequestEntityTooLarge } => "The request exceeds the server limit (HTTP 413).",
        HttpRequestException { HttpRequestError: HttpRequestError.ConfigurationLimitExceeded } => "The response exceeds the configured size limit.",
        HttpRequestException { StatusCode: { } code } => $"The server returned HTTP {(int)code}. Check the document URL and server.",
        HttpRequestException { HttpRequestError: HttpRequestError.SecureConnectionError } =>
            "Could not establish HTTPS. Check the server certificate and hostname.",
        HttpRequestException { InnerException: OperationCanceledException } or TimeoutException or OperationCanceledException =>
            "The request timed out. Check the server and network connection.",
        HttpRequestException or WebSocketException => "Could not reach the server. Check the URL and network connection.",
        CellBridgeProtocolException { ErrorCode: "FileUnauthorizedAccess" or "AccessDenied" } or UnauthorizedAccessException =>
            "Access denied. Check your credentials and permissions.",
        CellBridgeProtocolException { ErrorCode: "FileNotExistsOrCannotBeCreated" or "FileNotFound" } =>
            "The server could not find the document.",
        CellBridgeProtocolException => "The server rejected the Office request. Check the document URL and permissions.",
        CellBridgeQueryException query => query.Context,
        JsonException => "Invalid JSON. Check the command syntax and quote strings with double quotes.",
        XmlException or InvalidDataException or OpenXmlPackageException => "Invalid document or server response. Check the URL, file format and sign-in settings.",
        FileNotFoundException or DirectoryNotFoundException => "Script file not found. Check --script.",
        IOException => "Could not read or write data. Check the file and network connection.",
        FormatException or OverflowException => "Invalid data format. Check the command values and sign-in settings.",
        NotSupportedException => "The requested operation or document format is unsupported.",
        SignInException or ArgumentException or InvalidOperationException or KeyNotFoundException => error.Message,
        _ => "Could not complete the document operation.",
    };
}
