using System.Buffers;
using System.IO.Compression;
using System.Xml;
using CellBridge.Storage.Abstractions;

namespace CellBridge.AspNetCore;

/// <summary>Validates package structure and expanded size before publication.</summary>
internal static class OfficePackageValidation
{
    internal static async ValueTask ValidateDocumentAsync(Stream content, string documentUrl,
        long maxExpandedBytes, CancellationToken cancellationToken)
    {
        cancellationToken.ThrowIfCancellationRequested();
        content.Position = 0;
        using var archive = new ZipArchive(content, ZipArchiveMode.Read, leaveOpen: true);
        var extension = Path.GetExtension(documentUrl).ToLowerInvariant();
        var mainPart = extension switch
        {
            ".docx" => "word/document.xml",
            ".xlsx" => "xl/workbook.xml",
            ".pptx" => "ppt/presentation.xml",
            _ => throw new InvalidDataException("The proposed file type is not supported."),
        };
        var hasConventionalPart = archive.GetEntry(mainPart) is not null;
        var findWorkbook = extension == ".xlsx" && !hasConventionalPart;
        if (archive.GetEntry(ExcelWorkbookPart.ContentTypes) is null || (!hasConventionalPart && !findWorkbook))
            throw new InvalidDataException("The proposed package does not match the document's file type.");

        long expanded = 0;
        const int blockSize = 64 * 1024;
        var buffer = ArrayPool<byte>.Shared.Rent(blockSize);
        try
        {
            foreach (var entry in archive.Entries)
            {
                cancellationToken.ThrowIfCancellationRequested();
                if (entry.Length > maxExpandedBytes - expanded)
                    throw new StorageQuotaExceededException("expanded package bytes", checked(expanded + entry.Length), maxExpandedBytes);
                await using var stream = entry.Open();
                int read;
                while ((read = await stream.ReadAsync(buffer.AsMemory(0, blockSize), cancellationToken)) != 0)
                {
                    cancellationToken.ThrowIfCancellationRequested();
                    expanded = checked(expanded + read);
                    StorageLimits.Check("expanded package bytes", expanded, maxExpandedBytes);
                }
            }
        }
        finally { ArrayPool<byte>.Shared.Return(buffer, clearArray: true); }

        if (findWorkbook)
            ValidateRelocatedWorkbook(archive, maxExpandedBytes, cancellationToken);
    }

    private static void ValidateRelocatedWorkbook(ZipArchive archive, long maxExpandedBytes,
        CancellationToken cancellationToken)
    {
        var part = ExcelWorkbookPart.Find(OpenPart, cancellationToken);
        try
        {
            using var workbook = OpenPart(part);
            if (workbook.MoveToContent() != XmlNodeType.Element || workbook.LocalName != "workbook" ||
                workbook.NamespaceURI != ExcelWorkbookPart.WorkbookNamespace)
                throw new InvalidDataException($"'{part}' is not an OOXML workbook part.");
            while (workbook.Read())
            {
                cancellationToken.ThrowIfCancellationRequested();
                if (workbook.Depth > 128)
                    throw new InvalidDataException("The workbook XML exceeds the nesting limit.");
            }
        }
        catch (XmlException error)
        {
            throw new InvalidDataException($"'{part}' contains invalid workbook XML.", error);
        }

        XmlReader OpenPart(string name)
        {
            cancellationToken.ThrowIfCancellationRequested();
            ZipArchiveEntry? partEntry = null;
            foreach (var entry in archive.Entries)
            {
                if (!string.Equals(entry.FullName, name, StringComparison.OrdinalIgnoreCase))
                    continue;
                if (partEntry is not null)
                    throw new InvalidDataException($"The workbook contains duplicate parts named '{name}'.");
                partEntry = entry;
            }
            if (partEntry is null)
                throw new InvalidDataException($"The workbook is missing '{name}'.");

            return XmlReader.Create(partEntry.Open(), new XmlReaderSettings
            {
                CloseInput = true,
                DtdProcessing = DtdProcessing.Prohibit,
                XmlResolver = null,
                MaxCharactersInDocument = maxExpandedBytes,
            });
        }
    }
}
