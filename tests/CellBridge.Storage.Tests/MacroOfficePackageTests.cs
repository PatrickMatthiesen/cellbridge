using System.Text;
using CellBridge.AspNetCore;
using CellBridge.FssHttpB;
using CellBridge.Storage;
using CellBridge.Storage.Abstractions;
using CellBridge.TestFixtures;

namespace CellBridge.Storage.Tests;

public sealed class MacroOfficePackageTests
{
    [Theory]
    [InlineData(".xlsm", ".xlsx", "xl/worksheets/sheet1.xml")]
    [InlineData(".docm", ".docx", "word/document.xml")]
    [InlineData(".pptm", ".pptx", "ppt/slides/slide1.xml")]
    public async Task HostAcceptsMatchingFormatAndRetainsVbaAcrossStructuredSaveAndPortableRecovery(
        string extension, string standardExtension, string editedPart)
    {
        var source = StorageTestDocuments.Memory();
        var service = new CellBridgeDocumentService(source);
        var bytes = InertMacroOfficePackage.Create(extension);
        var original = Assert.IsType<DocumentHead>(await service.CreateAsync("/shared/Report" + extension, bytes, TestActor.Value));
        Assert.Equal(bytes, await StorageTestDocuments.PackageAsync(source, original.Package));
        await Assert.ThrowsAsync<InvalidDataException>(() =>
            service.CreateAsync("/shared/Wrong" + standardExtension, bytes, TestActor.Value).AsTask());
        await Assert.ThrowsAsync<InvalidDataException>(() =>
            service.CreateAsync("/shared/Opaque" + extension, "plain bytes"u8.ToArray(), TestActor.Value).AsTask());
        await Assert.ThrowsAsync<DocumentOperationLockException>(() =>
            service.RenameDocumentAsync(original.ResourceId, "Report" + standardExtension, TestActor.Value).AsTask());

        var parts = InertMacroOfficePackage.ReadParts(bytes);
        parts[editedPart] = [.. parts[editedPart], .. " <!-- structured edit -->"u8];
        var candidate = InertMacroOfficePackage.WriteParts(parts);
        var save = await SaveAsync(service, original, candidate, 1);
        Assert.Single(save.AcceptedSaves);
        var reopened = await StorageTestDocuments.PackageAsync(source, save.State.Package);
        Assert.Equal(candidate, reopened);
        var reopenedParts = InertMacroOfficePackage.ReadParts(reopened);
        foreach (var (name, entry) in InertMacroOfficePackage.ReadParts(bytes).Where(part => part.Key != editedPart))
            Assert.Equal(entry, reopenedParts[name]);

        using var files = new PortabilityTests.TemporaryFiles();
        var target = StorageTestDocuments.Memory();
        await new PortableArchive().MigrateAsync(source, target, files.Path("macro.zip"), PortabilityTests.Context);
        var recovered = Assert.IsType<ChunkMapStream>(await target.Packages.OpenReadAsync(save.State.Package));
        await using (recovered)
        {
            Assert.Equal(extension, recovered.ZipIndex?.MacroPackage?.Extension);
            using var output = new MemoryStream();
            await recovered.CopyToAsync(output);
            Assert.Equal(candidate, output.ToArray());
        }
    }

    [Theory]
    [InlineData("content type")]
    [InlineData("main root")]
    [InlineData("root target")]
    [InlineData("missing root relationships")]
    [InlineData("missing project target")]
    public async Task RejectsMacroPackageWithMismatchedMetadata(string fault)
    {
        var parts = InertMacroOfficePackage.ReadParts(InertMacroOfficePackage.Create());
        switch (fault)
        {
            case "content type":
                parts["[Content_Types].xml"] = Replace(parts["[Content_Types].xml"], "ms-excel.sheet.macroEnabled.main+xml",
                    "ms-excel.template.macroEnabled.main+xml");
                break;
            case "main root":
                parts["xl/workbook.xml"] = "<workbook xmlns='urn:wrong'/>"u8.ToArray();
                break;
            case "root target":
                parts["_rels/.rels"] = Replace(parts["_rels/.rels"], "xl/workbook.xml", "xl/worksheets/sheet1.xml");
                break;
            case "missing root relationships":
                parts.Remove("_rels/.rels");
                break;
            case "missing project target":
                parts.Remove(InertMacroOfficePackage.WorkbookProject);
                break;
        }
        using var candidate = new MemoryStream(InertMacroOfficePackage.WriteParts(parts));
        await Assert.ThrowsAsync<InvalidDataException>(() =>
            OfficePackageValidation.ValidateDocumentAsync(candidate, "/report.xlsm", 1024 * 1024, default).AsTask());
    }

    [Fact]
    public async Task RecoveryRejectsAnIndexedMacroPackageUnderAnotherExtension()
    {
        var provider = StorageTestDocuments.Memory();
        var service = new CellBridgeDocumentService(provider);
        var head = Assert.IsType<DocumentHead>(await service.CreateAsync("/shared/Report.xlsm",
            InertMacroOfficePackage.Create(), TestActor.Value));
        var snapshot = Assert.IsType<NormalizedDocumentSnapshot>(await provider.Documents.ExportDocumentAsync(head.ResourceId));
        var mislabeled = snapshot with { Current = snapshot.Current with { Head = head with { Path = "/shared/Report.xlsx" } } };
        var source = new NormalizedSnapshotGraphSource(mislabeled, provider.Content, provider.Limits);
        await Assert.ThrowsAsync<StorageCorruptionException>(() => source.VerifyPackagesAsync().AsTask());
        await Assert.ThrowsAsync<StorageCorruptionException>(() => source.VerifyPackagesAsync(portableEntryLimit: 256).AsTask());
    }

    [Fact]
    public async Task WholeFileSaveAcceptsAnUnchangedVbaProjectWithAnEditedWorksheet()
    {
        var bytes = InertMacroOfficePackage.Create();
        var parts = InertMacroOfficePackage.ReadParts(bytes);
        parts[InertMacroOfficePackage.Worksheet] = [.. parts[InertMacroOfficePackage.Worksheet], .. "<!-- edited -->"u8];
        var changed = InertMacroOfficePackage.WriteParts(parts);
        var provider = StorageTestDocuments.Memory();
        var service = new CellBridgeDocumentService(provider);
        var created = Assert.IsType<DocumentHead>(await service.CreateAsync("/shared/Book.xlsm", bytes, TestActor.Value));
        Assert.True((await new SharedDocumentLocks(service).ApplyAsync(created.ResourceId,
            HostLockOperation.Acquire, "write", TestActor.Value)).Success);
        using var candidate = new MemoryStream(changed);
        var saved = await service.SaveWholeFileAsync(created.ResourceId, candidate, "cell-save", TestActor.Value, "write");
        Assert.Equal(changed, await StorageTestDocuments.PackageAsync(provider, saved.Revision.Package));
    }

    [Fact]
    public async Task RejectsStandardWorkbookWithMacroExtensionAndAllowsMacroFormatWithoutAProject()
    {
        using var standard = new MemoryStream(MinimalXlsx.Create());
        await Assert.ThrowsAsync<InvalidDataException>(() =>
            OfficePackageValidation.ValidateDocumentAsync(standard, "/report.xlsm", 1024 * 1024, default).AsTask());
        using var macro = new MemoryStream(InertMacroOfficePackage.Create(includeProject: false));
        await OfficePackageValidation.ValidateDocumentAsync(macro, "/report.XLSM", 1024 * 1024, default);
    }

    [Theory]
    [InlineData("replace VBA")]
    [InlineData("remove VBA")]
    [InlineData("introduce VBA")]
    [InlineData("change VBA relationship")]
    [InlineData("edit signed package")]
    public async Task RejectsUnsafeStructuredAndWholeFileSavesBeforePublishing(string mutation)
    {
        var bytes = InertMacroOfficePackage.Create(signed: mutation == "edit signed package",
            includeProject: mutation != "introduce VBA");
        var parts = InertMacroOfficePackage.ReadParts(bytes);
        switch (mutation)
        {
            case "replace VBA":
                parts[InertMacroOfficePackage.WorkbookProject] = "different inert bytes"u8.ToArray();
                break;
            case "remove VBA":
                parts = InertMacroOfficePackage.ReadParts(InertMacroOfficePackage.Create(includeProject: false));
                break;
            case "introduce VBA":
                parts = InertMacroOfficePackage.ReadParts(InertMacroOfficePackage.Create());
                break;
            case "change VBA relationship":
                parts[InertMacroOfficePackage.WorkbookRelationships] =
                    Replace(parts[InertMacroOfficePackage.WorkbookRelationships], "Id=\"project\"", "Id=\"renamed\"");
                break;
            case "edit signed package":
                parts[InertMacroOfficePackage.Worksheet] = [.. parts[InertMacroOfficePackage.Worksheet], .. "<!-- edited -->"u8];
                break;
        }
        var candidate = InertMacroOfficePackage.WriteParts(parts);
        var provider = StorageTestDocuments.Memory();
        var service = new CellBridgeDocumentService(provider);
        var head = Assert.IsType<DocumentHead>(await service.CreateAsync("/shared/Book.xlsm", bytes, TestActor.Value));
        var save = await SaveAsync(service, head, candidate, 1);
        Assert.Equal((ulong)CellErrorCode.InvalidObject, Assert.Single(save.Response.SubResponses).Error!.ErrorCode);
        Assert.Empty(save.AcceptedSaves);
        Assert.True((await new SharedDocumentLocks(service).ApplyAsync(head.ResourceId,
            HostLockOperation.Acquire, "write", TestActor.Value)).Success);
        using var staged = new MemoryStream(candidate);
        await Assert.ThrowsAsync<InvalidDataException>(() => service.SaveWholeFileAsync(
            head.ResourceId, staged, "unsafe", TestActor.Value, "write").AsTask());
        var latest = await service.GetDocumentMetadataAsync(head.ResourceId, TestActor.Value);
        Assert.Equal(head.Package, latest.Package);
        Assert.Equal(bytes, await StorageTestDocuments.PackageAsync(provider, latest.Package));
    }

    private static async Task<CellExecution> SaveAsync(CellBridgeDocumentService service, DocumentHead head,
        byte[] candidate, int number)
    {
        var graph = await StorageTestDocuments.GraphAsync(service, head);
        var request = SyntheticWorkload.Save(graph, candidate, "full", number, new Random(number));
        return await service.ExecuteAsync(head.ResourceId, DocumentPartitionKind.FileContents, request,
            new Dictionary<string, string>(), TestActor.Value);
    }

    private static byte[] Replace(byte[] value, string oldText, string newText) =>
        Encoding.UTF8.GetBytes(Encoding.UTF8.GetString(value).Replace(oldText, newText, StringComparison.Ordinal));
}
