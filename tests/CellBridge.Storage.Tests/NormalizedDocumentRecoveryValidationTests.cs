using System.Collections.Immutable;
using System.IO.Compression;
using CellBridge.AspNetCore;
using CellBridge.Storage;
using CellBridge.Storage.Abstractions;
using CellBridge.Storage.InMemory;
using CellBridge.TestFixtures;

namespace CellBridge.Storage.Tests;

public sealed class NormalizedDocumentRecoveryValidationTests
{
    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public async Task ReusingAnOlderMacroPackageKeepsItsAuthenticatedIndex(bool restore)
    {
        var content = new InMemoryContentStore();
        var source = new InMemoryDocumentRepository(content);
        var service = new CellBridgeDocumentService(new(source, content));
        var original = InertMacroOfficePackage.Create();
        var head = (await service.CreateAsync("/book.xlsm", original, TestActor.Value))!;
        var id = head.ResourceId;
        var snapshot = (await source.ExportDocumentAsync(id))!;
        var index = Assert.Single(snapshot.PackageIndexes);
        Assert.NotNull(index.MacroRelationshipScopeSha256);
        var older = index with
        {
            MacroRelationshipScopeSha256 = null,
            Entries = index.Entries.Select(entry => entry with
            {
                MacroContentTypes = null, MacroOfficeDocumentTarget = null, MacroRelationships = null, MacroMain = null,
            }).ToImmutableArray(),
        };
        var package = head.Package with { ZipIndexSha256 = older.ComputeDigest() };
        snapshot = Recount(snapshot with
        {
            Current = snapshot.Current with { Head = head with { Package = package } },
            ApplicationRevisions = [Assert.Single(snapshot.ApplicationRevisions) with { Package = package }],
            PackageIndexes = [older],
        });
        var target = new InMemoryDocumentRepository(content);
        await target.ImportRecoveryAsync(new([snapshot], []), new(Guid.NewGuid(), new string('a', 64), 1, 1));
        service = new CellBridgeDocumentService(new(target, content));
        var locks = new SharedDocumentLocks(service);
        Assert.True((await locks.ApplyAsync(id, HostLockOperation.Acquire, "host", TestActor.Value)).Success);
        var parts = InertMacroOfficePackage.ReadParts(original);
        parts[InertMacroOfficePackage.Worksheet] = [.. parts[InertMacroOfficePackage.Worksheet], (byte)' '];
        using var edit = new MemoryStream(InertMacroOfficePackage.WriteParts(parts));
        await service.SaveWholeFileAsync(id, edit, "edit", TestActor.Value, "host");
        if (!restore)
        {
            using var upload = new MemoryStream(original);
            await service.SaveWholeFileAsync(id, upload, "resubmit", TestActor.Value, "host");
        }
        Assert.True((await locks.ApplyAsync(id, HostLockOperation.Release, "host", TestActor.Value)).Success);
        if (restore)
            await service.RestoreRevisionAsync(id, 1, 2, "restore", TestActor.Value);
        var current = (await service.GetDocumentMetadataAsync(id, TestActor.Value)).Package;
        Assert.Equal(package.PackageDigest, current.PackageDigest);
        Assert.Equal(package.ZipIndexSha256, current.ZipIndexSha256);
        NormalizedDocumentRecovery.Validate((await target.ExportDocumentAsync(id))!, new());
    }

    [Fact]
    public async Task PackageRevisionLabelMustMatchItsSelectedLogicalRootEvenWhenItsBytesAndDigestAreUnchanged()
    {
        var snapshot = await SnapshotAsync();
        NormalizedDocumentRecovery.Validate(snapshot, new());
        var package = snapshot.Current.Head.Package;
        var forged = package with { Root = package.Root with { Revision = new(1, Guid.NewGuid()) } };
        var changed = snapshot with
        {
            Current = snapshot.Current with { Head = snapshot.Current.Head with { Package = forged } },
            ApplicationRevisions = snapshot.ApplicationRevisions.Select(revision => revision.RevisionNumber == forged.RevisionNumber
                ? revision with { Package = forged } : revision).ToImmutableArray(),
        };
        changed = Recount(changed);
        Assert.Equal(package.PackageDigest, forged.PackageDigest);
        Assert.Throws<StorageCorruptionException>(() => NormalizedDocumentRecovery.Validate(changed, new()));
    }
    [Fact]
    public async Task PureAdmissionChecksEveryHistoricalPackageAndOwnedObjectBeforeContentStaging()
    {
        var snapshot = await SnapshotAsync();
        var older = snapshot.ApplicationRevisions[0];
        var invalid = snapshot with { ApplicationRevisions = snapshot.ApplicationRevisions.SetItem(0,
            older with { Package = older.Package with { Length = 129L * 1024 * 1024 } }) };
        Assert.Throws<StorageQuotaExceededException>(() => NormalizedDocumentRecovery.Validate(invalid, new()));
        Assert.Throws<StorageQuotaExceededException>(() => NormalizedDocumentRecovery.Validate(snapshot, new() { MaxObjectBytes = 1 }));
    }

    [Fact]
    public async Task RemovingOrChangingAnIndexFailsBeforeReadingContent()
    {
        var snapshot = await SnapshotAsync();
        var index = snapshot.PackageIndexes[0];
        var entry = index.Entries[0];
        var badSlice = entry.LocalRecordSlices[0] with { OffsetInChunk = entry.LocalRecordSlices[0].OffsetInChunk + 1 };
        var changed = index with { Entries = index.Entries.SetItem(0, entry with
        {
            LocalRecordSlices = entry.LocalRecordSlices.SetItem(0, badSlice),
        }) };
        foreach (var indexes in new[] { snapshot.PackageIndexes.RemoveAt(0), snapshot.PackageIndexes.SetItem(0, changed) })
            Assert.Throws<StorageCorruptionException>(() => NormalizedDocumentRecovery.Validate(
                Recount(snapshot with { PackageIndexes = indexes }), new()));
    }

    [Fact]
    public async Task ReplacingOfficeContentCannotDropTheIndexOrClaimOpaqueHostAdmission()
    {
        var snapshot = await SnapshotAsync();
        var package = snapshot.Current.Head.Package;
        Assert.NotNull(package.ContentSha256);
        foreach (var opaque in new[] { false, true })
        {
            var stripped = package with { ZipIndexSha256 = null, IsOpaqueHostContent = opaque };
            var changed = Recount(snapshot with
            {
                Current = snapshot.Current with { Head = snapshot.Current.Head with { Package = stripped } },
                ApplicationRevisions = snapshot.ApplicationRevisions.Select(revision => revision.Package == package
                    ? revision with { Package = stripped } : revision).ToImmutableArray(),
                PackageIndexes = snapshot.PackageIndexes.Where(index => index.PackageDigest != package.PackageDigest).ToImmutableArray(),
            });
            Assert.Throws<StorageCorruptionException>(() => NormalizedDocumentRecovery.Validate(changed, new()));
        }
    }

    [Fact]
    public async Task ImportRederivesVerifiedEntryDigestsEvenIfIndexAndDescriptorAgree()
    {
        var content = new InMemoryContentStore();
        var snapshot = await SnapshotAsync(content);
        var package = snapshot.Current.Head.Package;
        var index = snapshot.PackageIndexes.Single(i => i.PackageDigest == package.PackageDigest);
        var forged = index with { Entries = index.Entries.SetItem(0, index.Entries[0] with { UncompressedSha256 = new string('0', 64) }) };
        var descriptor = package with { ZipIndexSha256 = forged.ComputeDigest() };
        var changed = Recount(snapshot with
        {
            Current = snapshot.Current with { Head = snapshot.Current.Head with { Package = descriptor } },
            ApplicationRevisions = snapshot.ApplicationRevisions.Select(revision => revision.Package == package
                ? revision with { Package = descriptor } : revision).ToImmutableArray(),
            PackageIndexes = snapshot.PackageIndexes.Replace(index, forged),
        });
        NormalizedDocumentRecovery.Validate(changed, new());
        var target = new InMemoryDocumentRepository(content);
        var receipt = new RecoveryReceipt(Guid.NewGuid(), new string('a', 64), 1, 1);
        await Assert.ThrowsAsync<StorageCorruptionException>(async () =>
            await target.ImportRecoveryAsync(new([changed], []), receipt));
        Assert.Equal(receipt, await target.ImportRecoveryAsync(new([snapshot], []), receipt));
    }

    [Fact]
    public async Task InternalRecoveryVerifiesContentAfterAnExtensionChangingRename()
    {
        var content = new InMemoryContentStore();
        var snapshot = await SnapshotAsync(content, rename: true);
        var target = new InMemoryDocumentRepository(content);
        var receipt = new RecoveryReceipt(Guid.NewGuid(), new string('b', 64), 1, 1);
        Assert.Equal(receipt, await target.ImportRecoveryAsync(new([snapshot], []), receipt));
        var recovered = (await target.ExportDocumentAsync(snapshot.Current.Head.ResourceId))!;
        Assert.Equal("/renamed.xlsx", recovered.Current.Head.Path);
        Assert.Equal(snapshot.Current.Head.Package, recovered.Current.Head.Package);
        Assert.Equal(2, recovered.PackageIndexes.Length);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task InternalRecoveryKeepsAnOpaqueImportReadableAfterItGetsAnOfficeExtension(bool reupload)
    {
        var content = new InMemoryContentStore();
        var repository = new InMemoryDocumentRepository(content);
        var service = new CellBridgeDocumentService(new(repository, content));
        var bytes = MinimalDocx.Create("uploaded as opaque content");
        var created = (await service.CreateAsync("/upload.bin", bytes, TestActor.Value))!;
        var renamed = await service.RenameDocumentAsync(created.ResourceId, "renamed.docx", TestActor.Value);
        Assert.Null(renamed.Package.ZipIndexSha256);
        if (reupload)
        {
            var locks = new SharedDocumentLocks(service);
            Assert.True((await locks.ApplyAsync(created.ResourceId, HostLockOperation.Acquire, "host", TestActor.Value)).Success);
            await service.SaveWholeFileAsync(created.ResourceId, new MemoryStream(MinimalDocx.Create("changed")),
                "replace", TestActor.Value, "host");
            await service.SaveWholeFileAsync(created.ResourceId, new MemoryStream(bytes), "revert", TestActor.Value, "host");
            Assert.True((await locks.ApplyAsync(created.ResourceId, HostLockOperation.Release, "host", TestActor.Value)).Success);
        }
        var snapshot = (await repository.ExportDocumentAsync(created.ResourceId))!;
        Assert.Equal(created.Package.PackageDigest, snapshot.Current.Head.Package.PackageDigest);
        Assert.Equal(reupload, snapshot.Current.Head.Package.ZipIndexSha256 is not null);

        var target = new InMemoryDocumentRepository(content);
        var receipt = new RecoveryReceipt(Guid.NewGuid(), new string('b', 64), 1, 1);
        Assert.Equal(receipt, await target.ImportRecoveryAsync(new([snapshot], []), receipt));
        Assert.Equal(bytes, await StorageTestDocuments.PackageAsync(new(target, content), renamed.Package));
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public async Task InternalRecoveryKeepsAnOpaqueZipAfterReplacementWithAPresentation(bool workbook)
    {
        using var files = new PortabilityTests.TemporaryFiles();
        var content = new InMemoryContentStore();
        var repository = new InMemoryDocumentRepository(content);
        var source = new StorageProvider(repository, content);
        var service = new CellBridgeDocumentService(source);
        var original = workbook ? MinimalXlsx.Create() : NotesArchive();
        var presentation = MinimalPptx.Create();
        var created = (await service.CreateAsync("/upload.bin", original, TestActor.Value))!;
        Assert.True(created.Package.IsOpaqueHostContent);
        Assert.Null(created.Package.ZipIndexSha256);
        await service.RenameDocumentAsync(created.ResourceId, "deck.pptx", TestActor.Value);
        var locks = new SharedDocumentLocks(service);
        Assert.True((await locks.ApplyAsync(created.ResourceId, HostLockOperation.Acquire, "host", TestActor.Value)).Success);
        using var replacement = new MemoryStream(presentation);
        await service.SaveWholeFileAsync(created.ResourceId, replacement, "replace", TestActor.Value, "host");
        Assert.True((await locks.ApplyAsync(created.ResourceId, HostLockOperation.Release, "host", TestActor.Value)).Success);

        var snapshot = (await repository.ExportDocumentAsync(created.ResourceId))!;
        Assert.Equal("/deck.pptx", snapshot.Current.Head.Path);
        Assert.False(snapshot.Current.Head.Package.IsOpaqueHostContent);
        Assert.NotNull(snapshot.Current.Head.Package.ZipIndexSha256);
        var target = new InMemoryDocumentRepository(content);
        var receipt = new RecoveryReceipt(Guid.NewGuid(), new string('b', 64), 1, 1);
        Assert.Equal(receipt, await target.ImportRecoveryAsync(new([snapshot], []), receipt));

        var restored = (await target.ExportDocumentAsync(created.ResourceId))!;
        var historical = Assert.Single(restored.ApplicationRevisions, revision => revision.RevisionNumber == created.Package.RevisionNumber);
        Assert.True(historical.Package.IsOpaqueHostContent);
        Assert.Null(historical.Package.ZipIndexSha256);
        var destination = new StorageProvider(target, content);
        Assert.Equal(presentation, await StorageTestDocuments.PackageAsync(destination, restored.Current.Head.Package));
        Assert.Equal(original, await StorageTestDocuments.PackageAsync(destination, historical.Package));

        var rejected = await Assert.ThrowsAsync<StorageCorruptionException>(() => new PortableArchive()
            .ExportAsync(source, files.Path("history.zip"), PortabilityTests.Context).AsTask());
        Assert.Equal("The proposed package does not match the document's file type.",
            Assert.IsType<InvalidDataException>(rejected.InnerException).Message);

        static byte[] NotesArchive()
        {
            using var output = new MemoryStream();
            using (var zip = new ZipArchive(output, ZipArchiveMode.Create, leaveOpen: true))
            using (var part = zip.CreateEntry("notes.txt").Open())
                part.Write("plain text"u8);
            return output.ToArray();
        }
    }

    private static async Task<NormalizedDocumentSnapshot> SnapshotAsync(InMemoryContentStore? content = null, bool rename = false)
    {
        content ??= new InMemoryContentStore();
        var repository = new InMemoryDocumentRepository(content);
        var service = new CellBridgeDocumentService(new(repository, content));
        var actor = new CellBridgeActor(new("recovery:owner", "owner", "Owner"), CanCreate: true);
        var head = (await service.CreateAsync("/root-validation.docx", MinimalDocx.Create("before"), actor))!;
        var locks = new SharedDocumentLocks(service);
        Assert.True((await locks.ApplyAsync(head.ResourceId, HostLockOperation.Acquire, "host", actor)).Success);
        using var replacement = new MemoryStream(MinimalDocx.Create("after"));
        await service.SaveWholeFileAsync(head.ResourceId, replacement, "replace", actor, "host");
        Assert.True((await locks.ApplyAsync(head.ResourceId, HostLockOperation.Release, "host", actor)).Success);
        if (rename) await service.RenameDocumentAsync(head.ResourceId, "renamed.xlsx", actor);
        return (await repository.ExportDocumentAsync(head.ResourceId))!;
    }
    private static NormalizedDocumentSnapshot Recount(NormalizedDocumentSnapshot snapshot) => snapshot with
    { Current = snapshot.Current with { Head = snapshot.Current.Head with { Counters = snapshot.Current.Head.Counters with
        { StoredBytes = NormalizedDocumentRecovery.StoredBytes(snapshot) } } } };
}
