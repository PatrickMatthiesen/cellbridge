using System.Collections.Immutable;
using System.Data.Common;
using System.Text.Json;
using CellBridge.AspNetCore;
using CellBridge.FssHttpB;
using CellBridge.Storage;
using CellBridge.Storage.Abstractions;
using CellBridge.TestFixtures;
using Microsoft.EntityFrameworkCore.Diagnostics;

namespace CellBridge.Tests;

public static class CoherentPartitionMappingScenario
{
    public static async Task RunAsync(StorageProvider provider, Func<IInterceptor[], IDocumentRepository> observed)
    {
        var actor = new CellBridgeActor(new("mapping-snapshot:owner", "mapping-owner", "Mapping owner"), CanCreate: true);
        var service = new CellBridgeDocumentService(provider);
        var originalBytes = MinimalDocx.Create("mapping snapshot before");
        var initialHead = await service.CreateAsync("/mapping-snapshot-" + Guid.NewGuid().ToString("N") + ".docx", originalBytes, actor)
            ?? throw new InvalidOperationException("The mapping snapshot document was not created.");
        var acquiredLock = await new SharedDocumentLocks(service).ApplyAsync(initialHead.ResourceId,
            HostLockOperation.Acquire, "mapping-snapshot-host-token", actor);
        Assert.True(acquiredLock.Success, "The fixture must acquire the document's host lock before its whole-file save.");
        var hostLockToken = acquiredLock.WriteToken?.LockToken
            ?? throw new InvalidOperationException("The acquired host lock did not return its write token.");
        var request = new PartitionReadRequest(0) { IncludeCatalog = true, IncludeMappings = true };
        var oldRead = await provider.Documents.ReadPartitionAsync(initialHead.ResourceId, request)
            ?? throw new InvalidOperationException("The original partition could not be read.");
        Assert.NotEmpty(oldRead.Elements);
        Assert.NotEmpty(oldRead.Mappings);
        Assert.Equal(initialHead.ResourceId, oldRead.Current.ResourceId);
        Assert.Equal(initialHead.LifecycleGeneration, oldRead.Current.LifecycleGeneration);

        ulong acceptedRevisionNumber = 0;
        var commands = new Commands(async () =>
        {
            using var replacement = new MemoryStream(MinimalDocx.Create("mapping snapshot after"));
            var saved = await service.SaveWholeFileAsync(initialHead.ResourceId, replacement, "mapping-snapshot-update", actor, hostLockToken);
            Assert.False(saved.IsReplay);
            acceptedRevisionNumber = saved.Revision.RevisionNumber;
        });
        var transactions = new Transactions();
        var repository = observed([commands, transactions]);
        var selected = await repository.ReadPartitionAsync(initialHead.ResourceId, request)
            ?? throw new InvalidOperationException("The observed partition could not be read.");

        Assert.True(commands.Injected, "The concurrent save must run after the catalogue reader and before mapping selection.");
        Assert.Equal(oldRead.Current, selected.Current);
        Assert.Equal(oldRead.Partition, selected.Partition);
        Assert.Equal(Canonical(oldRead.Elements), Canonical(selected.Elements));
        Assert.Equal(Canonical(oldRead.Mappings), Canonical(selected.Mappings));
        Assert.Equal(1, transactions.Started);
        Assert.Equal(1, transactions.Committed);
        AssertNoPartitionSequenceOnlySelect(commands.Items);

        var current = await provider.Documents.ReadPartitionAsync(initialHead.ResourceId, request)
            ?? throw new InvalidOperationException("The updated partition could not be read.");
        Assert.Equal(acceptedRevisionNumber, current.Current.LatestRevisionNumber);
        Assert.True(current.Current.StateVersion > oldRead.Current.StateVersion);
        Assert.True(current.Partition.PublicationSequence > oldRead.Partition.PublicationSequence);
        Assert.NotEqual(oldRead.Partition.StorageIndex, current.Partition.StorageIndex);
        Assert.NotEqual(string.Join("\n", Canonical(oldRead.Mappings)), string.Join("\n", Canonical(current.Mappings)));
        Assert.NotEqual(string.Join("\n", Canonical(oldRead.Elements)), string.Join("\n", Canonical(current.Elements)));

        static string[] Canonical<T>(IEnumerable<T> values) => values.Select(value => JsonSerializer.Serialize(value)).Order(StringComparer.Ordinal).ToArray();
    }

    private static void AssertNoPartitionSequenceOnlySelect(IReadOnlyCollection<(string Sql, bool InTransaction)> commands)
    {
        var partitionSelects = commands.Where(command => command.Sql.Contains("repository_partitions", StringComparison.OrdinalIgnoreCase)).ToArray();
        Assert.Single(partitionSelects);
        Assert.False(IsSequenceOnlyProjection(partitionSelects[0].Sql));
    }

    private static bool IsSequenceOnlyProjection(string sql)
    {
        var select = sql.IndexOf("SELECT", StringComparison.OrdinalIgnoreCase);
        var from = sql.IndexOf("FROM", select + 6, StringComparison.OrdinalIgnoreCase);
        if (select < 0 || from < 0) return false;
        var projection = sql[(select + 6)..from].Trim();
        projection = System.Text.RegularExpressions.Regex.Replace(projection, @"^TOP\s*\(?\s*\d+\s*\)?\s*", "",
            System.Text.RegularExpressions.RegexOptions.IgnoreCase);
        if (projection.Contains(',')) return false;
        var alias = projection.IndexOf(" AS ", StringComparison.OrdinalIgnoreCase);
        if (alias >= 0) projection = projection[..alias].Trim();
        var column = projection[(projection.LastIndexOf('.') + 1)..].Trim().Trim('[', ']', '"', '`');
        return string.Equals(column, "Sequence", StringComparison.OrdinalIgnoreCase);
    }

    private sealed class Commands(Func<Task> inject) : DbCommandInterceptor
    {
        public List<(string Sql, bool InTransaction)> Items { get; } = [];
        public bool Injected;

        public override ValueTask<InterceptionResult<DbDataReader>> ReaderExecutingAsync(DbCommand command, CommandEventData eventData,
            InterceptionResult<DbDataReader> result, CancellationToken cancellationToken = default)
        {
            Items.Add((command.CommandText, command.Transaction is not null));
            return ValueTask.FromResult(result);
        }

        public override async ValueTask<DbDataReader> ReaderExecutedAsync(DbCommand command, CommandExecutedEventData eventData,
            DbDataReader result, CancellationToken cancellationToken = default)
        {
            if (!Injected && command.CommandText.Contains("repository_elements", StringComparison.OrdinalIgnoreCase) &&
                command.CommandText.Contains("repository_visibility", StringComparison.OrdinalIgnoreCase))
            {
                Injected = true;
                try { await inject(); }
                catch { await result.DisposeAsync(); throw; }
            }
            return result;
        }
    }

    private sealed class Transactions : DbTransactionInterceptor
    {
        public int Started;
        public int Committed;

        public override ValueTask<DbTransaction> TransactionStartedAsync(DbConnection connection, TransactionEndEventData eventData,
            DbTransaction result, CancellationToken cancellationToken = default)
        {
            Started++;
            return ValueTask.FromResult(result);
        }

        public override Task TransactionCommittedAsync(DbTransaction transaction, TransactionEndEventData eventData,
            CancellationToken cancellationToken = default)
        {
            Committed++;
            return Task.CompletedTask;
        }
    }
}

public static class PartitionSerialRangeScenario
{
    public static async Task RunAsync(StorageProvider provider, Func<IInterceptor[], IDocumentRepository> observed)
    {
        var actor = new SubjectIdentity("serial-ranges:owner", "serial-owner", "Serial range owner");
        var id = Guid.NewGuid();
        var seed = await IndexedDocumentPublicationBuilder.CreateAsync(id, "/serial-ranges.docx", MinimalDocx.Create(),
            DocumentSecurity.Create(actor), provider.Content, provider.Limits);
        var file = seed.Partitions.Single(part => part.After.Kind == 0);
        var metadata = seed.Partitions.Single(part => part.After.Kind == 1);
        var editors = seed.Partitions.Single(part => part.After.Kind == 2);
        var serialNamespace = Guid.NewGuid();
        var otherNamespace = Guid.NewGuid();
        var blob = StorageManifestBuilder.BuildObjectDataBlobDataElement(new(1, id), new(serialNamespace, 37), [0xA5]);
        using var blobInput = new MemoryStream(blob.Data!);
        var payload = await provider.Content.WriteAsync(blobInput);
        const ulong signedBoundary = long.MaxValue;
        var zero = Element(9, serialNamespace, 0);
        var otherZero = Element(11, otherNamespace, 0);
        var lower = Element(7, serialNamespace, signedBoundary);
        var upper = Element(5, serialNamespace, signedBoundary + 1);
        var upperTie = Element(4, serialNamespace, signedBoundary + 1);
        var beforeMax = Element(3, serialNamespace, ulong.MaxValue - 1);
        var max = Element(2, serialNamespace, ulong.MaxValue);
        var replacement = Element(8, serialNamespace, ulong.MaxValue);
        var gap = Element(1, serialNamespace, 37);
        var explicitOnly = Element(12, serialNamespace, 40);
        var other = Element(6, otherNamespace, signedBoundary);
        metadata = WithElements(metadata, [upper, zero, max, other, gap, beforeMax, lower, upperTie, otherZero, explicitOnly]);
        editors = WithElements(editors, [Element(10, serialNamespace, ulong.MaxValue)]);
        Assert.True((await provider.Documents.CreateAsync(seed with
        {
            Partitions = [file, metadata, editors],
            InitialRevision = seed.InitialRevision with { Partitions = [file.After, metadata.After] }
        })).Created);

        var control = Assert.IsType<DocumentControlRead>(await provider.Documents.ReadControlAsync(id));
        var head = control.Head;
        var next = metadata.After with { PublicationSequence = metadata.After.PublicationSequence + 1 };
        var scope = metadata.EffectiveChanges.Scope;
        var edit = new PreparedPartitionPublication(metadata.After, next, [replacement], [max.Id], [], [], [],
            IndexedDocumentGraph.Difference(scope, metadata.After.PublicationSequence, next.PublicationSequence, [], []));
        var admission = new DocumentActorAdmission(actor, id, head.LifecycleGeneration, null, head.Security.AccessFor(actor.Subject))
            { AuthorityGeneration = head.AuthorityGeneration, StateVersion = head.StateVersion };
        var fence = new DocumentPublicationFence(head.LifecycleGeneration, head.AuthorityGeneration,
            control.Coordination.Generation, head.StateVersion, head.ContentVersion, []);
        var receipt = new DocumentOperationReceipt(new(head.LifecycleGeneration, SaveOperationFamily.Protocol, 1, "replace-serial"),
            "replace-serial", actor.Subject, head.ContentVersion, head.LatestRevisionNumber, null, null);
        Assert.Equal(PublicationStatus.Accepted, (await provider.Documents.PublishAsync(new(id, admission, fence, receipt, [edit]))).Status);

        var ranges = ImmutableArray.Create(
            new GraphSerialRange(serialNamespace, ulong.MaxValue, ulong.MaxValue),
            new GraphSerialRange(otherNamespace, signedBoundary, signedBoundary),
            new GraphSerialRange(serialNamespace, signedBoundary, signedBoundary + 1),
            new GraphSerialRange(serialNamespace, signedBoundary + 1, ulong.MaxValue - 1),
            new GraphSerialRange(serialNamespace, ulong.MaxValue, ulong.MaxValue),
            new GraphSerialRange(serialNamespace, 0, 0),
            new GraphSerialRange(otherNamespace, 0, 0),
            new GraphSerialRange(serialNamespace, 38, 36));
        var commands = new SerialProjectionCommands();
        var repository = observed([commands]);
        var request = new PartitionReadRequest(1) { ElementIds = [explicitOnly.Id, zero.Id, explicitOnly.Id] };
        var expected = new[] { explicitOnly, zero, replacement, other, lower, upperTie, upper, beforeMax, otherZero };
        var separate = (await ReadAsync(request)).Elements.ToList();
        foreach (var range in ranges)
            separate.AddRange((await ReadAsync(new(1) { SerialRanges = [range] })).Elements);
        Assert.Equal(ranges.Length + 1, commands.Items.Count);
        Assert.Equal(expected.Select(Canonical), separate.DistinctBy(element => element.Id).Select(Canonical));

        var absent = new GraphSerialRange(Guid.NewGuid(), 0, ulong.MaxValue);
        var batch = request with
        {
            SerialRanges = ranges.InsertRange(2, Enumerable.Repeat(absent, 2200)),
            ElementIds = request.ElementIds.AddRange(Enumerable.Range(1, 2200).Select(value => new ExtendedId((uint)value, absent.Namespace))),
        };
        commands.Items.Clear();
        var current = await ReadAsync(batch);
        Assert.Equal(next.PublicationSequence, current.Partition.PublicationSequence);
        Assert.Equal(expected.Select(Canonical), current.Elements.Select(Canonical));
        Assert.Single(commands.Items);
        Assert.InRange(commands.Items[0].Parameters, 1, 8);
        Assert.True(commands.Items[0].InTransaction);

        commands.Items.Clear();
        var rangesOnly = await ReadAsync(batch with { ElementIds = [] });
        Assert.Equal(new[] { replacement, other, lower, upperTie, upper, beforeMax, zero, otherZero }.Select(Canonical),
            rangesOnly.Elements.Select(Canonical));
        Assert.Single(commands.Items);

        commands.Items.Clear();
        var historical = await ReadAsync(batch with { RevisionNumber = seed.InitialRevision.RevisionNumber });
        expected[2] = max;
        Assert.Equal(metadata.After.PublicationSequence, historical.Partition.PublicationSequence);
        Assert.Equal(current.Current.StateVersion, historical.Current.StateVersion);
        Assert.Equal(expected.Select(Canonical), historical.Elements.Select(Canonical));
        Assert.Single(commands.Items);

        commands.Items.Clear();
        var catalog = await ReadAsync(batch with { IncludeCatalog = true });
        Assert.Equal(catalog.Partition.ElementCount, catalog.Elements.Length);
        Assert.Contains(catalog.Elements, element => element.Id == gap.Id);
        Assert.Single(commands.Items);

        commands.Items.Clear();
        var singleton = await ReadAsync(new(1) { ElementIds = [zero.Id] });
        Assert.Equal(Canonical(zero), Canonical(Assert.Single(singleton.Elements)));
        Assert.Single(commands.Items);

        commands.Items.Clear();
        Assert.Empty((await ReadAsync(new(1))).Elements);
        Assert.Empty(commands.Items);

        GraphElementState Element(uint value, Guid ns, ulong serial) =>
            new(new(value, id), (uint)blob.DataElementType, new(ns, serial), payload) { MappingSerials = [] };
        async Task<PartitionRead> ReadAsync(PartitionReadRequest selection) =>
            Assert.IsType<PartitionRead>(await repository.ReadPartitionAsync(id, selection));
        static string Canonical(GraphElementState element) => JsonSerializer.Serialize(element);
        static PreparedPartitionPublication WithElements(PreparedPartitionPublication part, ImmutableArray<GraphElementState> added) =>
            part with { AddedElements = added, After = part.After with
                { ElementCount = added.Length, ElementBytes = added.Sum(element => element.Payload.Length) } };
    }

    private sealed class SerialProjectionCommands : DbCommandInterceptor
    {
        internal List<(int Parameters, bool InTransaction)> Items { get; } = [];

        public override ValueTask<InterceptionResult<DbDataReader>> ReaderExecutingAsync(DbCommand command, CommandEventData eventData,
            InterceptionResult<DbDataReader> result, CancellationToken cancellationToken = default)
        {
            if (command.CommandText.Contains("repository_elements", StringComparison.OrdinalIgnoreCase) &&
                command.CommandText.Contains("repository_visibility", StringComparison.OrdinalIgnoreCase))
                Items.Add((command.Parameters.Count, command.Transaction is not null));
            return ValueTask.FromResult(result);
        }
    }
}
