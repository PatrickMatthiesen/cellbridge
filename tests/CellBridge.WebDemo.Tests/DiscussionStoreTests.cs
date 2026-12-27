using System.Text;
using CellBridge.Editors.AspNetCore;
using CellBridge.WebDemo;
using Microsoft.AspNetCore.DataProtection;

namespace CellBridge.WebDemo.Tests;

public sealed class DiscussionStoreTests
{
    [Fact]
    public async Task StoreReopensProtectedThreadsAndInboxAndRejectsConcurrentStaleWriters()
    {
        using var root = new ReviewTestDirectory();
        var first = Open(root);
        var second = Open(root);
        var key = new EditorDiscussionKey(Guid.NewGuid(), 1);
        var thread = Guid.NewGuid();
        var entered = new TaskCompletionSource(TaskCreationOptions.RunContinuationsAsynchronously);
        var release = new TaskCompletionSource(TaskCreationOptions.RunContinuationsAsynchronously);
        var a = first.TryCommitAsync(key, 0, Snapshot("first private message", 1), AuthorizeFirst, default).AsTask();
        await entered.Task.WaitAsync(TimeSpan.FromSeconds(10));
        var b = second.TryCommitAsync(key, 0, Snapshot("concurrent stale message", 1), Authorized, default).AsTask();
        Assert.Null(await second.ReadAsync(key, default));
        release.SetResult();
        Assert.Equal(EditorDiscussionCommit.Saved, await a);
        Assert.Equal(EditorDiscussionCommit.Conflict, await b);

        var storedFile = Assert.Single(Directory.GetFiles(root.Root, "*.bin"));
        Assert.DoesNotContain("first private message", Encoding.UTF8.GetString(await File.ReadAllBytesAsync(storedFile)));
        var reopened = Open(root);
        var snapshot = Assert.IsType<EditorDiscussionSnapshot>(await reopened.ReadAsync(key, default));
        Assert.Equal("first private message", Assert.Single(Assert.Single(snapshot.Threads).Messages).Text);
        var inbox = Assert.Single(await reopened.ReadInboxAsync("reviewer", default));
        Assert.Equal(key, inbox.Key);
        Assert.Equal(thread, Assert.Single(inbox.Notices).ThreadId);
        Assert.Empty(await reopened.ReadInboxAsync("unrelated-user", default));
        Assert.Null(await reopened.ReadAsync(key with { LifecycleGeneration = 2 }, default));
        await Assert.ThrowsAsync<UnauthorizedAccessException>(() =>
            reopened.TryCommitAsync(key, 1, Snapshot("revoked before publish", 2),
                _ => ValueTask.FromException(new UnauthorizedAccessException()), default).AsTask());
        var after = Assert.IsType<EditorDiscussionSnapshot>(await reopened.ReadAsync(key, default));
        Assert.Equal(1, after.Version);
        Assert.Empty(Directory.GetFiles(root.Root, "*.tmp"));

        EditorDiscussionSnapshot Snapshot(string text, long version) => new(version,
            [new(thread, new("version", 1, "Paragraph 1", Paragraph: 0), [new("Owner", text, DateTimeOffset.UnixEpoch, ["Reviewer"])])],
            [new(Guid.NewGuid(), thread, "reviewer", "mention", DateTimeOffset.UnixEpoch)]);

        async ValueTask AuthorizeFirst(CancellationToken cancellationToken)
        {
            entered.SetResult();
            await release.Task.WaitAsync(TimeSpan.FromSeconds(10), cancellationToken);
        }
    }

    [Fact]
    public void StoreRejectsADirectoryInThePublishedWebRoot()
    {
        using var root = new ReviewTestDirectory();
        Assert.Throws<InvalidOperationException>(() => new FileEditorDiscussionStore(
            new(Path.Combine(root.WebRoot, "review"), root.WebRoot), new EphemeralDataProtectionProvider()));
    }

    private static FileEditorDiscussionStore Open(ReviewTestDirectory root) =>
        new(new(root.Root, root.WebRoot), DataProtectionProvider.Create(root.KeyDirectory));

    private static ValueTask Authorized(CancellationToken _) => ValueTask.CompletedTask;
}
