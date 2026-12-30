using System.Threading.Channels;
using Microsoft.Extensions.Hosting;
using Microsoft.Extensions.Logging;

namespace CellBridge.AspNetCore;

// Keep a room on one worker. Under pressure retain the most recent refresh
// hints, since a single query can pick up several intervening publications.
internal sealed class OfficePublicationDispatcher(CellBridgeDocumentService documents,
    IOfficeRealTimeSessionStore sessions, TimeProvider time, ILogger<OfficePublicationDispatcher> logger)
    : BackgroundService
{
    private readonly record struct Pending(OfficeRealTimeServerNotification Notification, long Enqueued);

    private readonly Channel<Pending>[] queues = Enumerable.Range(0, 4)
        .Select(_ => Channel.CreateBounded<Pending>(new BoundedChannelOptions(64)
        {
            SingleReader = true,
            AllowSynchronousContinuations = false,
            FullMode = BoundedChannelFullMode.DropOldest,
        })).ToArray();

    public override Task StartAsync(CancellationToken cancellationToken)
    {
        documents.FilePublished += OnFilePublished;
        documents.ExcelCoauthorJoined += OnExcelCoauthorJoined;
        return base.StartAsync(cancellationToken);
    }

    public override Task StopAsync(CancellationToken cancellationToken)
    {
        StopEnqueuing();
        return base.StopAsync(cancellationToken);
    }

    public override void Dispose()
    {
        StopEnqueuing();
        base.Dispose();
    }

    private void StopEnqueuing()
    {
        documents.FilePublished -= OnFilePublished;
        documents.ExcelCoauthorJoined -= OnExcelCoauthorJoined;
        foreach (var queue in queues) queue.Writer.TryComplete();
    }

    private void OnFilePublished(OfficeFilePublication publication) =>
        Enqueue(OfficeRealTimeServerNotification.ForFilePublication(publication));

    private void OnExcelCoauthorJoined(Guid resourceId, long lifecycleGeneration) =>
        Enqueue(OfficeRealTimeServerNotification.ForExcelCoauthorJoined(resourceId, lifecycleGeneration));

    private void Enqueue(OfficeRealTimeServerNotification notification)
    {
        if (!notification.IsValid) return;
        var index = (uint)notification.Room.ResourceId.GetHashCode() % queues.Length;
        queues[index].Writer.TryWrite(new(notification, time.GetTimestamp()));
    }

    protected override Task ExecuteAsync(CancellationToken stoppingToken) =>
        Task.WhenAll(queues.Select(queue => DispatchAsync(queue.Reader, stoppingToken)));

    private async Task DispatchAsync(ChannelReader<Pending> reader, CancellationToken stoppingToken)
    {
        await foreach (var item in reader.ReadAllAsync(stoppingToken).ConfigureAwait(false))
        {
            if (stoppingToken.IsCancellationRequested) return;
            if (time.GetElapsedTime(item.Enqueued) >= TimeSpan.FromSeconds(30)) continue;
            try
            {
                using var deadline = CancellationTokenSource.CreateLinkedTokenSource(stoppingToken);
                deadline.CancelAfter(TimeSpan.FromSeconds(5));
                await sessions.PublishServerNotificationAsync(item.Notification, deadline.Token).ConfigureAwait(false);
            }
            catch (OperationCanceledException) when (stoppingToken.IsCancellationRequested) { return; }
            catch (Exception error)
            {
                // A notification failure cannot roll back a save. Never retry an
                // ambiguous Redis append or log provider messages or payloads.
                logger.LogWarning("Office RTC server notification failed with {ErrorType}.", error.GetType().Name);
            }
        }
    }
}
