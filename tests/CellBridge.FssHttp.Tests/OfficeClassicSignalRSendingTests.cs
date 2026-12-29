using System.Globalization;
using System.Net.WebSockets;
using System.Text.Json;
using CellBridge.AspNetCore;

namespace CellBridge.FssHttp.Tests;

public sealed class OfficeClassicSignalRSendingTests
{
    [Fact]
    public async Task Keepalive_is_one_final_text_frame()
    {
        using var socket = new RecordingSocket(recordPayload: true);
        using var sender = CreateSender(socket);

        await sender.SendKeepAliveAsync(CancellationToken.None);

        Assert.Equal((2, WebSocketMessageType.Text, true), Assert.Single(socket.Frames));
        Assert.True(socket.Payload!.GetBuffer().AsSpan(0, 2).SequenceEqual("{}"u8));
    }

    [Fact]
    public async Task Long_escaped_presence_state_and_invocation_id_round_trip_across_frames()
    {
        using var socket = new RecordingSocket(recordPayload: true);
        using var sender = CreateSender(socket);
        const string prefix = "{\"text\":\"";
        // Put a surrogate pair across a string-segment boundary.
        string state = prefix + new string('<', 1023 - prefix.Length) + "\U0001F600\\t\\\\\\\"" +
            new string('<', 32 * 1024) + "\"}";
        string id = new('<', 30 * 1024);
        Dictionary<string, string> presence = new() { ["client"] = state };

        await sender.SendResultAsync(id, presence, CancellationToken.None);

        AssertFragmentedMessage(socket.Frames);
        var payload = socket.Payload!;
        using var json = JsonDocument.Parse(payload.GetBuffer().AsMemory(0, (int)payload.Length));
        Assert.Equal(id, json.RootElement.GetProperty("I").GetString());
        Assert.Equal(state, json.RootElement.GetProperty("R").GetProperty("client").GetString());
    }

    [Fact]
    public async Task A_long_numeric_invocation_id_retains_its_json_number_and_digits()
    {
        using var socket = new RecordingSocket(recordPayload: true);
        using var sender = CreateSender(socket);
        string id = new('1', 64 * 1024 - 100);
        using var numericId = JsonDocument.Parse(id);

        await sender.SendVoidResultAsync(numericId.RootElement, CancellationToken.None);

        var payload = socket.Payload!;
        using var json = JsonDocument.Parse(payload.GetBuffer().AsMemory(0, (int)payload.Length));
        var resultId = json.RootElement.GetProperty("I");
        Assert.Equal(JsonValueKind.Number, resultId.ValueKind);
        Assert.Equal(id, resultId.GetRawText());
    }

    [Fact]
    public async Task Exact_byte_limit_is_sent_and_one_extra_byte_sends_no_frames()
    {
        using var socket = new RecordingSocket();
        using var sender = CreateSender(socket);
        using var numericId = JsonDocument.Parse("7");
        const int limit = 16 * 1024 * 1024;
        string[] keys = Enumerable.Range(0, 257).Select(i => i.ToString("D3", CultureInfo.InvariantCulture)).ToArray();
        var presence = keys.ToDictionary(key => key, _ => "{\"v\":\"\"}");
        int textBytes = limit - JsonSerializer.SerializeToUtf8Bytes(new { I = numericId.RootElement, R = presence }).Length;
        string state = "{\"v\":\"" + new string('x', textBytes / keys.Length) + "\"}";
        foreach (string key in keys) presence[key] = state;
        presence[keys[0]] = state.Insert(state.Length - 2, new string('x', textBytes % keys.Length));

        await sender.SendResultAsync(numericId.RootElement, presence, CancellationToken.None);

        AssertFragmentedMessage(socket.Frames);
        Assert.Equal(limit, socket.Frames.Sum(frame => frame.Length));
        socket.Frames.Clear();
        presence[keys[0]] = presence[keys[0]].Insert(state.Length - 2, "x");

        await Assert.ThrowsAsync<WebSocketException>(() =>
            sender.SendResultAsync(numericId.RootElement, presence, CancellationToken.None));

        Assert.Empty(socket.Frames);
        await sender.SendKeepAliveAsync(CancellationToken.None);
        Assert.Equal((2, WebSocketMessageType.Text, true), Assert.Single(socket.Frames));
    }

    [Fact]
    public async Task A_fragmented_message_holds_the_send_lock_and_a_canceled_waiter_sends_nothing()
    {
        using var deadline = new CancellationTokenSource(TimeSpan.FromSeconds(10));
        using var waiting = new CancellationTokenSource();
        var firstFrame = new TaskCompletionSource(TaskCreationOptions.RunContinuationsAsynchronously);
        var releaseFrame = new TaskCompletionSource(TaskCreationOptions.RunContinuationsAsynchronously);
        using var socket = new RecordingSocket
        {
            AfterFrame = (count, token) =>
            {
                if (count != 1) return Task.CompletedTask;
                firstFrame.SetResult();
                return releaseFrame.Task.WaitAsync(token);
            },
        };
        using var sender = CreateSender(socket);

        Task sending = sender.SendResultAsync("snapshot", new string('<', 32 * 1024), deadline.Token);
        await firstFrame.Task.WaitAsync(deadline.Token);
        Task canceled = sender.SendKeepAliveAsync(waiting.Token);
        Task next = sender.SendKeepAliveAsync(deadline.Token);
        Assert.False(next.IsCompleted);
        waiting.Cancel();
        await Assert.ThrowsAnyAsync<OperationCanceledException>(() => canceled);
        Assert.Single(socket.Frames);
        releaseFrame.SetResult();
        await Task.WhenAll(sending, next).WaitAsync(deadline.Token);

        AssertFragmentedMessage(socket.Frames[..^1]);
        Assert.Equal((2, WebSocketMessageType.Text, true), socket.Frames[^1]);
    }

    [Fact]
    public async Task Cancellation_before_sending_keeps_socket_open_and_cancellation_between_frames_aborts_it()
    {
        using var beforeSend = new CancellationTokenSource();
        using var betweenFrames = new CancellationTokenSource();
        using var socket = new RecordingSocket
        {
            AfterFrame = (_, token) =>
            {
                Assert.Equal(betweenFrames.Token, token);
                betweenFrames.Cancel();
                return Task.CompletedTask;
            },
        };
        using var sender = CreateSender(socket);
        beforeSend.Cancel();

        await Assert.ThrowsAnyAsync<OperationCanceledException>(() => sender.SendKeepAliveAsync(beforeSend.Token));
        Assert.Empty(socket.Frames);
        Assert.Equal(WebSocketState.Open, socket.State);

        await Assert.ThrowsAnyAsync<OperationCanceledException>(() =>
            sender.SendResultAsync("snapshot", new string('<', 32 * 1024), betweenFrames.Token));
        Assert.False(Assert.Single(socket.Frames).Final);
        Assert.Equal(WebSocketState.Aborted, socket.State);
    }

    private static OfficeClassicSignalR.ClassicSocketSender CreateSender(WebSocket socket) =>
        new(socket, "realtimechannelhub", "d-test|i=0");

    private static void AssertFragmentedMessage(List<(int Length, WebSocketMessageType Type, bool Final)> frames)
    {
        Assert.True(frames.Count > 1);
        Assert.All(frames, frame =>
        {
            Assert.Equal(WebSocketMessageType.Text, frame.Type);
            Assert.InRange(frame.Length, 1, 64 * 1024);
        });
        Assert.DoesNotContain(frames[..^1], frame => frame.Final);
        Assert.True(frames[^1].Final);
    }

    private sealed class RecordingSocket(bool recordPayload = false) : WebSocket
    {
        private WebSocketState _state = WebSocketState.Open;
        internal List<(int Length, WebSocketMessageType Type, bool Final)> Frames { get; } = [];
        internal MemoryStream? Payload { get; } = recordPayload ? new() : null;
        internal Func<int, CancellationToken, Task>? AfterFrame { get; init; }
        public override WebSocketCloseStatus? CloseStatus => null;
        public override string? CloseStatusDescription => null;
        public override WebSocketState State => _state;
        public override string? SubProtocol => null;
        public override void Abort() => _state = WebSocketState.Aborted;
        public override void Dispose() => Payload?.Dispose();
        public override Task CloseAsync(WebSocketCloseStatus status, string? description, CancellationToken token) => throw new NotSupportedException();
        public override Task CloseOutputAsync(WebSocketCloseStatus status, string? description, CancellationToken token) => throw new NotSupportedException();
        public override Task<WebSocketReceiveResult> ReceiveAsync(ArraySegment<byte> buffer, CancellationToken token) => throw new NotSupportedException();

        public override Task SendAsync(ArraySegment<byte> buffer, WebSocketMessageType type, bool final, CancellationToken token)
        {
            Frames.Add((buffer.Count, type, final));
            Payload?.Write(buffer.AsSpan());
            return AfterFrame?.Invoke(Frames.Count, token) ?? Task.CompletedTask;
        }
    }
}
