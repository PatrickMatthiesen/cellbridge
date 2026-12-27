using System.Globalization;
using System.Net;
using System.Net.WebSockets;
using System.Security.Claims;
using System.Security.Cryptography;
using System.Security.Cryptography.X509Certificates;
using System.Threading.Channels;
using System.Xml.Linq;
using CellBridge.AspNetCore;
using CellBridge.Client.PowerPoint;
using CellBridge.FssHttp;
using CellBridge.Storage.Abstractions;
using CellBridge.Storage.InMemory;
using Microsoft.AspNetCore.Builder;
using Microsoft.AspNetCore.Hosting;
using Microsoft.AspNetCore.Http;
using Microsoft.Extensions.DependencyInjection;
using Microsoft.Extensions.Logging;

namespace CellBridge.Client.Tests;

public sealed class RealTimeRenewalTests
{
    [Fact]
    public async Task NotificationFailurePreservesTheConfirmedOfficeSave()
    {
        var origin = new Uri("http://localhost");
        var document = new Uri(origin, "/rtc-save-notification.pptx");
        var actor = new CellBridgeActor(new("client-tests:save", "save", "Save test"), CanCreate: true);
        await using var app = CreateBuilder().Build();
        await app.Services.GetRequiredService<CellBridgeDocumentService>()
            .CreateAsync(document.AbsolutePath, OfficeDocumentTemplates.CreatePowerPointPresentation(), actor);
        var processor = app.Services.GetRequiredService<CellBridgeRequestProcessor>();
        var authority = origin.GetLeftPart(UriPartial.Authority);
        var channel = new DisconnectableChannel(new InvalidOperationException("The connector cannot send updates."));
        var transport = new InProcessCellBridgeTransport(processor, authority, actor, connector: new TestConnector(channel));

        using var timeout = new CancellationTokenSource(TimeSpan.FromSeconds(10));
        await using var documentSession = await CellBridgeDocumentSession.OpenAsync(transport, document,
            new() { Mode = CellBridgeDocumentSessionMode.LazyWriter }, timeout.Token);
        var session = new PowerPointPresentationSession(documentSession);
        var original = session.Revision;
        var template = Assert.Single(session.ListSlides()).Id;

        var saved = await session.ApplyAsync(new PowerPointAddSlide(template), original, timeout.Token);

        Assert.Equal(1, channel.NotificationAttempts);
        Assert.Equal(OfficeWriteStatus.Success, saved.Status);
        Assert.NotEqual(original, saved.Revision);
        Assert.Equal(saved.Revision, session.Revision);
        Assert.False(session.HasPendingCommit);
        var added = Assert.IsType<uint>(saved.AddedSlideId);
        Assert.Equal(added, session.ReadSlide(added).Id);

        await using var reader = await CellBridgeDocumentSession.OpenAsync(
            new InProcessCellBridgeTransport(processor, authority, actor), document, cancellationToken: timeout.Token);
        var reopened = new PowerPointPresentationSession(reader);
        Assert.Equal(saved.Revision, reopened.Revision);
        Assert.Equal(new[] { template, added }, reopened.ListSlides().Select(slide => slide.Id));
    }

    [Fact]
    public async Task TicketRenewsBeforeExpiryDuringSyncOverWebSocketUsingCallerTlsConfiguration()
    {
        const string path = "/shared/rtc-renewal.xlsx";
        var identity = new SubjectIdentity("client-tests:renewal", "renewal", "Renewal test");
        var actor = new CellBridgeActor(identity, CanCreate: true);
        using var key = RSA.Create(2048);
        var certificateRequest = new CertificateRequest("CN=CellBridge Test", key, HashAlgorithmName.SHA256,
            RSASignaturePadding.Pkcs1);
        using var generatedCertificate = certificateRequest.CreateSelfSigned(DateTimeOffset.UtcNow.AddHours(-1),
            DateTimeOffset.UtcNow.AddHours(1));
        // Schannel requires a non-ephemeral server key. The default PKCS#12 import
        // uses a temporary key container on Windows and releases it on disposal.
        using var certificate = X509CertificateLoader.LoadPkcs12(
            generatedCertificate.Export(X509ContentType.Pkcs12), null);

        var builder = CreateBuilder();
        builder.WebHost.ConfigureKestrel(options =>
            options.Listen(IPAddress.Loopback, 0, endpoint => endpoint.UseHttps(certificate)));

        await using var app = builder.Build();
        app.Use((context, next) =>
        {
            context.User = new ClaimsPrincipal(new ClaimsIdentity(
            [
                new Claim(CellBridgeActor.SubjectClaim, identity.Subject),
                new Claim(ClaimTypes.Name, identity.Login),
                new Claim(CellBridgeActor.DisplayNameClaim, identity.DisplayName),
            ], "client-test"));
            return next(context);
        });
        app.UseAuthorization();
        app.MapCellBridge();
        using var timeout = new CancellationTokenSource(TimeSpan.FromSeconds(15));
        await app.StartAsync(timeout.Token);
        await app.Services.GetRequiredService<CellBridgeDocumentService>()
            .CreateAsync(path, OfficeDocumentTemplates.CreateExcelWorkbook(), actor);

        var origin = new Uri(app.Urls.Single());
        using var http = new HttpClient(new HttpClientHandler
        {
            ServerCertificateCustomValidationCallback = (_, remote, _, _) => certificate.Equals(remote),
        });
        var transport = new ShortFirstTicket(new HttpCellBridgeTransport(http, origin));
        await using var session = await CellBridgeDocumentSession.OpenAsync(transport, new Uri(origin, path),
            new CellBridgeDocumentSessionOptions { LeaseRenewalInterval = TimeSpan.FromMinutes(1) }, timeout.Token);

        var blocked = transport.BlockNext(SubRequestType.Cell);
        var sync = session.SyncAsync(timeout.Token);
        try
        {
            await blocked.Entered.Task.WaitAsync(timeout.Token);
            var renewed = await transport.Renewed.Task.WaitAsync(timeout.Token);
            Assert.True(renewed < transport.InitialExpiry);
            Assert.False(sync.IsCompleted);
        }
        finally
        {
            blocked.Release.TrySetResult();
            await sync;
        }
    }

    [Fact]
    public async Task EndingNotificationStreamCancelsInFlightTicketRequest()
    {
        var origin = new Uri("http://localhost");
        var document = new Uri(origin, "/rtc-disconnect.xlsx");
        var actor = new CellBridgeActor(new("client-tests:disconnect", "disconnect", "Disconnect test"), CanCreate: true);
        await using var app = CreateBuilder().Build();
        await app.Services.GetRequiredService<CellBridgeDocumentService>()
            .CreateAsync(document.AbsolutePath, OfficeDocumentTemplates.CreateExcelWorkbook(), actor);
        var processor = app.Services.GetRequiredService<CellBridgeRequestProcessor>();
        var channel = new DisconnectableChannel();
        var transport = new ShortFirstTicket(new InProcessCellBridgeTransport(processor, origin.GetLeftPart(UriPartial.Authority), actor),
            channel);

        using var timeout = new CancellationTokenSource(TimeSpan.FromSeconds(10));
        await using var session = await CellBridgeDocumentSession.OpenAsync(transport, document, cancellationToken: timeout.Token);
        var blocked = transport.BlockNext(SubRequestType.Properties);
        var renewalToken = await blocked.Entered.Task.WaitAsync(timeout.Token);
        var cancelled = new TaskCompletionSource(TaskCreationOptions.RunContinuationsAsynchronously);
        using var registration = renewalToken.Register(() => cancelled.TrySetResult());

        channel.Disconnect();
        await cancelled.Task.WaitAsync(timeout.Token);
        await using var notifications = session.ReadNotificationsAsync(timeout.Token).GetAsyncEnumerator();
        Assert.False(await notifications.MoveNextAsync());
        await session.SyncAsync(timeout.Token);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task EndpointChangeStopsRealTimeWhileSyncAndCleanupStillSucceed(bool writer)
    {
        var origin = new Uri("http://localhost");
        var document = new Uri(origin, "/rtc-endpoint-change.xlsx");
        var actor = new CellBridgeActor(new("client-tests:endpoint", "endpoint", "Endpoint test"), CanCreate: true);
        await using var app = CreateBuilder().Build();
        var package = OfficeDocumentTemplates.CreateExcelWorkbook();
        await app.Services.GetRequiredService<CellBridgeDocumentService>().CreateAsync(document.AbsolutePath, package, actor);
        var processor = app.Services.GetRequiredService<CellBridgeRequestProcessor>();
        var channel = new DisconnectableChannel();
        var transport = new ShortFirstTicket(
            new InProcessCellBridgeTransport(processor, origin.GetLeftPart(UriPartial.Authority), actor),
            channel, changeEndpoint: true);

        using var timeout = new CancellationTokenSource(TimeSpan.FromSeconds(10));
        await using (var session = await CellBridgeDocumentSession.OpenAsync(transport, document,
            new() { Mode = writer ? CellBridgeDocumentSessionMode.EagerWriter : CellBridgeDocumentSessionMode.Reader }, timeout.Token))
        {
            await channel.Disposed.Task.WaitAsync(timeout.Token);
            Assert.Equal(package, (await session.SyncAsync(timeout.Token)).Package);
            Assert.False(transport.Renewed.Task.IsCompleted);
        }
        Assert.True(transport.LeftEditingSession);
        Assert.Equal(writer, transport.ExitedCoauthoring);
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public async Task DisposingSendsNormalCloseAndWaitsForPeerWithinDeadline(bool peerAcknowledges)
    {
        var builder = WebApplication.CreateSlimBuilder();
        builder.Logging.ClearProviders();
        builder.WebHost.ConfigureKestrel(options => options.Listen(IPAddress.Loopback, 0));
        await using var app = builder.Build();
        var authorization = new List<string>();
        app.Use((context, next) =>
        {
            authorization.Add(context.Request.Headers.Authorization.ToString());
            return next(context);
        });
        app.UseWebSockets();
        app.MapGet("/signalr/negotiate", () => Results.Text(
            """{"TryWebSockets":true,"ProtocolVersion":"1.4","ConnectionToken":"connection"}""", "application/json"));

        var received = new TaskCompletionSource<WebSocketCloseStatus?>(TaskCreationOptions.RunContinuationsAsynchronously);
        var releasePeer = new TaskCompletionSource(TaskCreationOptions.RunContinuationsAsynchronously);
        using var timeout = new CancellationTokenSource(TimeSpan.FromSeconds(10));
        app.MapGet("/signalr/connect", async (HttpContext context) =>
        {
            using var socket = await context.WebSockets.AcceptWebSocketAsync();
            await socket.SendAsync("""{"S":1}"""u8.ToArray().AsMemory(), WebSocketMessageType.Text, true, timeout.Token);
            var message = await socket.ReceiveAsync(new byte[1024].AsMemory(), timeout.Token);
            received.TrySetResult(message.MessageType == WebSocketMessageType.Close ? socket.CloseStatus : null);
            await releasePeer.Task.WaitAsync(timeout.Token);
            if (peerAcknowledges)
                await socket.CloseOutputAsync(WebSocketCloseStatus.NormalClosure, null, timeout.Token);
        });

        await app.StartAsync(timeout.Token);
        var origin = new Uri(app.Urls.Single());
        using var http = new HttpClient();
        int tokens = 0;
        var transport = new HttpCellBridgeTransport(http, origin,
            bearerTokenProvider: _ => ValueTask.FromResult($"rtc-{++tokens}"));
        var target = new RealTimeConnectionTarget(origin, "ticket", null, Guid.NewGuid().ToString("B"));
        var channel = Assert.IsAssignableFrom<ICellBridgeRealTimeChannel>(await transport.TryConnectRealTimeAsync(target, timeout.Token));

        Assert.Equal(["Bearer rtc-1", "Bearer rtc-2"], authorization);
        var disposal = channel.DisposeAsync().AsTask();
        try
        {
            Assert.Equal(WebSocketCloseStatus.NormalClosure, await received.Task.WaitAsync(timeout.Token));
            if (peerAcknowledges)
            {
                Assert.False(disposal.IsCompleted);
                releasePeer.TrySetResult();
            }
            await disposal.WaitAsync(timeout.Token);
        }
        finally
        {
            releasePeer.TrySetResult();
        }
    }

    [Fact]
    public async Task RejectsWebSocketUpgradeRedirectedToAnotherOrigin()
    {
        var builder = WebApplication.CreateSlimBuilder();
        builder.Logging.ClearProviders();
        builder.WebHost.ConfigureKestrel(options => options.Listen(IPAddress.Loopback, 0));
        await using var app = builder.Build();
        app.UseWebSockets();
        app.MapGet("/signalr/negotiate", () => Results.Text(
            """{"TryWebSockets":true,"ProtocolVersion":"1.4","ConnectionToken":"connection"}""", "application/json"));
        app.MapGet("/signalr/connect", (HttpContext context) =>
            Results.Redirect(new UriBuilder("ws", "localhost", context.Connection.LocalPort, "/redirected").Uri.AbsoluteUri));
        var accepted = new TaskCompletionSource(TaskCreationOptions.RunContinuationsAsynchronously);
        app.MapGet("/redirected", async (HttpContext context) =>
        {
            using var socket = await context.WebSockets.AcceptWebSocketAsync();
            accepted.TrySetResult();
            await socket.SendAsync("""{"S":1}"""u8.ToArray().AsMemory(), WebSocketMessageType.Text, true,
                context.RequestAborted);
            await socket.ReceiveAsync(new byte[1024].AsMemory(), context.RequestAborted);
        });

        using var timeout = new CancellationTokenSource(TimeSpan.FromSeconds(10));
        await app.StartAsync(timeout.Token);
        var origin = new Uri(app.Urls.Single());
        using var http = new HttpClient(new HttpClientHandler { UseProxy = false });
        var transport = new HttpCellBridgeTransport(http, origin);
        var target = new RealTimeConnectionTarget(origin, "ticket", null, Guid.NewGuid().ToString("B"));

        await using var channel = await transport.TryConnectRealTimeAsync(target, timeout.Token);
        Assert.Null(channel);
        await accepted.Task.WaitAsync(timeout.Token);
    }

    [Theory]
    [InlineData(64 * 1024)]
    [InlineData(1024 * 1024)]
    public void ReceiveFrameBufferDropsLargeBackingArrays(int capacity)
    {
        using var frame = new MemoryStream(capacity);
        frame.SetLength(capacity);
        frame.Position = capacity;
        var buffer = frame.GetBuffer();

        ClassicSignalRChannel.ResetFrameBuffer(frame);

        Assert.Equal(0, frame.Length);
        Assert.Equal(0, frame.Position);
        if (capacity == 64 * 1024)
            Assert.Same(buffer, frame.GetBuffer());
        else
            Assert.Equal(0, frame.Capacity);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task FragmentedSignalRMessagesHonorTheFrameLimit(bool exceedsLimit)
    {
        var builder = WebApplication.CreateSlimBuilder();
        builder.Logging.ClearProviders();
        builder.WebHost.ConfigureKestrel(options => options.Listen(IPAddress.Loopback, 0));
        await using var app = builder.Build();
        app.UseWebSockets();
        app.MapGet("/signalr/negotiate", () => Results.Text(
            """{"TryWebSockets":true,"ProtocolVersion":"1.4","ConnectionToken":"connection"}""", "application/json"));
        using var timeout = new CancellationTokenSource(TimeSpan.FromSeconds(10));
        var releasePeer = new TaskCompletionSource(TaskCreationOptions.RunContinuationsAsynchronously);
        app.MapGet("/signalr/connect", async (HttpContext context) =>
        {
            using var socket = await context.WebSockets.AcceptWebSocketAsync();
            await socket.SendAsync("""{"S":1}"""u8.ToArray().AsMemory(), WebSocketMessageType.Text, true, timeout.Token);
            var frame = new byte[1024 * 1024 + (exceedsLimit ? 1 : 0)];
            Array.Fill(frame, (byte)' ');
            """{"M":["large"]}"""u8.CopyTo(frame);
            await socket.SendAsync(frame.AsMemory(0, 512 * 1024), WebSocketMessageType.Text, false, timeout.Token);
            await socket.SendAsync(frame.AsMemory(512 * 1024), WebSocketMessageType.Text, true, timeout.Token);
            if (exceedsLimit)
            {
                await releasePeer.Task.WaitAsync(timeout.Token);
                return;
            }

            await socket.SendAsync("""{"M":["next"]}"""u8.ToArray().AsMemory(), WebSocketMessageType.Text, true, timeout.Token);
            var close = await socket.ReceiveAsync(new byte[1024].AsMemory(), timeout.Token);
            if (close.MessageType == WebSocketMessageType.Close)
                await socket.CloseOutputAsync(WebSocketCloseStatus.NormalClosure, null, timeout.Token);
        });

        await app.StartAsync(timeout.Token);
        var origin = new Uri(app.Urls.Single());
        using var http = new HttpClient(new HttpClientHandler { UseProxy = false });
        var transport = new HttpCellBridgeTransport(http, origin);
        var target = new RealTimeConnectionTarget(origin, "ticket", null, Guid.NewGuid().ToString("B"));
        try
        {
            await using var channel = Assert.IsAssignableFrom<ICellBridgeRealTimeChannel>(
                await transport.TryConnectRealTimeAsync(target, timeout.Token));
            await using var notifications = channel.ReadNotificationsAsync(timeout.Token).GetAsyncEnumerator();
            if (exceedsLimit)
            {
                var error = await Assert.ThrowsAsync<IOException>(() => notifications.MoveNextAsync().AsTask());
                Assert.IsType<InvalidDataException>(error.InnerException);
            }
            else
            {
                Assert.True(await notifications.MoveNextAsync());
                Assert.Equal("\"large\"", notifications.Current);
                Assert.True(await notifications.MoveNextAsync());
                Assert.Equal("\"next\"", notifications.Current);
            }
        }
        finally
        {
            releasePeer.TrySetResult();
        }
    }

    private static WebApplicationBuilder CreateBuilder()
    {
        var content = new InMemoryContentStore();
        var storage = new StorageProvider(new InMemoryDocumentRepository(content), content);
        var builder = WebApplication.CreateSlimBuilder();
        builder.Logging.ClearProviders();
        builder.Services.AddAuthentication();
        builder.Services.AddCellBridge(storage, requireDurability: false,
            configure: options => options.EnableOfficeRealTime = true);
        return builder;
    }

    private sealed class ShortFirstTicket(ICellBridgeClientTransport inner, ICellBridgeRealTimeChannel? testChannel = null,
        bool changeEndpoint = false)
        : ICellBridgeClientTransport
    {
        private BlockedRequest? _blocked;
        public TaskCompletionSource<DateTimeOffset> Renewed { get; } = new(TaskCreationOptions.RunContinuationsAsynchronously);
        public DateTimeOffset InitialExpiry { get; private set; }
        public bool LeftEditingSession { get; private set; }
        public bool ExitedCoauthoring { get; private set; }

        public BlockedRequest BlockNext(SubRequestType type)
        {
            var blocked = new BlockedRequest(type);
            Volatile.Write(ref _blocked, blocked);
            return blocked;
        }

        public async Task<CellStorageExecution> ExecuteAsync(CellStorageRequest request,
            CancellationToken cancellationToken = default)
        {
            if (Volatile.Read(ref _blocked) is { } blocked &&
                request.Requests[0].SubRequests.Any(sub => sub.Type == blocked.Type) &&
                Interlocked.CompareExchange(ref _blocked, null, blocked) == blocked)
            {
                blocked.Entered.TrySetResult(cancellationToken);
                await blocked.Release.Task.WaitAsync(cancellationToken);
            }

            var execution = await inner.ExecuteAsync(request, cancellationToken);
            foreach (var operation in request.Requests.SelectMany(file => file.SubRequests))
            {
                if (operation.SubRequestDataAttributes.GetValueOrDefault("EditorsTableRequestType") == "LeaveEditingSession")
                    LeftEditingSession = true;
                if (operation.SubRequestDataAttributes.GetValueOrDefault("CoauthRequestType") == "ExitCoauthoring")
                    ExitedCoauthoring = true;
            }
            var response = execution.Response.Responses.SelectMany(file => file.SubResponses)
                .SingleOrDefault(item => item.Type == SubRequestType.Properties);
            if (InitialExpiry == default && response is not null)
            {
                // Shorten the advertised lifetime without changing the signed ticket used by the server.
                InitialExpiry = DateTimeOffset.UtcNow.AddSeconds(6);
                var xml = XElement.Parse(Assert.IsType<string>(response.SubResponseDataXml));
                var ttl = Assert.Single(xml.Elements(), element =>
                    (string?)element.Attribute("id") == "DocumentAccessTokenTtl");
                ttl.SetAttributeValue("value", InitialExpiry.ToUnixTimeMilliseconds().ToString(CultureInfo.InvariantCulture));
                response.SubResponseDataXml = xml.ToString(SaveOptions.DisableFormatting);
            }
            else if (changeEndpoint && response is not null)
            {
                var xml = XElement.Parse(Assert.IsType<string>(response.SubResponseDataXml));
                var endpoint = Assert.Single(xml.Elements(), element =>
                    (string?)element.Attribute("id") == "RealtimeTypingEndpointUrl");
                endpoint.SetAttributeValue("value", "https://other.example/rtc");
                response.SubResponseDataXml = xml.ToString(SaveOptions.DisableFormatting);
            }
            return execution;
        }

        public async Task<ICellBridgeRealTimeChannel?> TryConnectRealTimeAsync(RealTimeConnectionTarget target,
            CancellationToken cancellationToken = default)
        {
            var channel = testChannel ?? Assert.IsAssignableFrom<ICellBridgeRealTimeChannel>(
                await inner.TryConnectRealTimeAsync(target, cancellationToken));
            return new ObserveRenewal(channel, Renewed);
        }
    }

    private sealed class BlockedRequest(SubRequestType type)
    {
        public SubRequestType Type { get; } = type;
        public TaskCompletionSource<CancellationToken> Entered { get; } = new(TaskCreationOptions.RunContinuationsAsynchronously);
        public TaskCompletionSource Release { get; } = new(TaskCreationOptions.RunContinuationsAsynchronously);
    }

    private sealed class TestConnector(ICellBridgeRealTimeChannel channel) : ICellBridgeRealTimeConnector
    {
        public Task<ICellBridgeRealTimeChannel?> TryConnectRealTimeAsync(RealTimeConnectionTarget target,
            CancellationToken cancellationToken = default) => Task.FromResult<ICellBridgeRealTimeChannel?>(channel);
    }

    private sealed class DisconnectableChannel(Exception? notificationError = null) : ICellBridgeRealTimeChannel
    {
        private readonly Channel<string> _notifications = Channel.CreateUnbounded<string>();
        public TaskCompletionSource Disposed { get; } = new(TaskCreationOptions.RunContinuationsAsynchronously);
        public int NotificationAttempts { get; private set; }

        public void Disconnect() => _notifications.Writer.TryComplete();

        public IAsyncEnumerable<string> ReadNotificationsAsync(CancellationToken cancellationToken = default) =>
            _notifications.Reader.ReadAllAsync(cancellationToken);

        public Task UpdateClientInfoAsync(RealTimeConnectionTarget target, CancellationToken cancellationToken = default) =>
            throw new InvalidOperationException("No ticket update should be sent after disconnect.");

        public Task SendUpdateNotificationAsync(int channel, string payload, CancellationToken cancellationToken = default)
        {
            NotificationAttempts++;
            throw notificationError ?? new IOException("The test connection is closed.");
        }

        public ValueTask DisposeAsync()
        {
            Disconnect();
            Disposed.TrySetResult();
            return ValueTask.CompletedTask;
        }
    }

    private sealed class ObserveRenewal(ICellBridgeRealTimeChannel inner, TaskCompletionSource<DateTimeOffset> renewed)
        : ICellBridgeRealTimeChannel
    {
        public IAsyncEnumerable<string> ReadNotificationsAsync(CancellationToken cancellationToken = default) =>
            inner.ReadNotificationsAsync(cancellationToken);

        public async Task UpdateClientInfoAsync(RealTimeConnectionTarget target, CancellationToken cancellationToken = default)
        {
            await inner.UpdateClientInfoAsync(target, cancellationToken);
            renewed.TrySetResult(DateTimeOffset.UtcNow);
        }

        public Task SendUpdateNotificationAsync(int channel, string payload, CancellationToken cancellationToken = default) =>
            inner.SendUpdateNotificationAsync(channel, payload, cancellationToken);

        public ValueTask DisposeAsync() => inner.DisposeAsync();
    }
}
