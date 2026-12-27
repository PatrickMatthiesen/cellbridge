using System.Net;
using CellBridge.AspNetCore;
using CellBridge.Storage;
using CellBridge.Storage.Abstractions;
using CellBridge.Storage.InMemory;
using Microsoft.AspNetCore.Builder;
using Microsoft.AspNetCore.Hosting;
using Microsoft.AspNetCore.TestHost;
using Microsoft.Extensions.DependencyInjection;

namespace CellBridge.FssHttp.Tests;

public sealed class AsyncAuthorizationEndpointTests
{
    [Fact]
    public void ExplicitRtcWithOrdinaryExternalAuthorizationFailsBeforeRegistration()
    {
        var services = new ServiceCollection();
        var error = Assert.Throws<ArgumentException>(() => services.AddCellBridgeWithExternalAuthorization<MutableAuthority>(
            TestStorage.Memory(), requireDurability: false, configure: options => options.EnableOfficeRealTime = true));
        Assert.Equal(nameof(CellBridgeOptions.EnableOfficeRealTime), error.ParamName);
        Assert.Empty(services);
    }

    [Fact]
    public async Task DocumentReadEndpointsHideTheirResultsAfterAsyncAuthorityRevocation()
    {
        var authority = new MutableAuthority();
        var provider = TestStorage.Memory();
        var builder = WebApplication.CreateBuilder();
        builder.WebHost.UseTestServer();
        TestActor.Register(builder.Services);
        builder.Services.AddSingleton(authority);
        builder.Services.AddCellBridgeWithExternalAuthorization<MutableAuthority>(provider, requireDurability: false);
        var app = builder.Build();
        app.UseAuthentication(); app.UseAuthorization(); app.MapCellBridge();
        Assert.False(app.Services.GetRequiredService<CellBridgeOptions>().EnableOfficeRealTime);
        Assert.Null(app.Services.GetService<IOfficeRealTimeSessionStore>());
        var service = app.Services.GetRequiredService<CellBridgeDocumentService>();
        var id = Guid.NewGuid();
        var state = (await service.ImportExternalAsync(id, "/shared/async.docx", [7, 8, 9],
            new("tenant", "workspace"), TestActor.Value.Identity, TestActor.Value))!;
        await app.StartAsync();
        using var client = TestActor.CreateClient(app.GetTestServer(), "reader");
        try
        {
            var paths = new[] { "/shared/async.docx", $"/_cellbridge/history/{id:D}/{state.LifecycleGeneration}/1" };
            foreach (var path in paths)
            {
                var before = authority.Evaluations;
                using var request = new HttpRequestMessage(HttpMethod.Get, path);
                request.Headers.IfNoneMatch.Add(new("\"other\""));
                using var get = await client.SendAsync(request);
                Assert.Equal(before + 1, authority.Evaluations);
                Assert.Equal(HttpStatusCode.OK, get.StatusCode);
                Assert.Equal(new byte[] { 7, 8, 9 }, await get.Content.ReadAsByteArrayAsync());
                using var head = await client.SendAsync(new(HttpMethod.Head, path));
                Assert.Equal(HttpStatusCode.OK, head.StatusCode);
            }

            using (var transition = await ReadTransition())
            {
                Assert.Equal(HttpStatusCode.OK, transition.StatusCode);
                Assert.Contains("<IsOnlyClientResult>true</IsOnlyClientResult>", await transition.Content.ReadAsStringAsync());
            }

            authority.Allow = false;
            foreach (var path in paths)
            foreach (var method in new[] { HttpMethod.Get, HttpMethod.Head })
            {
                using var request = new HttpRequestMessage(method, path);
                request.Headers.IfNoneMatch.Add(System.Net.Http.Headers.EntityTagHeaderValue.Any);
                request.Headers.Range = new(0, 1);
                using var result = await client.SendAsync(request);
                Assert.Equal(HttpStatusCode.NotFound, result.StatusCode);
                Assert.Null(result.Headers.ETag);
                Assert.Null(result.Content.Headers.LastModified);
                Assert.Empty(await result.Content.ReadAsByteArrayAsync());
            }
            using var hiddenTransition = await ReadTransition();
            Assert.Equal(HttpStatusCode.NotFound, hiddenTransition.StatusCode);
            Assert.Empty(await hiddenTransition.Content.ReadAsByteArrayAsync());

            async Task<HttpResponseMessage> ReadTransition()
            {
                using var request = new HttpRequestMessage(HttpMethod.Post, "/_vti_bin/sharedaccess.asmx")
                {
                    Content = new StringContent($"<s:Envelope xmlns:s=\"http://schemas.xmlsoap.org/soap/envelope/\"><s:Body><IsOnlyClient xmlns=\"http://schemas.microsoft.com/sharepoint/soap/\"><id>{id:D}</id></IsOnlyClient></s:Body></s:Envelope>",
                        System.Text.Encoding.UTF8, "text/xml"),
                };
                request.Headers.TryAddWithoutValidation("SOAPAction", "\"http://schemas.microsoft.com/sharepoint/soap/IsOnlyClient\"");
                return await client.SendAsync(request);
            }
        }
        finally { await app.DisposeAsync(); }
    }

    private sealed class MutableAuthority : IDocumentAuthorizationProvider
    {
        public string PolicyDomain => "tests:async-endpoints";
        public bool Allow { get; set; } = true;
        public int Evaluations { get; private set; }
        public ValueTask<DocumentAuthorizationDecision> AuthorizeAsync(DocumentAuthorizationRequest request,
            CancellationToken cancellationToken = default)
        {
            Evaluations++;
            var now = DateTimeOffset.UtcNow;
            return ValueTask.FromResult(new DocumentAuthorizationDecision(Allow, now, now.AddMinutes(1)));
        }
    }
}
