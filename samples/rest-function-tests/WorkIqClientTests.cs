using System.Net;
using System.Text;
using Microsoft.Extensions.Options;
using Xunit;

namespace WorkIQ.Rest.FunctionSample.Tests;

public class WorkIqClientTests
{
    private sealed class FakeHandler : HttpMessageHandler
    {
        private readonly Func<HttpRequestMessage, HttpResponseMessage> _respond;
        public HttpRequestMessage? LastRequest { get; private set; }
        public string? LastRequestBody { get; private set; }

        public FakeHandler(Func<HttpRequestMessage, HttpResponseMessage> respond) => _respond = respond;

        protected override async Task<HttpResponseMessage> SendAsync(HttpRequestMessage request, CancellationToken cancellationToken)
        {
            LastRequest = request;
            LastRequestBody = request.Content is null ? null : await request.Content.ReadAsStringAsync(cancellationToken);
            return _respond(request);
        }
    }

    private static WorkIqClient CreateClient(FakeHandler handler)
    {
        var httpClient = new HttpClient(handler);
        var options = Options.Create(new WorkIqOptions
        {
            ClientId = "client-id",
            TenantId = "tenant-id",
            ClientSecret = "secret",
            ApiBase = "https://workiq.svc.cloud.microsoft",
            Scope = "api://workiq.svc.cloud.microsoft/WorkIQAgent.Ask",
        });
        return new WorkIqClient(httpClient, options);
    }

    [Fact]
    public async Task CreateConversationAsync_PostsEmptyBodyAndBearerToken_ParsesConversationId()
    {
        var handler = new FakeHandler(request => new HttpResponseMessage(HttpStatusCode.Created)
        {
            Content = new StringContent("""{"id":"conv-123"}""", Encoding.UTF8, "application/json"),
        });
        var client = CreateClient(handler);

        var result = await client.CreateConversationAsync("user-token");

        Assert.True(result.IsSuccess);
        Assert.Equal("conv-123", result.ConversationId);
        Assert.Equal("/rest/conversations", handler.LastRequest!.RequestUri!.AbsolutePath);
        Assert.Equal("Bearer", handler.LastRequest.Headers.Authorization!.Scheme);
        Assert.Equal("user-token", handler.LastRequest.Headers.Authorization.Parameter);
        Assert.Equal("{}", handler.LastRequestBody);
    }

    [Fact]
    public async Task CreateConversationAsync_RelaysNonSuccessResponse()
    {
        var handler = new FakeHandler(request => new HttpResponseMessage(HttpStatusCode.Forbidden)
        {
            Content = new StringContent("""{"error":"forbidden"}""", Encoding.UTF8, "application/json"),
        });
        var client = CreateClient(handler);

        var result = await client.CreateConversationAsync("user-token");

        Assert.False(result.IsSuccess);
        Assert.Equal(403, result.StatusCode);
        Assert.Contains("forbidden", result.Body);
    }

    [Fact]
    public async Task ChatAsync_PostsMessageWithSiteUrlFoldedIn()
    {
        var handler = new FakeHandler(request => new HttpResponseMessage(HttpStatusCode.OK)
        {
            Content = new StringContent("""{"id":"conv-123","messages":[]}""", Encoding.UTF8, "application/json"),
        });
        var client = CreateClient(handler);

        var result = await client.ChatAsync("user-token", "conv-123", "https://contoso.sharepoint.com/sites/ProjectX", "What changed?");

        Assert.True(result.IsSuccess);
        Assert.Equal("/rest/conversations/conv-123/chat", handler.LastRequest!.RequestUri!.AbsolutePath);
        Assert.Contains("https://contoso.sharepoint.com/sites/ProjectX", handler.LastRequestBody);
        Assert.Contains("What changed?", handler.LastRequestBody);
    }
}
