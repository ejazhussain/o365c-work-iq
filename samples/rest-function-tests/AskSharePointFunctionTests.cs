using System.Net;
using System.Text;
using Microsoft.AspNetCore.Http;
using Microsoft.AspNetCore.Mvc;
using Microsoft.Extensions.Logging.Abstractions;
using Xunit;

namespace WorkIQ.Rest.FunctionSample.Tests;

public class AskSharePointFunctionTests
{
    private sealed class FakeTokenExchanger : IWorkIqTokenExchanger
    {
        private readonly Func<string, string> _exchange;

        public FakeTokenExchanger(Func<string, string> exchange) => _exchange = exchange;

        public FakeTokenExchanger(WorkIqTokenExchangeException toThrow) => _exchange = _ => throw toThrow;

        public Task<string> GetWorkIqAccessTokenAsync(string userAccessToken, CancellationToken cancellationToken = default) =>
            Task.FromResult(_exchange(userAccessToken));
    }

    private sealed class FakeWorkIqClient : IWorkIqClient
    {
        public WorkIqResult CreateResult { get; set; } = new(true, 201, """{"id":"conv-123"}""", "conv-123");
        public WorkIqResult ChatResult { get; set; } = new(true, 200, """{"id":"conv-123","messages":[]}""");

        public int CreateConversationCallCount { get; private set; }
        public string? LastChatConversationId { get; private set; }

        public Task<WorkIqResult> CreateConversationAsync(string accessToken, CancellationToken cancellationToken = default)
        {
            CreateConversationCallCount++;
            return Task.FromResult(CreateResult);
        }

        public Task<WorkIqResult> ChatAsync(string accessToken, string conversationId, string siteUrl, string question, CancellationToken cancellationToken = default)
        {
            LastChatConversationId = conversationId;
            return Task.FromResult(ChatResult);
        }
    }

    private static HttpRequest BuildRequest(string? bearerToken, string? jsonBody)
    {
        var context = new DefaultHttpContext();
        if (bearerToken is not null)
        {
            context.Request.Headers.Authorization = $"Bearer {bearerToken}";
        }

        if (jsonBody is not null)
        {
            var bytes = Encoding.UTF8.GetBytes(jsonBody);
            context.Request.Body = new MemoryStream(bytes);
            context.Request.ContentLength = bytes.Length;
            context.Request.ContentType = "application/json";
        }

        return context.Request;
    }

    [Fact]
    public async Task Run_ReturnsUnauthorized_WhenAuthorizationHeaderMissing()
    {
        var function = new AskSharePointFunction(
            new FakeTokenExchanger(t => t),
            new FakeWorkIqClient(),
            NullLogger<AskSharePointFunction>.Instance);

        var result = await function.Run(BuildRequest(null, """{"siteUrl":"https://contoso.sharepoint.com/sites/ProjectX"}"""));

        var objectResult = Assert.IsType<ObjectResult>(result);
        Assert.Equal((int)HttpStatusCode.Unauthorized, objectResult.StatusCode);
    }

    [Fact]
    public async Task Run_ReturnsBadRequest_WhenSiteUrlMissing()
    {
        var function = new AskSharePointFunction(
            new FakeTokenExchanger(t => t),
            new FakeWorkIqClient(),
            NullLogger<AskSharePointFunction>.Instance);

        var result = await function.Run(BuildRequest("user-token", """{"question":"What changed?"}"""));

        Assert.IsType<BadRequestObjectResult>(result);
    }

    [Fact]
    public async Task Run_ReturnsUnauthorized_WhenOboExchangeFails()
    {
        var function = new AskSharePointFunction(
            new FakeTokenExchanger(new WorkIqTokenExchangeException("AADSTS65001", "consent required")),
            new FakeWorkIqClient(),
            NullLogger<AskSharePointFunction>.Instance);

        var result = await function.Run(BuildRequest("user-token", """{"siteUrl":"https://contoso.sharepoint.com/sites/ProjectX"}"""));

        var objectResult = Assert.IsType<ObjectResult>(result);
        Assert.Equal((int)HttpStatusCode.Unauthorized, objectResult.StatusCode);
    }

    [Fact]
    public async Task Run_SetsWwwAuthenticateHeader_WhenOboExchangeRequiresClaims()
    {
        var function = new AskSharePointFunction(
            new FakeTokenExchanger(new WorkIqTokenExchangeException("AADSTS50079", "claims required", "{\"access_token\":{}}")),
            new FakeWorkIqClient(),
            NullLogger<AskSharePointFunction>.Instance);

        var request = BuildRequest("user-token", """{"siteUrl":"https://contoso.sharepoint.com/sites/ProjectX"}""");

        var result = await function.Run(request);

        Assert.IsType<ObjectResult>(result);
        Assert.Contains("insufficient_claims", request.HttpContext.Response.Headers["WWW-Authenticate"].ToString());
    }

    [Fact]
    public async Task Run_RelaysWorkIqCreateConversationFailure()
    {
        var workIqClient = new FakeWorkIqClient { CreateResult = new WorkIqResult(false, 403, """{"error":"forbidden"}""") };
        var function = new AskSharePointFunction(
            new FakeTokenExchanger(t => "workiq-token"),
            workIqClient,
            NullLogger<AskSharePointFunction>.Instance);

        var result = await function.Run(BuildRequest("user-token", """{"siteUrl":"https://contoso.sharepoint.com/sites/ProjectX"}"""));

        var contentResult = Assert.IsType<ContentResult>(result);
        Assert.Equal(403, contentResult.StatusCode);
        Assert.Contains("forbidden", contentResult.Content);
    }

    [Fact]
    public async Task Run_ReturnsWorkIqChatResponse_OnSuccess()
    {
        var function = new AskSharePointFunction(
            new FakeTokenExchanger(t => "workiq-token"),
            new FakeWorkIqClient(),
            NullLogger<AskSharePointFunction>.Instance);

        var result = await function.Run(BuildRequest("user-token", """{"siteUrl":"https://contoso.sharepoint.com/sites/ProjectX","question":"What changed?"}"""));

        var contentResult = Assert.IsType<ContentResult>(result);
        Assert.Equal(200, contentResult.StatusCode);
        Assert.Contains("conv-123", contentResult.Content);
    }

    [Fact]
    public async Task Run_CreatesNewConversation_WhenConversationIdNotProvided()
    {
        var workIqClient = new FakeWorkIqClient();
        var function = new AskSharePointFunction(
            new FakeTokenExchanger(t => "workiq-token"),
            workIqClient,
            NullLogger<AskSharePointFunction>.Instance);

        await function.Run(BuildRequest("user-token", """{"siteUrl":"https://contoso.sharepoint.com/sites/ProjectX","question":"What changed?"}"""));

        Assert.Equal(1, workIqClient.CreateConversationCallCount);
        Assert.Equal("conv-123", workIqClient.LastChatConversationId);
    }

    [Fact]
    public async Task Run_ReusesExistingConversation_WhenConversationIdProvided()
    {
        var workIqClient = new FakeWorkIqClient();
        var function = new AskSharePointFunction(
            new FakeTokenExchanger(t => "workiq-token"),
            workIqClient,
            NullLogger<AskSharePointFunction>.Instance);

        var result = await function.Run(BuildRequest(
            "user-token",
            """{"siteUrl":"https://contoso.sharepoint.com/sites/ProjectX","question":"What about the second one?","conversationId":"conv-existing"}"""));

        Assert.Equal(0, workIqClient.CreateConversationCallCount);
        Assert.Equal("conv-existing", workIqClient.LastChatConversationId);
        var contentResult = Assert.IsType<ContentResult>(result);
        Assert.Equal(200, contentResult.StatusCode);
    }
}
