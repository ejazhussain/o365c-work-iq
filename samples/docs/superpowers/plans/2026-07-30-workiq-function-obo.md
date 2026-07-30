# WorkIQ Azure Function Sample (OBO, SharePoint-scoped) Implementation Plan

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:subagent-driven-development (recommended) or superpowers:executing-plans to implement this plan task-by-task. Steps use checkbox (`- [ ]`) syntax for tracking.

**Goal:** Build a .NET Azure Function that receives a delegated bearer token (simulating an SPFx caller), exchanges it via on-behalf-of (OBO) for a Work IQ access token, and asks Work IQ a question scoped to a caller-supplied SharePoint site URL.

**Architecture:** Isolated-worker Azure Function (`AskSharePointFunction`) behind `POST /api/ask`. It extracts the inbound bearer token, calls `IWorkIqTokenExchanger` (MSAL confidential client OBO exchange) to get a Work IQ-scoped token, then calls `IWorkIqClient` (a thin wrapper over `HttpClient`) to create a Work IQ conversation and send a chat message whose text folds in the caller-supplied site URL. Each piece is behind a small interface so the orchestration and request-shaping logic can be unit tested without live Entra ID or Work IQ calls.

**Tech Stack:** .NET 10, Azure Functions isolated worker (`Microsoft.Azure.Functions.Worker` + ASP.NET Core integration), `Microsoft.Identity.Client` (MSAL) for the OBO exchange, xUnit for tests.

## Global Constraints

- Target framework: `net10.0` (confirmed installed: SDK `10.0.301`; confirmed supported by Azure Functions 4.x isolated worker).
- REST endpoint paths: `POST https://workiq.svc.cloud.microsoft/rest/conversations` and `POST https://workiq.svc.cloud.microsoft/rest/conversations/{id}/chat` — production (non-`/beta`) paths only, per the design spec.
- Delegated scope: `api://workiq.svc.cloud.microsoft/WorkIQAgent.Ask` (same as `rest-console`).
- Site scoping is phrasing-based: the caller-supplied `siteUrl` is folded into the chat message text. Do **not** use `contextualResources.files` — that parameter only accepts specific file URIs, not sites, per the design spec.
- Function auth level: `Anonymous` (this is a local test harness — the real gate is holding a valid token for the Function's own exposed scope).
- No Azure CLI available in this environment — the Entra app registration in Task 8 is manual, via the Entra admin center.
- Follow the design spec exactly: `docs/superpowers/specs/2026-07-30-workiq-function-obo-design.md`.
- All package versions below were verified to restore and build together against `net10.0` before this plan was written — use them as given rather than "latest".
- OBO error handling follows official MSAL.NET guidance for confidential clients: per the [`MsalServiceException.Claims`](https://learn.microsoft.com/en-us/dotnet/api/microsoft.identity.client.msalserviceexception.claims) docs, *"If your application is a `IConfidentialClientApplication` (therefore doing the On-Behalf-Of flow), you should throw an HTTP unauthorized exception with a message containing the claims"* — this is exactly our scenario, so `Claims` must be captured and surfaced (Task 5, Task 6), not dropped.

---

## File Structure

```
samples/
  rest-function/
    WorkIQ.Rest.FunctionSample.csproj
    WorkIQ.Rest.FunctionSample.slnx
    Program.cs                      # host builder + DI registration
    host.json
    local.settings.json             # gitignored — real secrets go here, never committed
    WorkIqOptions.cs                # bound from configuration: ClientId/TenantId/ClientSecret/ApiBase/Scope
    AskRequest.cs                   # request DTO: siteUrl (required), question (optional, defaulted)
    ChatMessageBuilder.cs           # pure: folds siteUrl+question into WorkIQ chat request JSON
    TimeZoneHelper.cs               # pure: resolves the local IANA time zone id (ported from rest-console)
    IWorkIqClient.cs                # WorkIqResult record + interface: CreateConversationAsync/ChatAsync
    WorkIqClient.cs                 # HttpClient-based implementation of IWorkIqClient
    WorkIqTokenExchangeException.cs # thrown when the OBO exchange fails
    IWorkIqTokenExchanger.cs        # interface: GetWorkIqAccessTokenAsync(userAccessToken)
    WorkIqOboTokenExchanger.cs      # MSAL ConfidentialClientApplication OBO implementation
    AskSharePointFunction.cs        # the HTTP trigger — orchestrates the above
    README.md                       # Entra app registration steps + Postman testing instructions
  rest-function-tests/
    WorkIQ.Rest.FunctionSample.Tests.csproj
    AskRequestTests.cs
    ChatMessageBuilderTests.cs
    WorkIqClientTests.cs
    AskSharePointFunctionTests.cs
```

`WorkIqOboTokenExchanger` (the real MSAL/OBO call) is not unit tested — `ConfidentialClientApplication` talks to live Entra ID and isn't meaningfully fakeable without heavy mocking, and `rest-console` doesn't unit test its MSAL calls either. It's verified manually via Postman in Task 8, same as the design spec's "Testing via Postman" section describes. Everything else is behind an interface specifically so it *can* be unit tested with fakes.

---

### Task 1: Scaffold the Function project skeleton

**Files:**
- Create: `samples/rest-function/WorkIQ.Rest.FunctionSample.csproj`
- Create: `samples/rest-function/WorkIQ.Rest.FunctionSample.slnx`
- Create: `samples/rest-function/Program.cs`
- Create: `samples/rest-function/host.json`
- Create: `samples/rest-function/local.settings.json`
- Modify: `.gitignore` (repo root)

**Interfaces:**
- Produces: a buildable, empty Azure Function host with no HTTP trigger yet. Later tasks add classes to this project.

- [ ] **Step 1: Create the project file**

`samples/rest-function/WorkIQ.Rest.FunctionSample.csproj`:

```xml
<Project Sdk="Microsoft.NET.Sdk">

  <PropertyGroup>
    <TargetFramework>net10.0</TargetFramework>
    <AzureFunctionsVersion>v4</AzureFunctionsVersion>
    <OutputType>Exe</OutputType>
    <ImplicitUsings>enable</ImplicitUsings>
    <Nullable>enable</Nullable>
    <RootNamespace>WorkIQ.Rest.FunctionSample</RootNamespace>
    <AssemblyName>WorkIQ.Rest.FunctionSample</AssemblyName>
  </PropertyGroup>

  <ItemGroup>
    <FrameworkReference Include="Microsoft.AspNetCore.App" />
    <PackageReference Include="Microsoft.Azure.Functions.Worker" Version="2.52.0" />
    <PackageReference Include="Microsoft.Azure.Functions.Worker.Extensions.Http.AspNetCore" Version="2.1.0" />
    <PackageReference Include="Microsoft.Azure.Functions.Worker.Sdk" Version="2.0.7" />
    <PackageReference Include="Microsoft.Identity.Client" Version="4.87.0" />
  </ItemGroup>

  <ItemGroup>
    <None Update="host.json">
      <CopyToOutputDirectory>PreserveNewest</CopyToOutputDirectory>
    </None>
    <None Update="local.settings.json">
      <CopyToOutputDirectory>PreserveNewest</CopyToOutputDirectory>
      <CopyToPublishDirectory>Never</CopyToPublishDirectory>
    </None>
  </ItemGroup>

</Project>
```

- [ ] **Step 2: Create the solution file**

`samples/rest-function/WorkIQ.Rest.FunctionSample.slnx`:

```xml
<Solution>
  <Project Path="WorkIQ.Rest.FunctionSample.csproj" />
  <Project Path="../rest-function-tests/WorkIQ.Rest.FunctionSample.Tests.csproj" />
</Solution>
```

- [ ] **Step 3: Create the minimal host entry point**

`samples/rest-function/Program.cs`:

```csharp
using Microsoft.Azure.Functions.Worker.Builder;
using Microsoft.Extensions.Hosting;

var builder = FunctionsApplication.CreateBuilder(args);

builder.ConfigureFunctionsWebApplication();

builder.Build().Run();
```

(DI registrations for the services built in later tasks are added to this file in Task 7.)

- [ ] **Step 4: Create `host.json`**

```json
{
  "version": "2.0"
}
```

- [ ] **Step 5: Create `local.settings.json`**

```json
{
  "IsEncrypted": false,
  "Values": {
    "AzureWebJobsStorage": "UseDevelopmentStorage=true",
    "FUNCTIONS_WORKER_RUNTIME": "dotnet-isolated",
    "WorkIq__ClientId": "<APP_ID>",
    "WorkIq__TenantId": "<TENANT_ID>",
    "WorkIq__ClientSecret": "<CLIENT_SECRET>",
    "WorkIq__ApiBase": "https://workiq.svc.cloud.microsoft",
    "WorkIq__Scope": "api://workiq.svc.cloud.microsoft/WorkIQAgent.Ask"
  }
}
```

The `WorkIq__*` double-underscore keys bind to `WorkIqOptions` (created in Task 4) via `builder.Configuration.GetSection("WorkIq")`. Real values are filled in during Task 8, after the Entra app registration exists.

- [ ] **Step 6: Gitignore the local settings file**

Add to `.gitignore` (repo root), in the existing file — do not create a second `.gitignore`:

```
# Azure Functions
local.settings.json
```

- [ ] **Step 7: Build to verify the skeleton compiles**

Run: `cd samples/rest-function && dotnet build`
Expected: `Build succeeded. 0 Warning(s). 0 Error(s).`

- [ ] **Step 8: Commit**

```bash
git add samples/rest-function/WorkIQ.Rest.FunctionSample.csproj samples/rest-function/WorkIQ.Rest.FunctionSample.slnx samples/rest-function/Program.cs samples/rest-function/host.json .gitignore
git commit -m "Scaffold WorkIQ.Rest.FunctionSample Azure Function project"
```

(`local.settings.json` is gitignored — it will never be staged. Verify with `git status` that it doesn't appear before committing.)

---

### Task 2: Request model (`AskRequest`)

**Files:**
- Create: `samples/rest-function-tests/WorkIQ.Rest.FunctionSample.Tests.csproj`
- Create: `samples/rest-function-tests/AskRequestTests.cs`
- Create: `samples/rest-function/AskRequest.cs`

**Interfaces:**
- Produces: `AskRequest(string? SiteUrl, string? Question)` record with `const string DefaultQuestion` and `string QuestionOrDefault { get; }`. JSON property names are `siteUrl`/`question` (camelCase, matching the Postman body in the spec).

- [ ] **Step 1: Create the test project**

`samples/rest-function-tests/WorkIQ.Rest.FunctionSample.Tests.csproj`:

```xml
<Project Sdk="Microsoft.NET.Sdk">

  <PropertyGroup>
    <TargetFramework>net10.0</TargetFramework>
    <ImplicitUsings>enable</ImplicitUsings>
    <Nullable>enable</Nullable>
    <IsPackable>false</IsPackable>
  </PropertyGroup>

  <ItemGroup>
    <PackageReference Include="Microsoft.NET.Test.Sdk" Version="17.12.0" />
    <PackageReference Include="xunit" Version="2.9.2" />
    <PackageReference Include="xunit.runner.visualstudio" Version="2.8.2" />
    <PackageReference Include="Microsoft.Extensions.Logging.Abstractions" Version="10.0.0" />
  </ItemGroup>

  <ItemGroup>
    <ProjectReference Include="..\rest-function\WorkIQ.Rest.FunctionSample.csproj" />
  </ItemGroup>

</Project>
```

(The `Microsoft.Extensions.Logging.Abstractions` version must stay at `10.0.0` — the main project's `Microsoft.Azure.Functions.Worker` 2.52.0 pulls in `Microsoft.Extensions.Hosting` 10.0.0 transitively, which requires `Logging.Abstractions` >= 10.0.0. A lower pinned version here causes a `NU1605` downgrade error.)

- [ ] **Step 2: Write the failing test**

`samples/rest-function-tests/AskRequestTests.cs`:

```csharp
using System.Text.Json;
using Xunit;

namespace WorkIQ.Rest.FunctionSample.Tests;

public class AskRequestTests
{
    [Fact]
    public void Deserializes_CamelCaseJsonPropertyNames()
    {
        var request = JsonSerializer.Deserialize<AskRequest>(
            """{"siteUrl":"https://contoso.sharepoint.com/sites/ProjectX","question":"What changed?"}""");

        Assert.Equal("https://contoso.sharepoint.com/sites/ProjectX", request!.SiteUrl);
        Assert.Equal("What changed?", request.Question);
    }

    [Fact]
    public void QuestionOrDefault_ReturnsDefault_WhenQuestionMissing()
    {
        var request = JsonSerializer.Deserialize<AskRequest>(
            """{"siteUrl":"https://contoso.sharepoint.com/sites/ProjectX"}""");

        Assert.Equal(AskRequest.DefaultQuestion, request!.QuestionOrDefault);
    }

    [Fact]
    public void QuestionOrDefault_ReturnsProvidedQuestion_WhenPresent()
    {
        var request = new AskRequest("https://contoso.sharepoint.com/sites/ProjectX", "Custom question?");

        Assert.Equal("Custom question?", request.QuestionOrDefault);
    }
}
```

- [ ] **Step 3: Run the test to verify it fails**

Run: `cd samples/rest-function-tests && dotnet test`
Expected: build FAILS — `AskRequest` doesn't exist yet (`CS0246`).

- [ ] **Step 4: Implement `AskRequest`**

`samples/rest-function/AskRequest.cs`:

```csharp
using System.Text.Json.Serialization;

namespace WorkIQ.Rest.FunctionSample;

public sealed record AskRequest(
    [property: JsonPropertyName("siteUrl")] string? SiteUrl,
    [property: JsonPropertyName("question")] string? Question)
{
    public const string DefaultQuestion = "What are the recent updates on this site?";

    [JsonIgnore]
    public string QuestionOrDefault => string.IsNullOrWhiteSpace(Question) ? DefaultQuestion : Question;
}
```

- [ ] **Step 5: Run the test to verify it passes**

Run: `cd samples/rest-function-tests && dotnet test`
Expected: `Passed! - Failed: 0, Passed: 3, Skipped: 0, Total: 3`

- [ ] **Step 6: Commit**

```bash
git add samples/rest-function-tests/WorkIQ.Rest.FunctionSample.Tests.csproj samples/rest-function-tests/AskRequestTests.cs samples/rest-function/AskRequest.cs
git commit -m "Add AskRequest model with siteUrl/question JSON binding"
```

---

### Task 3: Chat message construction (`ChatMessageBuilder`, `TimeZoneHelper`)

**Files:**
- Create: `samples/rest-function-tests/ChatMessageBuilderTests.cs`
- Create: `samples/rest-function/ChatMessageBuilder.cs`
- Create: `samples/rest-function/TimeZoneHelper.cs`

**Interfaces:**
- Consumes: nothing from earlier tasks.
- Produces: `ChatMessageBuilder.BuildMessageText(string siteUrl, string question) -> string` and `ChatMessageBuilder.BuildChatRequestBody(string siteUrl, string question, string timeZone) -> string` (JSON). `TimeZoneHelper.GetIanaTimeZoneId() -> string`.

- [ ] **Step 1: Write the failing tests**

`samples/rest-function-tests/ChatMessageBuilderTests.cs`:

```csharp
using Xunit;

namespace WorkIQ.Rest.FunctionSample.Tests;

public class ChatMessageBuilderTests
{
    [Fact]
    public void BuildMessageText_FoldsSiteUrlAndQuestionTogether()
    {
        var text = ChatMessageBuilder.BuildMessageText(
            "https://contoso.sharepoint.com/sites/ProjectX",
            "What are the recent updates on this site?");

        Assert.Contains("https://contoso.sharepoint.com/sites/ProjectX", text);
        Assert.Contains("What are the recent updates on this site?", text);
    }

    [Fact]
    public void BuildChatRequestBody_ProducesExpectedJsonShape()
    {
        var json = ChatMessageBuilder.BuildChatRequestBody(
            "https://contoso.sharepoint.com/sites/ProjectX",
            "Summarize recent activity.",
            "America/New_York");

        using var doc = System.Text.Json.JsonDocument.Parse(json);
        var root = doc.RootElement;

        Assert.Contains("https://contoso.sharepoint.com/sites/ProjectX", root.GetProperty("message").GetProperty("text").GetString());
        Assert.Contains("Summarize recent activity.", root.GetProperty("message").GetProperty("text").GetString());
        Assert.Equal("America/New_York", root.GetProperty("locationHint").GetProperty("timeZone").GetString());
        Assert.False(root.TryGetProperty("contextualResources", out _));
    }
}
```

The last assertion enforces the design decision directly: no `contextualResources` field, since site scoping is phrasing-based per the spec.

- [ ] **Step 2: Run the tests to verify they fail**

Run: `cd samples/rest-function-tests && dotnet test`
Expected: build FAILS — `ChatMessageBuilder` doesn't exist yet.

- [ ] **Step 3: Implement `ChatMessageBuilder` and `TimeZoneHelper`**

`samples/rest-function/ChatMessageBuilder.cs`:

```csharp
using System.Text.Json;

namespace WorkIQ.Rest.FunctionSample;

public static class ChatMessageBuilder
{
    public static string BuildMessageText(string siteUrl, string question) =>
        $"Using the SharePoint site {siteUrl} as the source, {question}";

    public static string BuildChatRequestBody(string siteUrl, string question, string timeZone)
    {
        return JsonSerializer.Serialize(new
        {
            message = new { text = BuildMessageText(siteUrl, question) },
            locationHint = new { timeZone },
        });
    }
}
```

`samples/rest-function/TimeZoneHelper.cs` (ported from `rest-console/Program.cs`'s inline timezone resolution):

```csharp
namespace WorkIQ.Rest.FunctionSample;

public static class TimeZoneHelper
{
    public static string GetIanaTimeZoneId()
    {
        try
        {
            return TimeZoneInfo.Local.HasIanaId
                ? TimeZoneInfo.Local.Id
                : TimeZoneInfo.TryConvertWindowsIdToIanaId(TimeZoneInfo.Local.Id, out var iana)
                    ? iana
                    : "UTC";
        }
        catch
        {
            return "UTC";
        }
    }
}
```

- [ ] **Step 4: Run the tests to verify they pass**

Run: `cd samples/rest-function-tests && dotnet test`
Expected: `Passed! - Failed: 0, Passed: 5, Skipped: 0, Total: 5`

- [ ] **Step 5: Commit**

```bash
git add samples/rest-function-tests/ChatMessageBuilderTests.cs samples/rest-function/ChatMessageBuilder.cs samples/rest-function/TimeZoneHelper.cs
git commit -m "Add ChatMessageBuilder and TimeZoneHelper for WorkIQ chat requests"
```

---

### Task 4: Work IQ REST client (`WorkIqClient`)

**Files:**
- Create: `samples/rest-function-tests/WorkIqClientTests.cs`
- Create: `samples/rest-function/WorkIqOptions.cs`
- Create: `samples/rest-function/IWorkIqClient.cs`
- Create: `samples/rest-function/WorkIqClient.cs`

**Interfaces:**
- Consumes: `ChatMessageBuilder.BuildChatRequestBody`, `TimeZoneHelper.GetIanaTimeZoneId` (Task 3).
- Produces: `WorkIqOptions { ClientId, TenantId, ClientSecret, ApiBase, Scope }` (all `required string`). `WorkIqResult(bool IsSuccess, int StatusCode, string Body, string? ConversationId = null)`. `IWorkIqClient` with `CreateConversationAsync(string accessToken, CancellationToken = default) -> Task<WorkIqResult>` and `ChatAsync(string accessToken, string conversationId, string siteUrl, string question, CancellationToken = default) -> Task<WorkIqResult>`.

- [ ] **Step 1: Write the failing tests**

`samples/rest-function-tests/WorkIqClientTests.cs`:

```csharp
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
```

- [ ] **Step 2: Run the tests to verify they fail**

Run: `cd samples/rest-function-tests && dotnet test`
Expected: build FAILS — `WorkIqOptions`, `WorkIqClient` don't exist yet.

- [ ] **Step 3: Implement `WorkIqOptions`, `IWorkIqClient`, `WorkIqClient`**

`samples/rest-function/WorkIqOptions.cs`:

```csharp
namespace WorkIQ.Rest.FunctionSample;

public sealed class WorkIqOptions
{
    public required string ClientId { get; set; }
    public required string TenantId { get; set; }
    public required string ClientSecret { get; set; }
    public required string ApiBase { get; set; }
    public required string Scope { get; set; }
}
```

`samples/rest-function/IWorkIqClient.cs`:

```csharp
namespace WorkIQ.Rest.FunctionSample;

public sealed record WorkIqResult(bool IsSuccess, int StatusCode, string Body, string? ConversationId = null);

public interface IWorkIqClient
{
    Task<WorkIqResult> CreateConversationAsync(string accessToken, CancellationToken cancellationToken = default);

    Task<WorkIqResult> ChatAsync(string accessToken, string conversationId, string siteUrl, string question, CancellationToken cancellationToken = default);
}
```

`samples/rest-function/WorkIqClient.cs`:

```csharp
using System.Net.Http.Headers;
using System.Text;
using System.Text.Json;
using Microsoft.Extensions.Options;

namespace WorkIQ.Rest.FunctionSample;

public sealed class WorkIqClient : IWorkIqClient
{
    private readonly HttpClient _http;

    public WorkIqClient(HttpClient http, IOptions<WorkIqOptions> options)
    {
        _http = http;
        _http.BaseAddress = new Uri(options.Value.ApiBase);
    }

    public async Task<WorkIqResult> CreateConversationAsync(string accessToken, CancellationToken cancellationToken = default)
    {
        using var request = new HttpRequestMessage(HttpMethod.Post, "/rest/conversations")
        {
            Content = new StringContent("{}", Encoding.UTF8, "application/json"),
        };
        request.Headers.Authorization = new AuthenticationHeaderValue("Bearer", accessToken);

        using var response = await _http.SendAsync(request, cancellationToken);
        var body = await response.Content.ReadAsStringAsync(cancellationToken);

        if (!response.IsSuccessStatusCode)
        {
            return new WorkIqResult(false, (int)response.StatusCode, body);
        }

        using var doc = JsonDocument.Parse(body);
        var conversationId = doc.RootElement.GetProperty("id").GetString();
        return new WorkIqResult(true, (int)response.StatusCode, body, conversationId);
    }

    public async Task<WorkIqResult> ChatAsync(string accessToken, string conversationId, string siteUrl, string question, CancellationToken cancellationToken = default)
    {
        var timeZone = TimeZoneHelper.GetIanaTimeZoneId();
        var bodyJson = ChatMessageBuilder.BuildChatRequestBody(siteUrl, question, timeZone);

        using var request = new HttpRequestMessage(HttpMethod.Post, $"/rest/conversations/{conversationId}/chat")
        {
            Content = new StringContent(bodyJson, Encoding.UTF8, "application/json"),
        };
        request.Headers.Authorization = new AuthenticationHeaderValue("Bearer", accessToken);

        using var response = await _http.SendAsync(request, cancellationToken);
        var responseBody = await response.Content.ReadAsStringAsync(cancellationToken);

        return new WorkIqResult(response.IsSuccessStatusCode, (int)response.StatusCode, responseBody);
    }
}
```

- [ ] **Step 4: Run the tests to verify they pass**

Run: `cd samples/rest-function-tests && dotnet test`
Expected: `Passed! - Failed: 0, Passed: 8, Skipped: 0, Total: 8`

- [ ] **Step 5: Commit**

```bash
git add samples/rest-function-tests/WorkIqClientTests.cs samples/rest-function/WorkIqOptions.cs samples/rest-function/IWorkIqClient.cs samples/rest-function/WorkIqClient.cs
git commit -m "Add WorkIqClient for creating conversations and sending chat messages"
```

---

### Task 5: OBO token exchange (`WorkIqOboTokenExchanger`)

**Files:**
- Create: `samples/rest-function/WorkIqTokenExchangeException.cs`
- Create: `samples/rest-function/IWorkIqTokenExchanger.cs`
- Create: `samples/rest-function/WorkIqOboTokenExchanger.cs`

**Interfaces:**
- Consumes: `WorkIqOptions` (Task 4).
- Produces: `IWorkIqTokenExchanger.GetWorkIqAccessTokenAsync(string userAccessToken, CancellationToken = default) -> Task<string>`, throwing `WorkIqTokenExchangeException(string ErrorCode, string Message, string? Claims = null)` on failure. `Claims` (Task 6 reads this) carries a Conditional Access claims challenge when present — see the Global Constraints note on `MsalServiceException.Claims`.

This task has no unit tests — see the "File Structure" section above for why. It's verified manually via Postman in Task 8.

- [ ] **Step 1: Implement the exception type**

`samples/rest-function/WorkIqTokenExchangeException.cs`:

```csharp
namespace WorkIQ.Rest.FunctionSample;

public sealed class WorkIqTokenExchangeException : Exception
{
    public string ErrorCode { get; }

    public string? Claims { get; }

    public WorkIqTokenExchangeException(string errorCode, string message, string? claims = null) : base(message)
    {
        ErrorCode = errorCode;
        Claims = claims;
    }
}
```

- [ ] **Step 2: Implement the interface**

`samples/rest-function/IWorkIqTokenExchanger.cs`:

```csharp
namespace WorkIQ.Rest.FunctionSample;

public interface IWorkIqTokenExchanger
{
    Task<string> GetWorkIqAccessTokenAsync(string userAccessToken, CancellationToken cancellationToken = default);
}
```

- [ ] **Step 3: Implement the MSAL-based OBO exchanger**

`samples/rest-function/WorkIqOboTokenExchanger.cs`:

```csharp
using Microsoft.Extensions.Options;
using Microsoft.Identity.Client;

namespace WorkIQ.Rest.FunctionSample;

public sealed class WorkIqOboTokenExchanger : IWorkIqTokenExchanger
{
    private readonly IConfidentialClientApplication _app;
    private readonly string _scope;

    public WorkIqOboTokenExchanger(IOptions<WorkIqOptions> options)
    {
        var o = options.Value;
        _scope = o.Scope;
        _app = ConfidentialClientApplicationBuilder
            .Create(o.ClientId)
            .WithClientSecret(o.ClientSecret)
            .WithAuthority($"https://login.microsoftonline.com/{o.TenantId}")
            .Build();
    }

    public async Task<string> GetWorkIqAccessTokenAsync(string userAccessToken, CancellationToken cancellationToken = default)
    {
        try
        {
            var result = await _app
                .AcquireTokenOnBehalfOf(new[] { _scope }, new UserAssertion(userAccessToken))
                .ExecuteAsync(cancellationToken);
            return result.AccessToken;
        }
        catch (MsalServiceException ex)
        {
            // Per https://learn.microsoft.com/en-us/dotnet/api/microsoft.identity.client.msalserviceexception.claims:
            // a confidential client doing OBO should surface ex.Claims to the caller as part of an
            // HTTP unauthorized response rather than retrying, so the caller can satisfy the claims challenge.
            throw new WorkIqTokenExchangeException(ex.ErrorCode, ex.Message, ex.Claims);
        }
        catch (MsalClientException ex)
        {
            throw new WorkIqTokenExchangeException(ex.ErrorCode, ex.Message);
        }
    }
}
```

(`MsalUiRequiredException` derives from `MsalServiceException`, so the first catch clause handles it too — e.g. consent-required errors and Conditional Access claims challenges. `MsalClientException` is a client-side failure and doesn't carry a `Claims` property.)

- [ ] **Step 4: Build to verify it compiles**

Run: `cd samples/rest-function && dotnet build`
Expected: `Build succeeded. 0 Warning(s). 0 Error(s).`

- [ ] **Step 5: Commit**

```bash
git add samples/rest-function/WorkIqTokenExchangeException.cs samples/rest-function/IWorkIqTokenExchanger.cs samples/rest-function/WorkIqOboTokenExchanger.cs
git commit -m "Add MSAL on-behalf-of token exchange for the WorkIQAgent.Ask scope"
```

---

### Task 6: The HTTP trigger (`AskSharePointFunction`)

**Files:**
- Create: `samples/rest-function-tests/AskSharePointFunctionTests.cs`
- Create: `samples/rest-function/AskSharePointFunction.cs`

**Interfaces:**
- Consumes: `AskRequest` (Task 2), `IWorkIqClient`/`WorkIqResult` (Task 4), `IWorkIqTokenExchanger`/`WorkIqTokenExchangeException` (Task 5, including its `Claims` property).
- Produces: `AskSharePointFunction` with constructor `(IWorkIqTokenExchanger, IWorkIqClient, ILogger<AskSharePointFunction>)`, HTTP-triggered `Run(HttpRequest) -> Task<IActionResult>` at route `POST /ask`. On a claims-challenge OBO failure it sets a `WWW-Authenticate` response header per RFC 6750 §3.1, per the Global Constraints note. Internal helpers `ExtractBearerToken(HttpRequest) -> string?` and `RelayWorkIqResponse(WorkIqResult) -> ContentResult` (both `internal static`, used directly by tests in the same assembly's `InternalsVisibleTo`-free access since the test project only calls `Run` — no `InternalsVisibleTo` needed as these helpers aren't tested directly here).

- [ ] **Step 1: Write the failing tests**

`samples/rest-function-tests/AskSharePointFunctionTests.cs`:

```csharp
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

        public Task<WorkIqResult> CreateConversationAsync(string accessToken, CancellationToken cancellationToken = default) =>
            Task.FromResult(CreateResult);

        public Task<WorkIqResult> ChatAsync(string accessToken, string conversationId, string siteUrl, string question, CancellationToken cancellationToken = default) =>
            Task.FromResult(ChatResult);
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
}
```

- [ ] **Step 2: Run the tests to verify they fail**

Run: `cd samples/rest-function-tests && dotnet test`
Expected: build FAILS — `AskSharePointFunction` doesn't exist yet.

- [ ] **Step 3: Implement `AskSharePointFunction`**

`samples/rest-function/AskSharePointFunction.cs`:

```csharp
using System.Net;
using System.Text.Json;
using Microsoft.AspNetCore.Http;
using Microsoft.AspNetCore.Mvc;
using Microsoft.Azure.Functions.Worker;
using Microsoft.Extensions.Logging;

namespace WorkIQ.Rest.FunctionSample;

public sealed class AskSharePointFunction
{
    private readonly IWorkIqTokenExchanger _tokenExchanger;
    private readonly IWorkIqClient _workIqClient;
    private readonly ILogger<AskSharePointFunction> _logger;

    public AskSharePointFunction(IWorkIqTokenExchanger tokenExchanger, IWorkIqClient workIqClient, ILogger<AskSharePointFunction> logger)
    {
        _tokenExchanger = tokenExchanger;
        _workIqClient = workIqClient;
        _logger = logger;
    }

    [Function("Ask")]
    public async Task<IActionResult> Run(
        [HttpTrigger(AuthorizationLevel.Anonymous, "post", Route = "ask")] HttpRequest req)
    {
        var cancellationToken = req.HttpContext.RequestAborted;

        var userAccessToken = ExtractBearerToken(req);
        if (userAccessToken is null)
        {
            return new ObjectResult(new { error = "Missing or malformed Authorization header. Expected 'Bearer <token>'." })
            {
                StatusCode = (int)HttpStatusCode.Unauthorized,
            };
        }

        AskRequest? askRequest = null;
        try
        {
            if (req.ContentLength is > 0)
            {
                askRequest = await JsonSerializer.DeserializeAsync<AskRequest>(req.Body, cancellationToken: cancellationToken);
            }
        }
        catch (JsonException)
        {
            // Falls through to the siteUrl-required check below.
        }

        if (askRequest is null || string.IsNullOrWhiteSpace(askRequest.SiteUrl))
        {
            return new BadRequestObjectResult(new { error = "'siteUrl' is required." });
        }

        string workIqAccessToken;
        try
        {
            workIqAccessToken = await _tokenExchanger.GetWorkIqAccessTokenAsync(userAccessToken, cancellationToken);
        }
        catch (WorkIqTokenExchangeException ex)
        {
            _logger.LogError(ex, "OBO token exchange failed: {ErrorCode}", ex.ErrorCode);

            if (!string.IsNullOrEmpty(ex.Claims))
            {
                // RFC 6750 §3.1 bearer challenge, carrying the claims challenge the caller must
                // resubmit (e.g. step-up MFA) when re-acquiring its token — see the OBO flow's
                // "gaining consent"/Conditional Access guidance.
                req.HttpContext.Response.Headers["WWW-Authenticate"] =
                    $"Bearer error=\"insufficient_claims\", claims=\"{ex.Claims}\"";
            }

            return new ObjectResult(new { error = "Failed to obtain a Work IQ access token.", errorCode = ex.ErrorCode, detail = ex.Message, claims = ex.Claims })
            {
                StatusCode = (int)HttpStatusCode.Unauthorized,
            };
        }

        WorkIqResult createResult;
        try
        {
            createResult = await _workIqClient.CreateConversationAsync(workIqAccessToken, cancellationToken);
        }
        catch (HttpRequestException ex)
        {
            _logger.LogError(ex, "Network error calling Work IQ create-conversation endpoint");
            return new ObjectResult(new { error = ex.Message }) { StatusCode = (int)HttpStatusCode.BadGateway };
        }

        if (!createResult.IsSuccess)
        {
            return RelayWorkIqResponse(createResult);
        }

        WorkIqResult chatResult;
        try
        {
            chatResult = await _workIqClient.ChatAsync(
                workIqAccessToken,
                createResult.ConversationId!,
                askRequest.SiteUrl,
                askRequest.QuestionOrDefault,
                cancellationToken);
        }
        catch (HttpRequestException ex)
        {
            _logger.LogError(ex, "Network error calling Work IQ chat endpoint");
            return new ObjectResult(new { error = ex.Message }) { StatusCode = (int)HttpStatusCode.BadGateway };
        }

        return RelayWorkIqResponse(chatResult);
    }

    internal static string? ExtractBearerToken(HttpRequest req)
    {
        var header = req.Headers.Authorization.ToString();
        const string prefix = "Bearer ";
        if (string.IsNullOrEmpty(header) || !header.StartsWith(prefix, StringComparison.OrdinalIgnoreCase))
        {
            return null;
        }

        var token = header[prefix.Length..].Trim();
        return token.Length == 0 ? null : token;
    }

    internal static ContentResult RelayWorkIqResponse(WorkIqResult result) => new()
    {
        StatusCode = result.StatusCode,
        Content = result.Body,
        ContentType = "application/json",
    };
}
```

- [ ] **Step 4: Run the tests to verify they pass**

Run: `cd samples/rest-function-tests && dotnet test`
Expected: `Passed! - Failed: 0, Passed: 14, Skipped: 0, Total: 14`

- [ ] **Step 5: Commit**

```bash
git add samples/rest-function-tests/AskSharePointFunctionTests.cs samples/rest-function/AskSharePointFunction.cs
git commit -m "Add AskSharePointFunction HTTP trigger orchestrating OBO and WorkIQ calls"
```

---

### Task 7: Wire dependency injection and verify the full build

**Files:**
- Modify: `samples/rest-function/Program.cs`

**Interfaces:**
- Consumes: `WorkIqOptions` (Task 4), `IWorkIqClient`/`WorkIqClient` (Task 4), `IWorkIqTokenExchanger`/`WorkIqOboTokenExchanger` (Task 5).
- Produces: nothing new — this task only wires existing pieces together so the Function host can actually resolve `AskSharePointFunction`'s constructor dependencies at runtime.

- [ ] **Step 1: Update `Program.cs` with DI registrations**

`samples/rest-function/Program.cs`:

```csharp
using Microsoft.Azure.Functions.Worker.Builder;
using Microsoft.Extensions.DependencyInjection;
using Microsoft.Extensions.Hosting;
using WorkIQ.Rest.FunctionSample;

var builder = FunctionsApplication.CreateBuilder(args);

builder.ConfigureFunctionsWebApplication();

builder.Services.Configure<WorkIqOptions>(builder.Configuration.GetSection("WorkIq"));
builder.Services.AddHttpClient<IWorkIqClient, WorkIqClient>();
builder.Services.AddSingleton<IWorkIqTokenExchanger, WorkIqOboTokenExchanger>();

builder.Build().Run();
```

- [ ] **Step 2: Build the main project**

Run: `cd samples/rest-function && dotnet build`
Expected: `Build succeeded. 0 Warning(s). 0 Error(s).`

- [ ] **Step 3: Run the full test suite**

Run: `cd samples/rest-function-tests && dotnet test`
Expected: `Passed! - Failed: 0, Passed: 14, Skipped: 0, Total: 14`

- [ ] **Step 4: Commit**

```bash
git add samples/rest-function/Program.cs
git commit -m "Wire WorkIqOptions, WorkIqClient, and WorkIqOboTokenExchanger into DI"
```

---

### Task 8: Entra app registration, local settings, and Postman verification

**Files:**
- Modify: `samples/rest-function/local.settings.json` (not committed — gitignored)
- Create: `samples/rest-function/README.md`

**Interfaces:**
- Consumes: the full Function app from Tasks 1–7.
- Produces: a documented, manually-verified end-to-end flow (Postman → OBO → Work IQ). This is the plan's final deliverable.

- [ ] **Step 1: Install Azure Functions Core Tools**

`func` isn't installed in this environment. Install it via npm (Node.js/npm are already available):

```bash
npm install -g azure-functions-core-tools@4 --unsafe-perm true
```

Verify: `func --version` should print a `4.x` version.

- [ ] **Step 2: Register the Entra app (Entra admin center — manual, no Azure CLI available)**

1. Go to the [Microsoft Entra admin center](https://entra.microsoft.com) → **Entra ID** → **App registrations** → **New registration**.
2. Name it (e.g. "WorkIQ Function Sample"), set **Supported account types** to **Accounts in this organizational directory only**, select **Register**.
3. Copy the **Application (client) ID** — this is `APP_ID`. Copy the **Directory (tenant) ID** from the Entra ID overview page — this is `TENANT_ID`.
4. **Expose an API** → **Add** next to Application ID URI (accept the default `api://<APP_ID>`) → **Add a scope**:
   - Scope name: `access_as_user`
   - Who can consent: **Admins and users**
   - Admin/user consent display name and description: any descriptive text
   - State: **Enabled**
5. **Authentication** → **Add a platform** → **Mobile and desktop applications**:
   - Check the suggested `https://login.microsoftonline.com/common/oauth2/nativeclient` redirect URI.
   - Under **Custom redirect URIs**, add `http://localhost` on its own row.
   - Under **Advanced settings**, set **Allow public client flows** to **Yes**. Save.
6. **API permissions** → **Add a permission** → **APIs my organization uses** → search `Work IQ` → **Delegated permissions** → select `WorkIQAgent.Ask` → **Add permissions**.
7. **Grant admin consent for [your tenant]** → confirm **Yes**.
8. **Certificates & secrets** → **New client secret** → copy the secret **value** immediately (it's only shown once) — this is `CLIENT_SECRET`.

- [ ] **Step 3: Fill in `local.settings.json`**

Edit `samples/rest-function/local.settings.json` (created in Task 1), replacing the placeholders:

```json
{
  "IsEncrypted": false,
  "Values": {
    "AzureWebJobsStorage": "UseDevelopmentStorage=true",
    "FUNCTIONS_WORKER_RUNTIME": "dotnet-isolated",
    "WorkIq__ClientId": "<APP_ID from step 2.3>",
    "WorkIq__TenantId": "<TENANT_ID from step 2.3>",
    "WorkIq__ClientSecret": "<CLIENT_SECRET from step 2.8>",
    "WorkIq__ApiBase": "https://workiq.svc.cloud.microsoft",
    "WorkIq__Scope": "api://workiq.svc.cloud.microsoft/WorkIQAgent.Ask"
  }
}
```

This file is gitignored — it will not be committed.

- [ ] **Step 4: Start the Function locally**

```bash
cd samples/rest-function && func start
```

Expected: the host starts and logs an `Ask: [POST] http://localhost:7071/api/ask` endpoint.

- [ ] **Step 5: Configure Postman to simulate the SPFx caller**

In a Postman request's **Authorization** tab, choose **OAuth 2.0** with:
- Grant type: **Authorization Code (With PKCE)**
- Auth URL: `https://login.microsoftonline.com/<TENANT_ID>/oauth2/v2.0/authorize`
- Access Token URL: `https://login.microsoftonline.com/<TENANT_ID>/oauth2/v2.0/token`
- Client ID: `<APP_ID>`
- Scope: `api://<APP_ID>/access_as_user offline_access openid profile`
- Callback URL: `http://localhost`

Click **Get New Access Token**, sign in interactively, and use the resulting token.

- [ ] **Step 6: Send the test request**

`POST http://localhost:7071/api/ask` with the Postman-acquired bearer token and body:

```json
{
  "siteUrl": "https://contoso.sharepoint.com/sites/ProjectX",
  "question": "What are the recent updates on this site?"
}
```

Expected: `200 OK` with Work IQ's chat response JSON (or a relayed Work IQ/OBO error — see the README's troubleshooting table for what specific errors mean).

- [ ] **Step 7: Write the README**

`samples/rest-function/README.md`:

```markdown
# WorkIQ.Rest.FunctionSample

An Azure Function (isolated worker, .NET 10) that receives a delegated bearer
token — simulating what an SPFx web part would present — exchanges it via
on-behalf-of (OBO) for a Work IQ access token, and asks Work IQ a question
scoped to a caller-supplied SharePoint site URL.

See the design spec for the full architecture and rationale:
`../docs/superpowers/specs/2026-07-30-workiq-function-obo-design.md`.

## One-time setup

### 1. Install Azure Functions Core Tools

```bash
npm install -g azure-functions-core-tools@4 --unsafe-perm true
```

### 2. Register the Entra app

In the [Microsoft Entra admin center](https://entra.microsoft.com):

1. **App registrations** → **New registration**. Single-tenant. Copy the
   **Application (client) ID** (`APP_ID`) and **Directory (tenant) ID**
   (`TENANT_ID`).
2. **Expose an API** → accept the default `api://<APP_ID>` → **Add a scope**
   named `access_as_user`, consentable by admins and users, enabled.
3. **Authentication** → add a **Mobile and desktop applications** platform
   with redirect URIs `https://login.microsoftonline.com/common/oauth2/nativeclient`
   and `http://localhost`. Set **Allow public client flows** to **Yes**.
4. **API permissions** → add the delegated **WorkIQAgent.Ask** permission
   from **Work IQ** → **Grant admin consent**.
5. **Certificates & secrets** → **New client secret** → copy the value
   immediately (`CLIENT_SECRET`).

### 3. Configure `local.settings.json`

Not committed to git. Create it next to this README:

```json
{
  "IsEncrypted": false,
  "Values": {
    "AzureWebJobsStorage": "UseDevelopmentStorage=true",
    "FUNCTIONS_WORKER_RUNTIME": "dotnet-isolated",
    "WorkIq__ClientId": "<APP_ID>",
    "WorkIq__TenantId": "<TENANT_ID>",
    "WorkIq__ClientSecret": "<CLIENT_SECRET>",
    "WorkIq__ApiBase": "https://workiq.svc.cloud.microsoft",
    "WorkIq__Scope": "api://workiq.svc.cloud.microsoft/WorkIQAgent.Ask"
  }
}
```

## Running

```bash
func start
```

## Testing with Postman (simulating an SPFx caller)

Configure the request's **Authorization** tab as **OAuth 2.0**:

| Field | Value |
| --- | --- |
| Grant type | Authorization Code (With PKCE) |
| Auth URL | `https://login.microsoftonline.com/<TENANT_ID>/oauth2/v2.0/authorize` |
| Access Token URL | `https://login.microsoftonline.com/<TENANT_ID>/oauth2/v2.0/token` |
| Client ID | `<APP_ID>` |
| Scope | `api://<APP_ID>/access_as_user offline_access openid profile` |
| Callback URL | `http://localhost` |

Click **Get New Access Token**, sign in, then:

```
POST http://localhost:7071/api/ask
Authorization: Bearer <token from Postman>
Content-Type: application/json

{
  "siteUrl": "https://contoso.sharepoint.com/sites/ProjectX",
  "question": "What are the recent updates on this site?"
}
```

## Troubleshooting

| Symptom | Cause |
| --- | --- |
| `401` "Missing or malformed Authorization header" | No `Authorization: Bearer <token>` header sent. |
| `400` "'siteUrl' is required" | Request body missing, not JSON, or missing `siteUrl`. |
| `401` "Failed to obtain a Work IQ access token" with `errorCode: AADSTS65001` | Admin consent for `WorkIQAgent.Ask` wasn't granted — rerun step 4 above. |
| `401` with a `claims` value and a `WWW-Authenticate: Bearer error="insufficient_claims"...` header | The downstream call requires a Conditional Access step-up (e.g. MFA). A real SPFx caller would parse the header and re-acquire its token with that claims challenge; for manual testing this usually means the signed-in account needs to complete the required step-up once, interactively. |
| `401` with a different `AADSTS...` code | Check the code against [Entra ID error codes](https://learn.microsoft.com/en-us/entra/identity-platform/reference-error-codes) — often a token audience/tenant mismatch. |
| Relayed `403` from Work IQ | The signed-in user isn't on a usage-based billing plan for Work IQ, or hasn't had their Copilot license propagate yet (15–30 min). |
```

- [ ] **Step 8: Commit**

```bash
git add samples/rest-function/README.md
git commit -m "Add rest-function README with Entra setup and Postman testing steps"
```

(Do not `git add` `local.settings.json` — confirm with `git status` that it's absent before committing.)
