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
