namespace WorkIQ.Rest.FunctionSample;

public sealed record WorkIqResult(bool IsSuccess, int StatusCode, string Body, string? ConversationId = null);

public interface IWorkIqClient
{
    Task<WorkIqResult> CreateConversationAsync(string accessToken, CancellationToken cancellationToken = default);

    Task<WorkIqResult> ChatAsync(string accessToken, string conversationId, string siteUrl, string question, CancellationToken cancellationToken = default);
}
