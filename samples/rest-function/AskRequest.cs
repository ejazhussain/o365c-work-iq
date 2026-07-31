using System.Text.Json.Serialization;

namespace WorkIQ.Rest.FunctionSample;

public sealed record AskRequest(
    [property: JsonPropertyName("siteUrl")] string? SiteUrl,
    [property: JsonPropertyName("question")] string? Question,
    [property: JsonPropertyName("conversationId")] string? ConversationId = null)
{
    public const string DefaultQuestion = "What are the recent updates on this site?";

    [JsonIgnore]
    public string QuestionOrDefault => string.IsNullOrWhiteSpace(Question) ? DefaultQuestion : Question;
}
