using System.Text.Json;

namespace WorkIQ.Rest.FunctionSample;

public static class ChatMessageBuilder
{
    private const string ScopeDisciplineInstruction =
        "Only use information found in the documents and pages of the specified SharePoint site to answer. " +
        "Do not rely on general knowledge, and do not use web search results, even if available.";

    public static string BuildMessageText(string siteUrl, string question) =>
        $"Using the SharePoint site {siteUrl} as the source, {question}";

    public static string BuildChatRequestBody(string siteUrl, string question, string timeZone)
    {
        return JsonSerializer.Serialize(new
        {
            message = new { text = BuildMessageText(siteUrl, question) },
            additionalContext = new[]
            {
                new { text = ScopeDisciplineInstruction },
            },
            locationHint = new { timeZone },
        });
    }
}
