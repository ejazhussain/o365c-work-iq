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
