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
