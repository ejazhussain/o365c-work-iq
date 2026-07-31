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

    [Fact]
    public void Deserializes_ConversationId_WhenPresent()
    {
        var request = JsonSerializer.Deserialize<AskRequest>(
            """{"siteUrl":"https://contoso.sharepoint.com/sites/ProjectX","question":"What changed?","conversationId":"conv-123"}""");

        Assert.Equal("conv-123", request!.ConversationId);
    }

    [Fact]
    public void ConversationId_IsNull_WhenNotPresent()
    {
        var request = JsonSerializer.Deserialize<AskRequest>(
            """{"siteUrl":"https://contoso.sharepoint.com/sites/ProjectX"}""");

        Assert.Null(request!.ConversationId);
    }
}
