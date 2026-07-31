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
        if (string.IsNullOrWhiteSpace(askRequest.ConversationId))
        {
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
        }
        else
        {
            // Continuing an existing conversation — the caller already has a conversationId from
            // a prior /api/ask response, so there's no need to create a new one.
            createResult = new WorkIqResult(true, (int)HttpStatusCode.OK, string.Empty, askRequest.ConversationId);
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
