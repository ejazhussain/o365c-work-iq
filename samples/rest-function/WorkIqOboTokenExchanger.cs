using Microsoft.Extensions.Options;
using Microsoft.Identity.Client;

namespace WorkIQ.Rest.FunctionSample;

public sealed class WorkIqOboTokenExchanger : IWorkIqTokenExchanger
{
    private readonly WorkIqOptions _options;
    private IConfidentialClientApplication? _app;

    public WorkIqOboTokenExchanger(IOptions<WorkIqOptions> options)
    {
        _options = options.Value;
    }

    public async Task<string> GetWorkIqAccessTokenAsync(string userAccessToken, CancellationToken cancellationToken = default)
    {
        try
        {
            // Built lazily (not in the constructor): this type is resolved via DI for every
            // request, including ones that should short-circuit to 401/400 before ever needing
            // an OBO exchange. Building eagerly meant a bad/placeholder config crashed every
            // request with an unhandled 500 instead of letting those early-exit paths work.
            _app ??= ConfidentialClientApplicationBuilder
                .Create(_options.ClientId)
                .WithClientSecret(_options.ClientSecret)
                .WithAuthority($"https://login.microsoftonline.com/{_options.TenantId}")
                .Build();

            var result = await _app
                .AcquireTokenOnBehalfOf(new[] { _options.Scope }, new UserAssertion(userAccessToken))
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
        catch (ArgumentException ex)
        {
            // Thrown by ConfidentialClientApplicationBuilder when ClientId/TenantId/ClientSecret
            // are missing or malformed (e.g. local.settings.json still has placeholder values) —
            // relay it the same way rather than letting it crash the request as an unhandled 500.
            throw new WorkIqTokenExchangeException("invalid_configuration", ex.Message);
        }
    }
}
