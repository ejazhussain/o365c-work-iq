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
