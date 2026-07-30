namespace WorkIQ.Rest.FunctionSample;

public interface IWorkIqTokenExchanger
{
    Task<string> GetWorkIqAccessTokenAsync(string userAccessToken, CancellationToken cancellationToken = default);
}
