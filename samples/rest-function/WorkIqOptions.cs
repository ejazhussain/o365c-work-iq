namespace WorkIQ.Rest.FunctionSample;

public sealed class WorkIqOptions
{
    public required string ClientId { get; set; }
    public required string TenantId { get; set; }
    public required string ClientSecret { get; set; }
    public required string ApiBase { get; set; }
    public required string Scope { get; set; }
}
