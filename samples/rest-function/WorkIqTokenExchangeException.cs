namespace WorkIQ.Rest.FunctionSample;

public sealed class WorkIqTokenExchangeException : Exception
{
    public string ErrorCode { get; }

    public string? Claims { get; }

    public WorkIqTokenExchangeException(string errorCode, string message, string? claims = null) : base(message)
    {
        ErrorCode = errorCode;
        Claims = claims;
    }
}
