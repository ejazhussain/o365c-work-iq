namespace WorkIQ.Rest.FunctionSample;

public static class TimeZoneHelper
{
    public static string GetIanaTimeZoneId()
    {
        try
        {
            return TimeZoneInfo.Local.HasIanaId
                ? TimeZoneInfo.Local.Id
                : TimeZoneInfo.TryConvertWindowsIdToIanaId(TimeZoneInfo.Local.Id, out var iana)
                    ? iana
                    : "UTC";
        }
        catch
        {
            return "UTC";
        }
    }
}
