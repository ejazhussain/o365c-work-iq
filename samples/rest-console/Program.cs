using System.Net.Http.Headers;
using System.Text;
using System.Text.Json;
using Microsoft.Identity.Client;

// --- Configuration ---
const string ClientId = "7c0daa39-3f6f-4b4b-a6f3-9cc503375d33";
const string TenantId = "3f4d536c-9ebc-4eb1-8304-0f0f2f840b5d";
const string Scope    = "api://workiq.svc.cloud.microsoft/WorkIQAgent.Ask";
const string ApiBase  = "https://workiq.svc.cloud.microsoft/rest";

// --- 1. Sign the user in (interactive, system browser - no broker needed) ---
var app = PublicClientApplicationBuilder
    .Create(ClientId)
    .WithAuthority($"https://login.microsoftonline.com/{TenantId}")
    .WithDefaultRedirectUri()
    .Build();

AuthenticationResult auth;
try
{
    var accounts = await app.GetAccountsAsync();
    auth = await app.AcquireTokenSilent(new[] { Scope }, accounts.FirstOrDefault())
                    .ExecuteAsync();
}
catch (MsalUiRequiredException)
{
    auth = await app.AcquireTokenInteractive(new[] { Scope }).ExecuteAsync();
}

// --- 2. HttpClient ---
using var http = new HttpClient { BaseAddress = new Uri(ApiBase) };
http.DefaultRequestHeaders.Authorization =
    new AuthenticationHeaderValue("Bearer", auth.AccessToken);
http.DefaultRequestHeaders.Accept.Add(
    new MediaTypeWithQualityHeaderValue("application/json"));

// --- 3. Create a conversation (empty JSON body) ---
using var createResp = await http.PostAsync(
    "/rest/conversations",
    new StringContent("{}", Encoding.UTF8, "application/json"));

var createText = await createResp.Content.ReadAsStringAsync();
if (!createResp.IsSuccessStatusCode)
{
    Console.WriteLine($"{(int)createResp.StatusCode} {createResp.StatusCode}\n{createText}");
    return;
}

using var createDoc = JsonDocument.Parse(createText);
var conversationId = createDoc.RootElement.GetProperty("id").GetString();
Console.WriteLine($"Conversation created: {conversationId}");

// --- 4. Send a message to that conversation ---
using var msgResp = await http.PostAsync(
    $"/rest/conversations/{conversationId}/chat",
    new StringContent(BuildChatBody("What meetings do I have on Monday the 27th July 2026 ?"),
                      Encoding.UTF8, "application/json"));

var msgBody = await msgResp.Content.ReadAsStringAsync();
if (!msgResp.IsSuccessStatusCode)
{
    Console.WriteLine($"{(int)msgResp.StatusCode} {msgResp.StatusCode}\n{msgBody}");
    return;
}

// --- 5. Print the raw response so we can see the real shape ---
Console.WriteLine(msgBody);

// Builds the message body in the shape the Work IQ REST (Copilot Chat) API expects.
static string BuildChatBody(string message)
{
    // The Copilot Chat API requires an IANA timezone (e.g. "America/Los_Angeles"),
    // not a Windows timezone (e.g. "Pacific Standard Time").
    string tz;
    try
    {
        tz = TimeZoneInfo.Local.HasIanaId
            ? TimeZoneInfo.Local.Id
            : TimeZoneInfo.TryConvertWindowsIdToIanaId(TimeZoneInfo.Local.Id, out var iana)
                ? iana
                : "UTC";
    }
    catch { tz = "UTC"; }

    return JsonSerializer.Serialize(new
    {
        message = new { text = message },
        locationHint = new { timeZone = tz },
    });
}
