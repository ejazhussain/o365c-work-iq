# WorkIQ.Rest.FunctionSample

An Azure Function (isolated worker, .NET 10) that receives a delegated bearer
token — simulating what an SPFx web part would present — exchanges it via
on-behalf-of (OBO) for a Work IQ access token, and asks Work IQ a question
scoped to a caller-supplied SharePoint site URL.

See the design spec for the full architecture and rationale:
`../docs/superpowers/specs/2026-07-30-workiq-function-obo-design.md`.

## One-time setup

### 1. Install Azure Functions Core Tools

```bash
npm install -g azure-functions-core-tools@4 --unsafe-perm true
```

### 2. Register the Entra app

In the [Microsoft Entra admin center](https://entra.microsoft.com):

1. **App registrations** → **New registration**. Single-tenant. Copy the
   **Application (client) ID** (`APP_ID`) and **Directory (tenant) ID**
   (`TENANT_ID`).
2. **Expose an API** → accept the default `api://<APP_ID>` → **Add a scope**
   named `access_as_user`, consentable by admins and users, enabled.
3. **Authentication** → add a **Mobile and desktop applications** platform
   with redirect URIs `https://login.microsoftonline.com/common/oauth2/nativeclient`
   and `http://localhost`. Set **Allow public client flows** to **Yes**.
4. **API permissions** → add the delegated **WorkIQAgent.Ask** permission
   from **Work IQ** → **Grant admin consent**.
5. **Certificates & secrets** → **New client secret** → copy the value
   immediately (`CLIENT_SECRET`).

### 3. Configure `local.settings.json`

Not committed to git (gitignored). A placeholder version already exists
next to this README — fill in the three `<...>` values from step 2:

```json
{
  "IsEncrypted": false,
  "Values": {
    "AzureWebJobsStorage": "UseDevelopmentStorage=true",
    "FUNCTIONS_WORKER_RUNTIME": "dotnet-isolated",
    "WorkIq__ClientId": "<APP_ID>",
    "WorkIq__TenantId": "<TENANT_ID>",
    "WorkIq__ClientSecret": "<CLIENT_SECRET>",
    "WorkIq__ApiBase": "https://workiq.svc.cloud.microsoft",
    "WorkIq__Scope": "api://workiq.svc.cloud.microsoft/WorkIQAgent.Ask"
  }
}
```

## Running

```bash
func start
```

## Testing with Postman (simulating an SPFx caller)

Configure the request's **Authorization** tab as **OAuth 2.0**:

| Field | Value |
| --- | --- |
| Grant type | Authorization Code (With PKCE) |
| Auth URL | `https://login.microsoftonline.com/<TENANT_ID>/oauth2/v2.0/authorize` |
| Access Token URL | `https://login.microsoftonline.com/<TENANT_ID>/oauth2/v2.0/token` |
| Client ID | `<APP_ID>` |
| Scope | `api://<APP_ID>/access_as_user offline_access openid profile` |
| Callback URL | `http://localhost` |

Click **Get New Access Token**, sign in, then:

```
POST http://localhost:7071/api/ask
Authorization: Bearer <token from Postman>
Content-Type: application/json

{
  "siteUrl": "https://contoso.sharepoint.com/sites/ProjectX",
  "question": "What are the recent updates on this site?"
}
```

## Troubleshooting

| Symptom | Cause |
| --- | --- |
| `401` "Missing or malformed Authorization header" | No `Authorization: Bearer <token>` header sent. |
| `400` "'siteUrl' is required" | Request body missing, not JSON, or missing `siteUrl`. |
| `401` "Failed to obtain a Work IQ access token" with `errorCode: AADSTS65001` | Admin consent for `WorkIQAgent.Ask` wasn't granted — rerun step 4 above. |
| `401` with a `claims` value and a `WWW-Authenticate: Bearer error="insufficient_claims"...` header | The downstream call requires a Conditional Access step-up (e.g. MFA). A real SPFx caller would parse the header and re-acquire its token with that claims challenge; for manual testing this usually means the signed-in account needs to complete the required step-up once, interactively. |
| `401` with a different `AADSTS...` code | Check the code against [Entra ID error codes](https://learn.microsoft.com/en-us/entra/identity-platform/reference-error-codes) — often a token audience/tenant mismatch. |
| Relayed `403` from Work IQ | The signed-in user isn't on a usage-based billing plan for Work IQ, or hasn't had their Copilot license propagate yet (15–30 min). |
