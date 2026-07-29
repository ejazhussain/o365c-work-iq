# WorkIQ Azure Function Sample (OBO, SharePoint-grounded) — Design

## Context

`samples/rest-console` (`WorkIQ.Rest.ConsoleSample`) is a working console sample that:

1. Signs the user in interactively via MSAL (`Microsoft.Identity.Client`) as a **public client**, acquiring a delegated token for scope `api://workiq.svc.cloud.microsoft/WorkIQAgent.Ask`.
2. Calls the WorkIQ REST (Copilot Chat) API: `POST /rest/conversations` to create a conversation, then `POST /rest/conversations/{id}/chat` to send a message, printing the raw JSON response.

The end goal is a flow where an SPFx web part (running with the signed-in user's context) calls a backend Azure Function, which in turn calls the WorkIQ API on behalf of that user.

This spec was originally scoped as a two-step plan — a token pass-through Function first, real on-behalf-of (OBO) later — based on the assumption that OBO wasn't a documented pattern for this API (only the community [work-iq-samples](https://github.com/microsoft/work-iq-samples) repo had been checked at that point, and it explicitly scopes itself to interactive public-client auth). Checking the official Microsoft Learn documentation corrected that assumption, so this spec now goes straight to the real OBO flow. See "Research findings" below.

## Research findings (Microsoft Learn, checked 2026-07-30)

- **Protocol choice.** The [Work IQ API overview](https://learn.microsoft.com/en-us/microsoft-365/copilot/extensibility/work-iq/api-overview) gives an explicit protocol-selection guide: use **REST** when *"you're building an app or service that calls Work IQ programmatically"* / *"my web app sends a question to Work IQ and renders the reply"* — this is our exact scenario. A2A is for agent-to-agent delegation; MCP is for LLM-based tool use.
- **OBO is documented and recommended**, not an unverified pattern. The [Work IQ A2A quickstart](https://learn.microsoft.com/en-us/microsoft-365/copilot/extensibility/work-iq/a2a/quickstart) has an explicit callout: *"If your application is a server-side service that calls Work IQ on behalf of an end user (for example, a web agent that signs the user in and then forwards their identity to Work IQ), use a confidential-client registration with a client secret or certificate. Exchange the user's token by using the On-Behalf-Of (OBO) flow. The Work IQ API surface and the WorkIQAgent.Ask delegated permission are the same in both flows."* This describes our SPFx → Function → WorkIQ scenario directly, and applies equally to the REST API (same permission, same API surface).
- **SharePoint scoping has a real API parameter — but only at file level, not site level.** The [chat endpoint reference](https://learn.microsoft.com/en-us/microsoft-365/copilot/extensibility/work-iq/rest/copilotconversation-chat) documents `contextualResources.files`, and the [`copilotContextualResources` schema](https://learn.microsoft.com/en-us/microsoft-365/copilot/extensibility/work-iq/rest/resources/copilotcontextualresources) confirms it has exactly two properties: `files` (a collection of specific OneDrive/SharePoint **file** URIs) and `webContext` (a web-search toggle). There's no site- or folder-level scoping parameter anywhere in the schema. Since the actual requirement is scoping to a whole SharePoint **site** (given only a site URL, not a specific file), `contextualResources.files` doesn't apply here — the site URL is instead folded into the chat message text, relying on Work IQ's own permission-trimmed enterprise search grounding to find relevant content under that site. This is phrasing-based, not a hard API-level filter, but it's the only mechanism available for site-level (rather than file-level) scoping.
- **Endpoint versioning confirmed correct.** `/rest/conversations` (no `/beta`) is the production, supported endpoint; `/rest/beta/conversations` exists but Microsoft states beta APIs aren't supported in production. `rest-console` already uses the correct GA path.
- **Application-only auth isn't supported** — Work IQ requires delegated (user-context) auth in every flow, which OBO preserves.

## Goal

A minimal .NET Azure Function, structurally similar to `rest-console`, that:

- Accepts an HTTP request carrying a delegated bearer token scoped to the Function's own exposed API (simulating what an SPFx caller would present).
- Performs an on-behalf-of (OBO) token exchange for the WorkIQ `WorkIQAgent.Ask` scope.
- Calls the WorkIQ REST API to create a conversation and ask a question scoped to a caller-supplied SharePoint **site** URL, by folding the site URL into the chat message text (enterprise search grounding, not a file-level API parameter).
- Returns WorkIQ's raw response.
- Is testable locally via `func start` + Postman (using Postman's OAuth 2.0 helper to simulate the SPFx sign-in).

## Non-goals

- No real SPFx project. Postman's OAuth 2.0 (Authorization Code + PKCE) helper simulates the SPFx caller acquiring a token for the Function's exposed API scope.
- No separate SPFx-client vs Function-API app registrations. One Entra app registration plays both roles for sample simplicity (exposes the API the caller gets a token for, and holds the client secret used to perform OBO). Splitting this into two registrations later is a documented follow-up that doesn't require Function code changes.
- No production deployment concerns (secrets management via Key Vault, scaling, auth level hardening) — this is a local test harness.
- No `contextualResources.files`-based grounding — that parameter only accepts specific file URIs, not a site, so it doesn't fit "query a specific project site." Site scoping here is phrasing-based (site URL folded into the message text), not a hard API-level filter.
- No Microsoft Graph search/pre-resolution step to find specific files under the site — that would give more precise grounding but needs an additional delegated scope (e.g. `Sites.Read.All`) and a second OBO exchange, which is a bigger step than this "simple query" sample scopes to. Noted as a possible follow-up.
- Azure CLI isn't available in this environment, so the Entra app registration is created manually via the Entra admin center — exact steps go in the implementation plan.

## Architecture

```
Postman (simulating SPFx)
  --POST /api/ask, Authorization: Bearer <token for Function's own API scope>-->
Azure Function (isolated worker, .NET 10)
  -- OBO exchange (MSAL ConfidentialClientApplication.AcquireTokenOnBehalfOf, using client secret) -->
  -- Bearer <WorkIQAgent.Ask-scoped token> -->
WorkIQ REST API (workiq.svc.cloud.microsoft)
  POST /rest/conversations
  POST /rest/conversations/{id}/chat   (message text incorporates the caller-supplied SharePoint site URL)
```

## Entra app registration

One app registration, used for both roles in this sample:

- **Expose an API**: Application ID URI `api://<APP_ID>` (default), scope `access_as_user` (admins and users can consent).
- **Authentication**: public client redirect URIs (`http://localhost`, `https://login.microsoftonline.com/common/oauth2/nativeclient`) with "Allow public client flows" = Yes — lets Postman sign in interactively and acquire a token for `api://<APP_ID>/access_as_user`, standing in for what an SPFx app registration would do.
- **Certificates & secrets**: one client secret, used by the Function (as a confidential client) to perform the OBO exchange. A production deployment would use a certificate instead.
- **API permissions**: delegated `WorkIQAgent.Ask` against the Work IQ Gateway service principal (`fdcc1f02-fc51-4226-8753-f668596af7f7`), admin consent granted.

## Project structure

New sibling folder to `rest-console`, following the same naming convention:

```
samples/
  rest-function/
    WorkIQ.Rest.FunctionSample.csproj
    WorkIQ.Rest.FunctionSample.slnx
    Program.cs                 # isolated worker host builder (ConfigureFunctionsWebApplication)
    AskSharePointFunction.cs   # the HTTP trigger + OBO + WorkIQ call logic
    host.json
    local.settings.json        # gitignored — ClientId, TenantId, ClientSecret, WorkIQ scope/base URL
```

- Target framework: `net10.0`, isolated worker model (`Microsoft.Azure.Functions.Worker`, `Microsoft.Azure.Functions.Worker.Sdk`, `Microsoft.Azure.Functions.Worker.Extensions.Http.AspNetCore`), matching the console sample's TFM. Azure Functions 4.x supports .NET 10 for the isolated worker model.
- Depends on `Microsoft.Identity.Client` (for `ConfidentialClientApplication` + OBO), same package family as the console sample.

## The function

- **Route:** `POST /api/ask`
- **Auth level:** `Anonymous` (local test harness; the real gate is "you must present a valid token for the Function's exposed scope" — Entra/OBO enforce that, not the Function's own auth level).
- **Request:**
  - Header: `Authorization: Bearer <token>` — required, audience must be the Function's own API (`api://<APP_ID>`). Missing/malformed → `401`, no downstream calls made.
  - Body (JSON): `{ "siteUrl": "https://contoso.sharepoint.com/sites/ProjectX", "question": "optional override text" }`. `siteUrl` required → `400` if missing/empty. `question` optional, defaults to a generic placeholder like `"What are the recent updates on this site?"`.
- **Logic:**
  1. Extract the bearer token from the `Authorization` header.
  2. Build a `ConfidentialClientApplication` (ClientId/TenantId/ClientSecret from configuration) and call `AcquireTokenOnBehalfOf(["api://workiq.svc.cloud.microsoft/WorkIQAgent.Ask"], new UserAssertion(inboundToken))`.
     - Failure (e.g. `MsalUiRequiredException`, consent/AADSTS errors) → relay a `401`/`403` with the MSAL error code and message, logged via the Functions logger.
  3. `HttpClient` with `BaseAddress = https://workiq.svc.cloud.microsoft`, bearer = the OBO-acquired WorkIQ token.
  4. `POST /rest/conversations` with `{}` → parse `id`.
     - Non-success → relay WorkIQ's status code and body as-is, stop.
  5. `POST /rest/conversations/{id}/chat` with the site URL folded into the message text, e.g.:
     ```json
     {
       "message": { "text": "Using the SharePoint site <siteUrl> as the source, <question>" },
       "locationHint": { "timeZone": "<IANA tz, same helper as rest-console>" }
     }
     ```
     - Non-success → relay WorkIQ's status code and body as-is.
  6. On success, return WorkIQ's raw chat response JSON with `200 OK` — no reshaping, matching the console sample's "print the raw response" approach.

## Error handling

- Missing/malformed `Authorization` header → `401`, no outbound calls.
- Missing/empty `siteUrl` → `400`.
- OBO exchange failure → relay the MSAL error code/message with an appropriate status (`401` for consent/auth errors), logged.
- Any non-success HTTP response from WorkIQ (either call) → relayed to the caller with WorkIQ's original status code and body. No retries.
- Network-level exceptions (WorkIQ unreachable, DNS, etc.) → `502` with the exception message, logged.

## Testing via Postman

1. Create the Entra app registration per the steps above (portal, since Azure CLI isn't available here).
2. `cd samples/rest-function && func start`.
3. In Postman, configure the request's **Authorization** tab as OAuth 2.0:
   - Grant type: Authorization Code (with PKCE)
   - Auth URL: `https://login.microsoftonline.com/<TENANT_ID>/oauth2/v2.0/authorize`
   - Access Token URL: `https://login.microsoftonline.com/<TENANT_ID>/oauth2/v2.0/token`
   - Client ID: `<APP_ID>`
   - Scope: `api://<APP_ID>/access_as_user offline_access openid profile`
   - Callback URL: `http://localhost`
   - "Get New Access Token" → sign in interactively → Postman holds a token audienced to the Function's own API, simulating the SPFx caller.
4. `POST http://localhost:7071/api/ask` with that token and body:
   ```json
   { "siteUrl": "https://contoso.sharepoint.com/sites/ProjectX", "question": "What are the recent updates on this site?" }
   ```
5. Expect WorkIQ's chat response JSON (200), grounded (best-effort, via enterprise search) on that site, or a relayed WorkIQ/OBO error.

## Follow-up (not built here)

- Splitting the single "does both roles" app registration into a proper SPFx-client app + Function-API app, once an actual SPFx web part exists.
- Production hardening: certificate-based confidential client instead of a secret, Key Vault for secret storage, function-level auth key or Entra-protected route instead of `Anonymous`.
- Precise site-level grounding via a Microsoft Graph search pre-step (needs an additional delegated scope and OBO exchange) that resolves specific file URIs under the site, then passes those into `contextualResources.files` for harder grounding than phrasing alone.
