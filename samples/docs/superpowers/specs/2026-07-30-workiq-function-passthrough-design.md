# WorkIQ Azure Function Sample (Token Pass-Through) — Design

## Context

`samples/rest-console` (`WorkIQ.Rest.ConsoleSample`) is a working console sample that:

1. Signs the user in interactively via MSAL (`Microsoft.Identity.Client`) as a **public client**, acquiring a delegated token for scope `api://workiq.svc.cloud.microsoft/WorkIQAgent.Ask`.
2. Calls the WorkIQ REST (Copilot Chat) API: `POST /rest/conversations` to create a conversation, then `POST /rest/conversations/{id}/chat` to send a message, printing the raw JSON response.

The end goal is a flow where an SPFx web part (running with the signed-in user's context) calls a backend Azure Function, which in turn calls the WorkIQ API on behalf of that user. That end-to-end flow needs an on-behalf-of (OBO) token exchange, which is **not** a documented or verified pattern in Microsoft's own [work-iq-samples](https://github.com/microsoft/work-iq-samples) repo — that repo explicitly scopes its samples to interactive public-client delegated auth, and separately notes that unattended/service-to-service scenarios need a different (app-permission) pattern. OBO sits in between and is unproven for this API.

Rather than build the full OBO flow speculatively, this spec covers **step 1 only**: an Azure Function that proves out the Function → WorkIQ REST API call, using a token supplied directly by the caller (Postman) rather than one obtained via OBO. Step 2 (real OBO, simulating the SPFx caller) is a separate, later spec.

## Goal

A minimal .NET Azure Function, structurally similar to `rest-console`, that:

- Accepts an HTTP request carrying a delegated WorkIQ bearer token (`Authorization: Bearer <token>`), already scoped to `WorkIQAgent.Ask`.
- Forwards that token to the WorkIQ REST API to create a conversation and ask a simple question about a SharePoint Online site.
- Returns WorkIQ's raw response back to the caller.
- Is testable locally via `func start` + Postman.

This validates the Function ↔ WorkIQ plumbing (request/response shapes, error passthrough, timezone handling) independently of how the caller's token was obtained, so step 2 can swap in OBO token acquisition without touching the WorkIQ-calling code.

## Non-goals

- No on-behalf-of (OBO) token exchange. No new Entra app registration. No SPFx project.
- No production deployment concerns (auth level, secrets management, scaling) — this is a local test harness.
- No support for scoping the WorkIQ query to a specific site via an API parameter — none exists (confirmed against the public WorkIQ REST docs); scoping is done purely through the phrasing of the chat message.

## Architecture

```
Postman  --POST /api/ask, Authorization: Bearer <workiq-token>-->  Azure Function (isolated worker, .NET 10)
                                                                          |
                                                                          |  forwards same bearer token
                                                                          v
                                                        WorkIQ REST API (workiq.svc.cloud.microsoft)
                                                          POST /rest/conversations
                                                          POST /rest/conversations/{id}/chat
```

The function performs no token acquisition or validation of its own beyond checking the header is present. WorkIQ itself is the authority that accepts or rejects the token.

## Project structure

New sibling folder to `rest-console`, following the same naming convention:

```
samples/
  rest-function/
    WorkIQ.Rest.FunctionSample.csproj
    WorkIQ.Rest.FunctionSample.slnx
    Program.cs                 # isolated worker host builder (ConfigureFunctionsWebApplication)
    AskSharePointFunction.cs   # the HTTP trigger + WorkIQ call logic
    host.json
    local.settings.json        # gitignored
```

- Target framework: `net10.0`, isolated worker model (`Microsoft.Azure.Functions.Worker`, `Microsoft.Azure.Functions.Worker.Sdk`, `Microsoft.Azure.Functions.Worker.Extensions.Http.AspNetCore`), matching the console sample's TFM. Azure Functions 4.x supports .NET 10 for the isolated worker model.
- No dependency on `Microsoft.Identity.Client` in this project — no token acquisition happens here in step 1.

## The function

- **Route:** `POST /api/ask`
- **Auth level:** `Anonymous` (this is a local test harness; the real gate is "you must supply a valid WorkIQ token" — WorkIQ enforces that, not the Function).
- **Request:**
  - Header: `Authorization: Bearer <workiq-token>` — required. Missing/malformed → `401` with a short error body, no call to WorkIQ made.
  - Body (optional JSON): `{ "question": "..." }` — overrides the default question text. Missing/empty body → use the default.
- **Default question:** a generic, easily-edited placeholder constant, e.g.:
  `"What are the recent files on the [SiteName] SharePoint site?"`
- **Logic** (mirrors `rest-console/Program.cs`):
  1. Extract bearer token from the `Authorization` header.
  2. `HttpClient` with `BaseAddress = https://workiq.svc.cloud.microsoft` and that bearer token attached.
  3. `POST /rest/conversations` with `{}` body → parse `id` from response.
     - Non-success response → relay WorkIQ's status code and body back to the caller as-is, stop.
  4. `POST /rest/conversations/{id}/chat` with the same `BuildChatBody` shape as the console sample (`message.text` + `locationHint.timeZone` using the IANA-converted local timezone, falling back to `"UTC"`).
     - Non-success response → relay WorkIQ's status code and body back to the caller as-is.
  5. On success, return WorkIQ's raw chat response JSON with `200 OK`.
- **Response shape:** pass-through of whatever WorkIQ returned — no reshaping/wrapping, matching the console sample's "print the raw response so we can see the real shape" approach.

## Error handling

Minimal, matching the console sample's style:

- Missing/malformed `Authorization` header → `401`, function-generated short message, no outbound call.
- Any non-success HTTP response from WorkIQ (either call) → relayed to the caller with WorkIQ's original status code and body. No retries, no interpretation of WorkIQ error payloads.
- Network-level exceptions (WorkIQ unreachable, DNS, etc.) → `502` with the exception message, logged via the Functions logger.

## Testing via Postman

1. `cd samples/rest-function && func start`
2. Obtain a WorkIQ-scoped access token by running `rest-console` once (temporarily printing `auth.AccessToken`, or capturing it another way) — token acquisition is intentionally out of scope for this function.
3. In Postman:
   - `POST http://localhost:7071/api/ask`
   - Header: `Authorization: Bearer <token>`
   - Body (optional): `{ "question": "What are the recent files on the Contoso HR SharePoint site?" }`
4. Expect either WorkIQ's chat response JSON (200) or a relayed WorkIQ error.

## Follow-up (separate spec, not built here)

Step 2: a confidential-client Entra app registration exposing its own API scope, an Azure Function that accepts a token for that scope (simulating what SPFx would acquire) and performs an OBO exchange for the `WorkIQAgent.Ask` token before calling WorkIQ — replacing the pass-through auth in this step with a real delegated middle-tier flow.
