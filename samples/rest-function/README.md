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

### 2. Enable Work IQ for your tenant

**Tenant-level, one-time, ~5 minutes.** This is separate from (and must
happen before) the app registration in step 3 — it creates the Work IQ
Gateway's own service principal in your tenant. Until this exists, "Work IQ"
won't show up when searching for it under **API permissions** → **APIs my
organization uses** (you'll instead see unrelated Work IQ-adjacent entries
like "Work IQ Calendar MCP Connector" or "Workplace Analytics", but not
plain "Work IQ").

**Prerequisites:**
- A usage-based billing plan set up in Copilot Studio, with an Azure
  subscription and resource group assigned (see [usage-based billing for
  Copilot Credits](https://learn.microsoft.com/en-us/microsoft-365/copilot/usage-based-billing-overview-copilot-credits)).
- Access to a **Global Administrator** account for this one tenant-wide
  action (it doesn't need to be the same account used for the rest of this
  setup).

**Steps** (via [Graph Explorer](https://developer.microsoft.com/graph/graph-explorer) — no local tooling needed):

1. Open Graph Explorer and sign in with the Global Administrator account.
2. Set the method dropdown to **POST** and the URL to:
   ```
   https://graph.microsoft.com/v1.0/servicePrincipals
   ```
3. Select **Modify permissions** (Graph Explorer surfaces the relevant scope
   once the URL/method are set) and consent to `Application.ReadWrite.All`.
   This is a one-time consent scoped to your own Graph Explorer session —
   it does not change organization-wide permissions.
4. In the **Request body** tab, enter:
   ```json
   {
     "appId": "fdcc1f02-fc51-4226-8753-f668596af7f7"
   }
   ```
5. Select **Run query**. A `201 Created` response confirms the Work IQ
   Gateway service principal now exists in your tenant. A conflict error
   here means it already existed — that's fine, proceed to step 3.

If you have the Azure CLI available (this repo's dev environment didn't),
the equivalent one-liner is:

```bash
az ad sp create --id fdcc1f02-fc51-4226-8753-f668596af7f7
```

Once this completes, "Work IQ" (service principal `fdcc1f02-fc51-4226-8753-f668596af7f7`)
becomes searchable under **API permissions** → **APIs my organization
uses** for any app registration in your tenant, including the one you
create in step 3 below.

### 3. Register the Entra app

This one app registration plays two roles for this sample: it's both "the API
a caller gets a token for" (simulating what an SPFx app registration would
expose) and "the confidential client doing the OBO exchange." A production
setup would typically split these into two registrations once a real SPFx
web part exists — see the design spec's Follow-up section.

**Suggested name:** `am-workiq-restapi-dev` — ties it to this specific
REST/Function integration (useful once other Work IQ app registrations
exist, e.g. for `rest-console` or a future SPFx one) and flags it as
non-production. `am-workiq-function-dev` is a fine alternative if you'd
rather name it after the Azure resource than the protocol. It's just a
display name in Entra — renaming it later doesn't break anything.

By the end of this section you'll have three values to carry into step 4:
`APP_ID`, `TENANT_ID`, `CLIENT_SECRET`.

Go to the [Microsoft Entra admin center](https://entra.microsoft.com) and
sign in with an account that can create app registrations and grant admin
consent in your tenant (you'll need admin rights for step 3.4).

#### 3.1 Create the registration

1. In the left-hand navigation, go to **Identity** → **Applications** →
   **App registrations** (or use the top search bar and type "App
   registrations").
2. Select **+ New registration**.
3. **Name:** `am-workiq-restapi-dev` (or your chosen name).
4. **Supported account types:** select **Accounts in this organizational
   directory only (Single tenant)**.
5. **Redirect URI:** leave blank — it's configured in step 3.3
   (Authentication) instead.
6. Select **Register**.
7. You land on the app's **Overview** page. Copy these two values now (you'll
   need them repeatedly later):
   - **Application (client) ID** → this is `APP_ID`.
   - **Directory (tenant) ID** → this is `TENANT_ID`.

#### 3.2 Expose an API

This defines the scope that Postman (standing in for SPFx) will request a
token for.

1. In the left-hand navigation, select **Manage** → **Expose an API**.
2. Next to **Application ID URI**, select **Add**, accept the default
   `api://<APP_ID>`, and select **Save**.
3. Select **+ Add a scope**. Fill in:
   - **Scope name:** `access_as_user`
   - **Who can consent?:** **Admins and users**
   - **Admin consent display name:** `Access am-workiq-restapi-dev as the signed-in user`
   - **Admin consent description:** `Allows the app to call the WorkIQ Function sample on behalf of the signed-in user.`
   - **User consent display name / description:** can match the admin
     consent text above.
   - **State:** **Enabled**
4. Select **Add scope**.

#### 3.3 Authentication (lets Postman sign in interactively)

1. In the left-hand navigation, select **Manage** → **Authentication**.
2. Select **+ Add a platform** → **Mobile and desktop applications**.
3. Check the box for the suggested redirect URI:
   `https://login.microsoftonline.com/common/oauth2/nativeclient`.
4. Under **Custom redirect URIs**, add `http://localhost` on its own row.
5. Select **Configure**.
6. Scroll down to **Advanced settings** and set **Allow public client
   flows** to **Yes**.
7. Select **Save** at the top of the page.

#### 3.4 API permissions (grants access to Work IQ)

1. In the left-hand navigation, select **Manage** → **API permissions**.
2. Select **+ Add a permission** → the **APIs my organization uses** tab.
3. Search for `Work IQ` and select it.
4. Select **Delegated permissions**, check **WorkIQAgent.Ask**, then select
   **Add permissions**.
5. Back on the **API permissions** page, select **Grant admin consent for
   <your tenant name>**, then confirm **Yes** in the dialog.
6. Confirm the **Status** column next to `WorkIQAgent.Ask` shows a green
   checkmark — "Granted for `<tenant>`".

#### 3.5 Certificates & secrets (the confidential client's credential)

1. In the left-hand navigation, select **Manage** → **Certificates &
   secrets** → the **Client secrets** tab.
2. Select **+ New client secret**.
3. **Description:** e.g. `local-dev`.
4. **Expires:** pick whatever your tenant's policy allows (6 months is a
   reasonable default for a dev/test secret).
5. Select **Add**.
6. Immediately copy the value in the **Value** column (not the **Secret
   ID** column) — this is `CLIENT_SECRET`. It's only ever shown once; if you
   navigate away before copying it, you'll need to create a new secret.

### 4. Configure `local.settings.json`

Not committed to git (gitignored). A placeholder version already exists
next to this README — fill in the three `<...>` values from step 3:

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
| Client Secret | *(leave blank)* |
| Scope | `api://<APP_ID>/access_as_user offline_access openid profile` |
| Callback URL | `http://localhost` |
| Client Authentication | **Send client credentials in body** |

> **Client Authentication must be "Send client credentials in body", not
> "Send as Basic Auth header"** (Postman's default). With Basic Auth header,
> Postman moves `client_id` out of the token request body and into an
> `Authorization: Basic ...` header — but Microsoft's `/oauth2/v2.0/token`
> endpoint doesn't support that for this flow and always expects `client_id`
> as a body parameter, regardless. Leaving the default selected fails the
> token exchange with `AADSTS900144: The request body must contain the
> following parameter: 'client_id'`, even though the client ID field is
> filled in correctly. Client Secret is intentionally blank here — this
> request plays the *public client* role (Authorization Code + PKCE); the
> secret in `local.settings.json` is only for the Function's own
> confidential-client OBO exchange, a separate step.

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
| `401` "Failed to obtain a Work IQ access token" with `errorCode: AADSTS65001` | Admin consent for `WorkIQAgent.Ask` wasn't granted — rerun step 3.4 above. |
| "Work IQ" doesn't appear when searching under API permissions → APIs my organization uses | Step 2 (enabling Work IQ for your tenant) hasn't been done yet, or hasn't propagated — rerun it and wait a minute before searching again. |
| `401` with a `claims` value and a `WWW-Authenticate: Bearer error="insufficient_claims"...` header | The downstream call requires a Conditional Access step-up (e.g. MFA). A real SPFx caller would parse the header and re-acquire its token with that claims challenge; for manual testing this usually means the signed-in account needs to complete the required step-up once, interactively. |
| `401` with a different `AADSTS...` code | Check the code against [Entra ID error codes](https://learn.microsoft.com/en-us/entra/identity-platform/reference-error-codes) — often a token audience/tenant mismatch. |
| Relayed `403` from Work IQ | The signed-in user isn't on a usage-based billing plan for Work IQ, or hasn't had their Copilot license propagate yet (15–30 min). |
