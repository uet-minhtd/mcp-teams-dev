# OAuth Token Proxy Endpoint (v2)

## Problem

The MCP server's OAuth metadata (`/.well-known/oauth-authorization-server`) points `token_endpoint` directly to `https://login.microsoftonline.com/common/oauth2/v2.0/token`. When the MCP client (Cursor, Claude, etc.) exchanges the authorization code, it posts to Microsoft's token endpoint **without the `scope` parameter**, which Microsoft **requires**.

Error: `AADSTS900144: The request body must contain the following parameter: 'scope'`

## Solution

Add a `POST /token` endpoint on the MCP server that proxies the token exchange to Microsoft, injecting the required `scope` parameter.

## Changes

### 1. `src/middleware/auth.ts` — New token exchange handler

```typescript
export function tokenExchangeHandler(getScopes: () => string[]) {
  return async (req: Request, res: Response) => {
    try {
      const body = new URLSearchParams(req.body);
      // Microsoft requires 'scope' in token request
      if (!body.has("scope")) {
        body.set("scope", getScopes().join(" "));
      }
      const response = await fetch(MS_TOKEN_ENDPOINT, {
        method: "POST",
        headers: { "Content-Type": "application/x-www-form-urlencoded" },
        body,
      });
      const data = await response.json();
      res.status(response.status).json(data);
    } catch (error) {
      res.status(500).json({ error: "token_exchange_failed", error_description: "Internal server error" });
    }
  };
}
```

### 2. `src/middleware/auth.ts` — Update metadata

Change `token_endpoint` from Microsoft URL to the server's local endpoint:

```typescript
token_endpoint: `${baseUrl}/token`,
```

### 3. `src/middleware/auth.ts` — Export scopes for dynamic injection

Export the DCR scopes array so the token handler can build the correct scope string.

### 4. `src/index.ts` — Register `/token` route

```typescript
app.post("/token", tokenExchangeHandler(() => graphService.scopes));
```

## Scope Handling

The `scope` parameter is built from the same scopes used by the GraphService based on `--read-only` mode:
- **Read-only:** `User.Read User.ReadBasic.All Team.ReadBasic.All ...`
- **Full access:** Above + `ChannelMessage.Send Chat.ReadWrite Files.ReadWrite.All ...`

## Data Flow

```
MCP Client                     MCP Server                    Microsoft
    |                              |                             |
    |-- GET /.well-known/oauth-----|                             |
    |   authorization-server       |                             |
    |<---- token_endpoint: --------|                             |
    |     "http://localhost:3000/  |                             |
    |      token"                  |                             |
    |                              |                             |
    |-- POST /register ----------->|                             |
    |<---- client_id --------------|                             |
    |                              |                             |
    |-- REDIRECT to Microsoft      |                             |
    |   /authorize ----------------+---------------------------->|
    |   (user authenticates)       |                             |
    |<-- REDIRECT to client --------|----------------------------|
    |   (?code=...)                |                             |
    |                              |                             |
    |-- POST /token --------------->|                             |
    |   (code + verifier)         |                             |
    |                              |-- POST /token ------------->|
    |                              |   (code + verifier + scope)|
    |                              |<---- access_token ----------|
    |<---- access_token -----------|                             |
    |                              |                             |
    |-- POST /mcp ----------------->|                             |
    |   (Bearer access_token)     |-- Graph API calls ---------->|
    |                              |                             |
```

## Error Handling

- **Microsoft returns error:** Proxy it as-is (status + body) to the MCP client
- **Network failure:** Return 500 with descriptive error
- **Body parsing:** Forward all form-encoded params unchanged, only add `scope` if missing

## Tests

- Unit test for `tokenExchangeHandler` with mock fetch
- Verify scope is added when missing
- Verify scope is NOT added when already present
- Verify Microsoft error responses are proxied correctly
