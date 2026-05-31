# OAuth Token Proxy Endpoint Implementation Plan

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:subagent-driven-development (recommended) or superpowers:executing-plans to implement this plan task-by-task. Steps use checkbox (`- [ ]`) syntax for tracking.

**Goal:** Add a `/token` endpoint that proxies OAuth token exchange to Microsoft, injecting the required `scope` parameter to fix AADSTS900144 error.

**Architecture:** New `tokenExchangeHandler` in middleware/auth.ts proxies form-encoded token requests to Microsoft's `/token` endpoint, adding `scope` if missing. The metadata endpoint is updated to point `token_endpoint` to the local server. Routes registered in index.ts.

**Tech Stack:** TypeScript, Express, Microsoft Graph OAuth, MSAL

---

### Task 1: Add tokenExchangeHandler to middleware/auth.ts

**Files:**
- Modify: `src/middleware/auth.ts`

- [ ] **Step 1: Add scopes array for DCR / token exchange**

After the imports and constants, add the scopes array:

```typescript
const DCR_SCOPES = [
  "openid",
  "profile",
  "offline_access",
  "https://graph.microsoft.com/User.Read",
  "https://graph.microsoft.com/User.ReadBasic.All",
  "https://graph.microsoft.com/Team.ReadBasic.All",
  "https://graph.microsoft.com/Channel.ReadBasic.All",
  "https://graph.microsoft.com/ChannelMessage.Read.All",
  "https://graph.microsoft.com/TeamMember.Read.All",
  "https://graph.microsoft.com/Chat.Read",
];

const DCR_SCOPES_FULL = [
  ...DCR_SCOPES,
  "https://graph.microsoft.com/ChannelMessage.Send",
  "https://graph.microsoft.com/ChannelMessage.ReadWrite",
  "https://graph.microsoft.com/Chat.ReadWrite",
  "https://graph.microsoft.com/Files.ReadWrite.All",
];
```

- [ ] **Step 2: Add tokenExchangeHandler function**

After the `dcrRegisterHandler`, add:

```typescript
export function tokenExchangeHandler(getScopes: () => string[]) {
  return async (req: Request, res: Response) => {
    try {
      const body = new URLSearchParams();
      for (const [key, value] of Object.entries(req.body)) {
        if (typeof value === "string") {
          body.set(key, value);
        }
      }
      // Microsoft requires 'scope' in token request
      if (!body.has("scope")) {
        body.set("scope", getScopes().join(" "));
      }
      const response = await fetch(MS_TOKEN_ENDPOINT, {
        method: "POST",
        headers: { "Content-Type": "application/x-www-form-urlencoded" },
        body,
      });
      const data: Record<string, unknown> = await response.json();
      res.status(response.status).json(data);
    } catch (error) {
      console.error("Token exchange failed:", error);
      res.status(500).json({
        error: "token_exchange_failed",
        error_description: "Failed to exchange authorization code",
      });
    }
  };
}
```

- [ ] **Step 3: DCR handler uses the scopes array**

Update `dcrRegisterHandler` to use the `DCR_SCOPES` constant:

Old:
```typescript
      scope: "openid profile offline_access https://graph.microsoft.com/User.Read https://graph.microsoft.com/User.ReadBasic.All https://graph.microsoft.com/Team.ReadBasic.All https://graph.microsoft.com/Channel.ReadBasic.All https://graph.microsoft.com/ChannelMessage.Read.All https://graph.microsoft.com/TeamMember.Read.All https://graph.microsoft.com/Chat.Read",
```

New:
```typescript
      scope: DCR_SCOPES.join(" "),
```

- [ ] **Step 4: Update oauthAuthorizationServerHandler to point token_endpoint to local server**

Change the `token_endpoint` from `MS_TOKEN_ENDPOINT` to `${baseUrl}/token`:

```typescript
export function oauthAuthorizationServerHandler() {
  return (req: Request, res: Response) => {
    const host = req.get("host") || "localhost";
    const proto = req.protocol;
    const baseUrl = `${proto}://${host}`;
    res.json({
      issuer: baseUrl,
      authorization_endpoint: MS_AUTH_ENDPOINT,
      token_endpoint: `${baseUrl}/token`,
      registration_endpoint: `${baseUrl}/register`,
      response_types_supported: ["code"],
      code_challenge_methods_supported: ["S256"],
      response_modes_supported: ["query"],
      scopes_supported: [...DCR_SCOPES],
      grant_types_supported: ["authorization_code", "refresh_token"],
      token_endpoint_auth_methods_supported: ["none", "client_secret_post"],
      jwks_uri: `${MICROSOFT_AUTHORITY}/discovery/v2.0/keys`,
    });
  };
}
```

- [ ] **Step 5: Commit**

```bash
git add src/middleware/auth.ts
git commit -m "feat: add tokenExchangeHandler and update OAuth metadata to proxy token endpoint"
```

---

### Task 2: Register /token route in index.ts

**Files:**
- Modify: `src/index.ts`

- [ ] **Step 1: Import tokenExchangeHandler**

Add to the existing import from `./middleware/auth.js`:

```typescript
import {
  dcrRegisterHandler,
  oauthAuthorizationServerHandler,
  oauthProtectedResourceHandler,
  requireBearerAuth,
  tokenExchangeHandler,
} from "./middleware/auth.js";
```

- [ ] **Step 2: Register POST /token route**

Inside `startHttpServer`, before the `/mcp` routes, add:

```typescript
  app.post("/token", tokenExchangeHandler(() => graphService.scopes));
```

Place it right after the OAuth metadata routes and before the `/mcp` routes:

```typescript
  if (oauth && bearerAuth) {
    app.get("/.well-known/oauth-protected-resource", oauthProtectedResourceHandler());
    app.get("/.well-known/oauth-authorization-server", oauthAuthorizationServerHandler());
    app.post("/register", dcrRegisterHandler());
    app.post("/token", tokenExchangeHandler(() => graphService.scopes));

    app.post("/mcp", bearerAuth, mcpPostHandler);
    app.get("/mcp", bearerAuth, mcpGetHandler);
    app.delete("/mcp", bearerAuth, mcpDeleteHandler);
  }
```

- [ ] **Step 3: Commit**

```bash
git add src/index.ts
git commit -m "feat: register POST /token OAuth token proxy endpoint"
```

---

### Task 3: Verify the fix

**Files:**
- Test: `src/middleware/__tests__/auth.test.ts` (create if not exists)

- [ ] **Step 1: Write token exchange handler tests**

Create `src/middleware/__tests__/auth.test.ts`:

```typescript
import { describe, it, expect, vi, beforeEach, afterEach } from "vitest";
import type { Request, Response } from "express";
import { tokenExchangeHandler } from "../auth.js";

describe("tokenExchangeHandler", () => {
  const originalFetch = globalThis.fetch;
  const mockScopes = ["scope1", "scope2"];

  beforeEach(() => {
    globalThis.fetch = vi.fn();
  });

  afterEach(() => {
    globalThis.fetch = originalFetch;
  });

  it("should add scope parameter when missing from request", async () => {
    const mockJson = vi.fn().mockResolvedValue({ access_token: "abc" });
    (globalThis.fetch as any).mockResolvedValue({
      ok: true,
      status: 200,
      json: mockJson,
    });

    const handler = tokenExchangeHandler(() => mockScopes);
    const req = {
      body: {
        grant_type: "authorization_code",
        code: "authcode123",
        redirect_uri: "http://localhost",
        client_id: "test-client",
        code_verifier: "verifier123",
      },
    } as unknown as Request;
    const res = {
      status: vi.fn().mockReturnThis(),
      json: vi.fn(),
    } as unknown as Response;

    await handler(req, res);

    expect(globalThis.fetch).toHaveBeenCalledTimes(1);
    const fetchCall = (globalThis.fetch as any).mock.calls[0];
    expect(fetchCall[0]).toBe("https://login.microsoftonline.com/common/oauth2/v2.0/token");
    const body = fetchCall[1].body.toString();
    expect(body).toContain("scope=scope1%20scope2");
    expect(res.status).toHaveBeenCalledWith(200);
    expect(res.json).toHaveBeenCalledWith({ access_token: "abc" });
  });

  it("should NOT override scope when already present", async () => {
    const mockJson = vi.fn().mockResolvedValue({ access_token: "abc" });
    (globalThis.fetch as any).mockResolvedValue({
      ok: true,
      status: 200,
      json: mockJson,
    });

    const handler = tokenExchangeHandler(() => mockScopes);
    const req = {
      body: {
        grant_type: "authorization_code",
        code: "authcode123",
        redirect_uri: "http://localhost",
        client_id: "test-client",
        code_verifier: "verifier123",
        scope: "custom.scope",
      },
    } as unknown as Request;
    const res = {
      status: vi.fn().mockReturnThis(),
      json: vi.fn(),
    } as unknown as Response;

    await handler(req, res);

    const fetchCall = (globalThis.fetch as any).mock.calls[0];
    const body = fetchCall[1].body.toString();
    expect(body).toContain("scope=custom.scope");
    expect(body).not.toContain("scope1");
  });

  it("should proxy Microsoft error responses", async () => {
    const mockJson = vi.fn().mockResolvedValue({
      error: "invalid_grant",
      error_description: "Authorization code expired",
    });
    (globalThis.fetch as any).mockResolvedValue({
      ok: false,
      status: 400,
      json: mockJson,
    });

    const handler = tokenExchangeHandler(() => mockScopes);
    const req = {
      body: { grant_type: "authorization_code", code: "bad" },
    } as unknown as Request;
    const res = {
      status: vi.fn().mockReturnThis(),
      json: vi.fn(),
    } as unknown as Response;

    await handler(req, res);

    expect(res.status).toHaveBeenCalledWith(400);
    expect(res.json).toHaveBeenCalledWith({
      error: "invalid_grant",
      error_description: "Authorization code expired",
    });
  });

  it("should return 500 on network failure", async () => {
    (globalThis.fetch as any).mockRejectedValue(new Error("Network error"));

    const handler = tokenExchangeHandler(() => mockScopes);
    const req = {
      body: { grant_type: "authorization_code", code: "bad" },
    } as unknown as Request;
    const res = {
      status: vi.fn().mockReturnThis(),
      json: vi.fn(),
    } as unknown as Response;

    await handler(req, res);

    expect(res.status).toHaveBeenCalledWith(500);
    expect(res.json).toHaveBeenCalledWith({
      error: "token_exchange_failed",
      error_description: "Failed to exchange authorization code",
    });
  });
});
```

- [ ] **Step 2: Run tests**

```bash
npx vitest run src/middleware/__tests__/auth.test.ts
```

Expected: All 4 tests pass.

- [ ] **Step 3: Run existing test suite to verify no regressions**

```bash
npx vitest run
```

Expected: All tests pass.

- [ ] **Step 4: Commit**

```bash
git add src/middleware/__tests__/auth.test.ts
git commit -m "test: add token exchange handler unit tests"
```
