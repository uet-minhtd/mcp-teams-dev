import type { NextFunction, Request, Response } from "express";
import { runWithBearerToken } from "../services/bearer-token.js";

const MICROSOFT_AUTHORITY = "https://login.microsoftonline.com/common";
const MS_AUTH_ENDPOINT = `${MICROSOFT_AUTHORITY}/oauth2/v2.0/authorize`;
const MS_TOKEN_ENDPOINT = `${MICROSOFT_AUTHORITY}/oauth2/v2.0/token`;
const GRAPH_ME_URL = "https://graph.microsoft.com/v1.0/me";
const CLIENT_ID = "14d82eec-204b-4c2f-b7e8-296a70dab67e";

const OIDC_SCOPES = ["openid", "profile", "offline_access"];

const DCR_SCOPES = [
  ...OIDC_SCOPES,
  "User.Read",
  "User.ReadBasic.All",
  "Team.ReadBasic.All",
  "Channel.ReadBasic.All",
  "ChannelMessage.Read.All",
  "TeamMember.Read.All",
  "Chat.Read",
];

const TOKEN_EXCHANGE_TIMEOUT_MS = 15_000;
const CALLBACK_PROXY_TIMEOUT_MS = 5 * 60 * 1000;

const pendingCallbacks = new Map<string, { redirectUri: string; timestamp: number }>();

setInterval(() => {
  const now = Date.now();
  for (const [key, value] of pendingCallbacks) {
    if (now - value.timestamp > CALLBACK_PROXY_TIMEOUT_MS) {
      pendingCallbacks.delete(key);
    }
  }
}, 60_000);

function buildAuthHeader(req: Request): string {
  const host = req.get("host") || "localhost";
  const proto = req.protocol;
  const baseUrl = `${proto}://${host}`;
  return `Bearer resource_metadata="${baseUrl}/.well-known/oauth-protected-resource",authorization_servers="${baseUrl}"`;
}

export function oauthProtectedResourceHandler() {
  return (_req: Request, res: Response) => {
    const host = _req.get("host") || "localhost";
    const proto = _req.protocol;
    const baseUrl = `${proto}://${host}`;
    res.json({
      authorization_servers: [baseUrl],
    });
  };
}

export function oauthAuthorizationServerHandler() {
  return (req: Request, res: Response) => {
    const host = req.get("host") || "localhost";
    const proto = req.protocol;
    const baseUrl = `${proto}://${host}`;
    res.json({
      issuer: baseUrl,
      authorization_endpoint: `${baseUrl}/authorize`,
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

export function authorizeHandler(getScopes: () => string[], port: number) {
  return (req: Request, res: Response) => {
    const redirectUrl = new URL(MS_AUTH_ENDPOINT);
    for (const [key, value] of Object.entries(req.query)) {
      if (typeof value === "string") {
        redirectUrl.searchParams.set(key, value);
      }
    }
    if (!redirectUrl.searchParams.has("scope")) {
      redirectUrl.searchParams.set("scope", [...OIDC_SCOPES, ...getScopes()].join(" "));
    }
    const ru = redirectUrl.searchParams.get("redirect_uri");
    const state = redirectUrl.searchParams.get("state");
    if (ru && state) {
      pendingCallbacks.set(state, { redirectUri: ru, timestamp: Date.now() });
      const proxyRu = `http://localhost:${port}`;
      console.error(`[OAuth] authorize: proxy redirect_uri ${ru} -> ${proxyRu}`);
      redirectUrl.searchParams.set("redirect_uri", proxyRu);
    }
    console.error(`[OAuth] authorize: redirecting to ${redirectUrl.toString()}`);
    res.redirect(302, redirectUrl.toString());
  };
}

export function oauthCallbackHandler() {
  return (req: Request, res: Response) => {
    const state = req.query.state as string | undefined;
    const code = req.query.code as string | undefined;
    if (!state || !code) {
      res.status(400).send("Missing state or code parameter");
      return;
    }
    const pending = pendingCallbacks.get(state);
    if (!pending) {
      console.error(`[OAuth] callback: state ${state} not found in pendingCallbacks (${pendingCallbacks.size} entries)`);
      res.status(400).send("Invalid or expired state");
      return;
    }
    pendingCallbacks.delete(state);
    const redirectTo = new URL(pending.redirectUri);
    redirectTo.searchParams.set("code", code);
    redirectTo.searchParams.set("state", state);
    console.error(`[OAuth] callback: redirecting to ${redirectTo.toString()}`);
    res.redirect(302, redirectTo.toString());
  };
}

export function dcrRegisterHandler() {
  return (_req: Request, res: Response) => {
    res.json({
      client_id: CLIENT_ID,
      client_id_issued_at: Math.floor(Date.now() / 1000),
      client_secret_expires_at: 0,
      grant_types: ["authorization_code", "refresh_token"],
      response_types: ["code"],
      redirect_uris: ["http://localhost", "http://127.0.0.1"],
      scope: DCR_SCOPES.join(" "),
    });
  };
}

export function tokenExchangeHandler(getScopes: () => string[], port: number) {
  return async (req: Request, res: Response) => {
    try {
      const body = new URLSearchParams();
      for (const [key, value] of Object.entries(req.body)) {
        if (typeof value === "string") {
          body.set(key, value);
        }
      }
      body.set("redirect_uri", `http://localhost:${port}`);
      console.error(`[OAuth] token: using proxy redirect_uri http://localhost:${port}`);
      if (!body.has("scope")) {
        body.set("scope", [...OIDC_SCOPES, ...getScopes()].join(" "));
      }
      const controller = new AbortController();
      const timeout = setTimeout(() => controller.abort(), TOKEN_EXCHANGE_TIMEOUT_MS);
      const response = await fetch(MS_TOKEN_ENDPOINT, {
        method: "POST",
        headers: { "Content-Type": "application/x-www-form-urlencoded" },
        body,
        signal: controller.signal,
      });
      clearTimeout(timeout);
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

export function requireBearerAuth() {
  return async (req: Request, res: Response, next: NextFunction): Promise<void> => {
    const authHeader = req.headers.authorization;
    if (!authHeader?.startsWith("Bearer ")) {
      res.setHeader("WWW-Authenticate", buildAuthHeader(req));
      res.status(401).json({
        jsonrpc: "2.0",
        error: {
          code: -32001,
          message: "Unauthorized: Bearer token required",
        },
        id: null,
      });
      return;
    }

    const token = authHeader.slice(7);

    try {
      const response = await fetch(GRAPH_ME_URL, {
        headers: { Authorization: `Bearer ${token}` },
      });

      if (!response.ok) {
        throw new Error(`Token validation failed: ${response.status}`);
      }

      const user = (await response.json()) as Record<string, unknown>;
      (req as unknown as Record<string, unknown>).auth = {
        token,
        userId: user.id,
        displayName: user.displayName,
        userPrincipalName: user.userPrincipalName,
      };

      runWithBearerToken(token, () => next());
    } catch {
      res.setHeader("WWW-Authenticate", buildAuthHeader(req));
      res.status(401).json({
        jsonrpc: "2.0",
        error: {
          code: -32001,
          message: "Unauthorized: Invalid or expired token",
        },
        id: null,
      });
    }
  };
}
