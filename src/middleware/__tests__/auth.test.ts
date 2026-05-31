import { afterEach, beforeEach, describe, expect, it, vi } from "vitest";
import { tokenExchangeHandler } from "../auth.js";

const MS_TOKEN_ENDPOINT = "https://login.microsoftonline.com/common/oauth2/v2.0/token";

function createMockReq(body: Record<string, string>) {
  return { body };
}

function createMockRes() {
  const res: any = {};
  res.status = vi.fn().mockReturnValue(res);
  res.json = vi.fn().mockReturnValue(res);
  return res;
}

describe("tokenExchangeHandler", () => {
  beforeEach(() => {
    vi.spyOn(global, "fetch").mockResolvedValue(new Response(null, { status: 200 }));
  });

  afterEach(() => {
    vi.restoreAllMocks();
  });

  it("should add scope parameter (OIDC + graph scopes) when missing from request", async () => {
    const json = vi.fn().mockResolvedValue({ access_token: "mock-token" });
    vi.mocked(global.fetch).mockResolvedValue({ status: 200, json } as Response);

    const handler = tokenExchangeHandler(() => ["scope1", "scope2"]);
    const req = createMockReq({
      grant_type: "authorization_code",
      code: "auth-code",
      redirect_uri: "http://localhost",
      client_id: "test-client",
      code_verifier: "verifier",
    });
    const res = createMockRes();

    await handler(req, res as any, {} as any);

    expect(global.fetch).toHaveBeenCalledTimes(1);
    expect(global.fetch).toHaveBeenCalledWith(
      MS_TOKEN_ENDPOINT,
      expect.objectContaining({
        method: "POST",
        headers: { "Content-Type": "application/x-www-form-urlencoded" },
      })
    );

    const body = vi.mocked(global.fetch).mock.calls[0][1]?.body as URLSearchParams;
    expect(body.get("scope")).toBe("openid profile offline_access scope1 scope2");
  });

  it("should NOT override scope when already present in request", async () => {
    const json = vi.fn().mockResolvedValue({ access_token: "mock-token" });
    vi.mocked(global.fetch).mockResolvedValue({ status: 200, json } as Response);

    const handler = tokenExchangeHandler(() => ["scope1", "scope2"]);
    const req = createMockReq({
      grant_type: "authorization_code",
      code: "auth-code",
      redirect_uri: "http://localhost",
      client_id: "test-client",
      code_verifier: "verifier",
      scope: "custom.scope",
    });
    const res = createMockRes();

    await handler(req, res as any, {} as any);

    const body = vi.mocked(global.fetch).mock.calls[0][1]?.body as URLSearchParams;
    expect(body.get("scope")).toBe("custom.scope");
  });

  it("should proxy Microsoft error responses (status + body)", async () => {
    const json = vi.fn().mockResolvedValue({
      error: "invalid_grant",
      error_description: "The authorization grant is invalid",
    });
    vi.mocked(global.fetch).mockResolvedValue({ status: 400, json } as Response);

    const handler = tokenExchangeHandler(() => []);
    const req = createMockReq({
      grant_type: "authorization_code",
      code: "auth-code",
      redirect_uri: "http://localhost",
      client_id: "test-client",
      code_verifier: "verifier",
    });
    const res = createMockRes();

    await handler(req, res as any, {} as any);

    expect(res.status).toHaveBeenCalledWith(400);
    expect(res.json).toHaveBeenCalledWith({
      error: "invalid_grant",
      error_description: "The authorization grant is invalid",
    });
  });

  it("should return 500 on network failure", async () => {
    vi.spyOn(console, "error").mockImplementation(vi.fn());
    vi.mocked(global.fetch).mockRejectedValue(new Error("Network error"));

    const handler = tokenExchangeHandler(() => []);
    const req = createMockReq({
      grant_type: "authorization_code",
      code: "auth-code",
      redirect_uri: "http://localhost",
      client_id: "test-client",
      code_verifier: "verifier",
    });
    const res = createMockRes();

    await handler(req, res as any, {} as any);

    expect(res.status).toHaveBeenCalledWith(500);
    expect(res.json).toHaveBeenCalledWith({
      error: "token_exchange_failed",
      error_description: "Failed to exchange authorization code",
    });
  });
});
