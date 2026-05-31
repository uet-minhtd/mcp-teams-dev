# Teams-MCP OAuth 2.1 Authentication Flow

## Tổng quan kiến trúc

Teams-MCP hỗ trợ 3 chế độ xác thực, ưu tiên từ cao xuống thấp:

```
1. OAuth 2.1 Bearer Token (HTTP mode, --oauth)
2. AUTH_TOKEN env variable (direct token injection)
3. MSAL Device Code Flow (cached refresh token)
```

Tài liệu này mô tả chế độ **OAuth 2.1** — chế độ bảo mật nhất cho môi trường multi-user.

## Sơ đồ luồng

```
┌──────────┐         ┌──────────────────┐         ┌──────────────┐
│  KIRO    │         │  TEAMS-MCP (:3000)│         │  MICROSOFT   │
│ (Client) │         │  (MCP Server)    │         │  (Azure AD)  │
└────┬─────┘         └───────┬──────────┘         └──────┬───────┘
     │                       │                           │
     │ 1. POST /mcp          │                           │
     │   (no auth)           │                           │
     │──────────────────────>│                           │
     │                       │                           │
     │ 2. 401 + WWW-Auth     │                           │
     │<──────────────────────│                           │
     │                       │                           │
     │ 3. GET /.well-known/  │                           │
     │   oauth-protected-    │                           │
     │   resource            │                           │
     │──────────────────────>│                           │
     │                       │                           │
     │ 4. { authorization_   │                           │
     │     servers: [...] }  │                           │
     │<──────────────────────│                           │
     │                       │                           │
     │ 5. GET /.well-known/  │                           │
     │   oauth-auth-server   │                           │
     │──────────────────────>│                           │
     │                       │                           │
     │ 6. { issuer,          │                           │
     │    auth_endpoint,     │                           │
     │    token_endpoint,    │                           │
     │    register_endpoint } │                           │
     │<──────────────────────│                           │
     │                       │                           │
     │ 7. POST /register     │                           │
     │   (DCR)               │                           │
     │──────────────────────>│                           │
     │                       │                           │
     │ 8. { client_id,       │                           │
     │    redirect_uris }    │                           │
     │<──────────────────────│                           │
     │                       │                           │
     │ 9. Open browser:      │                           │
     │  Kiro redirect_uri:   │                           │
     │  :61618/oauth/callback│                           │
     │───────────────────────│                           │
     │                       │                           │
     │                10. Server proxy:                   │
     │                 Lưu state→KiroRu vào Map          │
     │                 Đổi redirect_uri → :3000          │
     │                       │── 11. 302 redirect ──────>│
     │                       │    redirect_uri=:3000     │
     │                       │    (origin only, no path) │
     │                       │                           │── 12. User
     │                       │                           │   login +
     │                       │                           │   consent
     │                       │                           │
     │                       │<── 13. :3000/?code=XYZ ──│
     │                       │    &state=ABC             │
     │                       │                           │
     │                14. Root middleware catch:         │
     │                 tra Map lấy KiroRu gốc            │
     │                 (pendingCallbacks.get(state))    │
     │                       │                           │
     │<── 15. 302 redirect ──│                           │
     │    :61618/oauth/      │                           │
     │    callback?code=XYZ  │                           │
     │    &state=ABC         │                           │
     │                       │                           │
     │ 16. POST /token       │                           │
     │    grant_type=auth_   │                           │
     │    code&code=XYZ      │                           │
     │──────────────────────>│                           │
     │                       │                           │
     │                17. Đổi redirect_uri → :3000       │
     │                 để khớp với authorize step       │
     │                       │── 18. POST /token ──────>│
     │                       │    redirect_uri=:3000 ✓  │
     │                       │                           │
     │                       │<── 19. access_token + ───│
     │                       │     refresh_token        │
     │<── 20. token response─│                           │
     │                       │                           │
     │ 21. POST /mcp         │                           │
     │    Bearer <token>     │                           │
     │──────────────────────>│                           │
     │                       │── 22. GET /me (Graph) ──>│
     │                       │<── 23. user info ────────│
     │                       │                           │
     │<── 24. MCP Response ──│                           │
     │                       │                           │
```

## Chi tiết từng bước

### Bước 1-2: Discovery & 401 Challenge

Client gửi request MCP không có token. Server trả về 401 với header:

```
HTTP/1.1 401 Unauthorized
WWW-Authenticate: Bearer
  resource_metadata="http://localhost:3000/.well-known/oauth-protected-resource",
  authorization_servers="http://localhost:3000"
```

### Bước 3-4: Protected Resource Metadata

```
GET http://localhost:3000/.well-known/oauth-protected-resource
```

Response:
```json
{
  "resource": "http://localhost:3000/mcp",
  "authorization_servers": ["http://localhost:3000"]
}
```

`authorization_servers` trỏ về chính MCP server (không phải Microsoft trực tiếp) vì Microsoft không hỗ trợ DCR. Server của ta đóng vai trò **DCR Proxy** + **Callback Proxy**.

### Bước 5-6: Authorization Server Metadata

```
GET http://localhost:3000/.well-known/oauth-authorization-server
```

Response:
```json
{
  "issuer": "http://localhost:3000",
  "authorization_endpoint": "http://localhost:3000/authorize",
  "token_endpoint": "http://localhost:3000/token",
  "registration_endpoint": "http://localhost:3000/register",
  "response_types_supported": ["code"],
  "code_challenge_methods_supported": ["S256"],
  "token_endpoint_auth_methods_supported": ["none", "client_secret_post"],
  "scopes_supported": [
    "openid", "profile", "offline_access",
    "User.Read", "User.ReadBasic.All",
    "Team.ReadBasic.All", "Channel.ReadBasic.All",
    "ChannelMessage.Read.All", "TeamMember.Read.All",
    "Chat.Read"
  ]
}
```

**Quan trọng:** `authorization_endpoint`, `token_endpoint`, và `registration_endpoint` đều trỏ về MCP server (không phải Microsoft trực tiếp). Server đóng vai trò **OAuth Proxy** — nhận authorize + token request từ Kiro, forward lên Microsoft với redirect_uri được chuẩn hóa.

### Bước 7-8: Dynamic Client Registration (DCR)

```
POST http://localhost:3000/register
```

Response:
```json
{
  "client_id": "14d82eec-204b-4c2f-b7e8-296a70dab67e",
  "client_id_issued_at": 1748572800,
  "client_secret_expires_at": 0,
  "grant_types": ["authorization_code", "refresh_token"],
  "response_types": ["code"],
  "redirect_uris": ["http://localhost", "http://127.0.0.1"]
}
```

`client_id` là Microsoft Graph CLI app — một public client đã được pre-register với Microsoft, không cần client secret. `redirect_uris` khớp với registered redirect URIs trong Azure AD.

### Bước 9-15: Authorization Code Flow (PKCE) + Callback Proxy

Client tạo `code_verifier` (random string) và `code_challenge` (SHA256 hash), mở browser với URL:

```
http://localhost:3000/authorize?
  response_type=code
  &client_id=14d82eec-204b-4c2f-b7e8-296a70dab67e
  &redirect_uri=http://localhost:61618/oauth/callback    ← Kiro's redirect_uri
  &state=<random-uuid>
  &code_challenge=<SHA256(code_verifier)>
  &code_challenge_method=S256
  &scope=User.Read+Team.ReadBasic.All+...+offline_access
```

**Server xử lý (authorizeHandler):**

1. Lưu mapping `state → redirect_uri gốc của Kiro` vào `pendingCallbacks` Map
2. **Đổi redirect_uri** từ `http://localhost:61618/oauth/callback` → `http://localhost:3000` (origin only, bỏ path /oauth/callback)

```
src/middleware/auth.ts:89-93

pendingCallbacks.set(state, { redirectUri: ru, timestamp: Date.now() });
const proxyRu = `http://localhost:${port}`;
redirectUrl.searchParams.set("redirect_uri", proxyRu);
```

3. Redirect browser (302) đến Microsoft với `redirect_uri=http://localhost:3000`

```
https://login.microsoftonline.com/common/oauth2/v2.0/authorize?
  client_id=14d82eec-...
  &response_type=code
  &redirect_uri=http://localhost:3000                    ← Đã proxy, không có path
  &scope=User.Read+Team.ReadBasic.All+...offline_access
  &code_challenge=...
  &code_challenge_method=S256
```

**Tại sao cần proxy?** Azure AD app (`14d82eec-...`) chỉ đăng ký `http://localhost` (origin, không path). Kiro dùng `http://localhost:{port}/oauth/callback` (có path) → Azure từ chối (`AADSTS90023`). Server proxy: gửi `http://localhost:3000` (origin only) lên Azure, rồi chuyển tiếp callback về Kiro.

**Server nhận callback từ Microsoft (bước 13-14):**

Microsoft redirect về `http://localhost:3000/?code=XYZ&state=ABC`. Server catch ở root path `/` qua middleware:

```typescript
src/index.ts:348-354

app.use((req, res, next) => {
  if (req.path === "/" && req.query.code && req.query.state) {
    callbackHandler(req, res);
  } else {
    next();
  }
});
```

`callbackHandler` tra `pendingCallbacks.get(state)` → lấy redirect_uri gốc của Kiro → 302 redirect browser về:

```
http://localhost:61618/oauth/callback?code=XYZ&state=ABC
```

Kiro (đang listen trên port 61618) nhận được code tại chính xác path `/oauth/callback` mà nó mong đợi.

### Bước 16-20: Token Exchange (qua proxy)

Kiro gửi POST đến MCP server (KHÔNG gửi thẳng Microsoft):

```
POST http://localhost:3000/token
Content-Type: application/x-www-form-urlencoded

grant_type=authorization_code
&code=<code từ redirect>
&redirect_uri=http://localhost:61618/oauth/callback
&client_id=14d82eec-204b-4c2f-b7e8-296a70dab67e
&code_verifier=<code_verifier gốc>
```

**Server xử lý (tokenExchangeHandler):**

Đổi `redirect_uri` → `http://localhost:3000` để khớp với redirect_uri đã dùng ở authorize step (bắt buộc để Azure chấp nhận), rồi forward lên Microsoft:

```
src/middleware/auth.ts:146

body.set("redirect_uri", `http://localhost:${port}`);
```

```
POST https://login.microsoftonline.com/common/oauth2/v2.0/token
Content-Type: application/x-www-form-urlencoded

grant_type=authorization_code
&code=<code>
&redirect_uri=http://localhost:3000                    ← Đã proxy, khớp authorize
&client_id=14d82eec-204b-4c2f-b7e8-296a70dab67e
&code_verifier=<code_verifier>
&scope=openid+profile+offline_access+...
```

Response (forwarded back to Kiro):
```json
{
  "access_token": "eyJ0eXAi...",
  "refresh_token": "0.AAAA...",
  "expires_in": 3600,
  "scope": "User.Read Team.ReadBasic.All ..."
}
```

**Quan trọng:** `redirect_uri` trong authorize step và token exchange step **phải giống hệt nhau** theo OAuth 2.0 spec. Nếu không, Azure trả về `AADSTS90023: invalid redirect_uri`. Server đảm bảo cả 2 bước đều dùng `http://localhost:3000` (origin only).

### Bước 21-24: Token Validation & MCP

Client gửi access token qua `Authorization: Bearer` header đến `/mcp`. Server validate token bằng cách gọi `GET https://graph.microsoft.com/v1.0/me`.

Nếu thành công → token được lưu vào `AsyncLocalStorage` → `GraphService.getClient()` dùng token này cho mọi Graph API call.

```
src/middleware/auth.ts:184-200

const response = await fetch(GRAPH_ME_URL, {
  headers: { Authorization: `Bearer ${token}` },
});
if (!response.ok) {
  throw new Error(`Token validation failed: ${response.status}`);
}
const user = await response.json();
// Lưu info vào req.auth
(req as any).auth = { token, userId, displayName, userPrincipalName };
// Lưu token vào AsyncLocalStorage cho GraphService dùng
runWithBearerToken(token, () => next());
```

## Cấu trúc code

| File | Vai trò |
|------|---------|
| `src/index.ts:254-256` | `createMcpExpressApp()` + `express.urlencoded()` middleware |
| `src/index.ts:340-363` | Wire up OAuth endpoints + callback proxy middleware |
| `src/middleware/auth.ts:44-53` | `oauthProtectedResourceHandler()` |
| `src/middleware/auth.ts:55-74` | `oauthAuthorizationServerHandler()` |
| `src/middleware/auth.ts:76-97` | `authorizeHandler()` — proxy callback + lưu state→redirectUri |
| `src/middleware/auth.ts:99-121` | `oauthCallbackHandler()` — tra Map + redirect về Kiro |
| `src/middleware/auth.ts:23-35` | `pendingCallbacks` Map + cleanup interval |
| `src/middleware/auth.ts:123-134` | `dcrRegisterHandler()` — static client_id |
| `src/middleware/auth.ts:137-165` | `tokenExchangeHandler()` — proxy token request |
| `src/middleware/auth.ts:167-215` | `requireBearerAuth()` — validate token qua Graph API |
| `src/services/bearer-token.ts` | `AsyncLocalStorage` per-request token context |
| `src/services/graph.ts:188-206` | `getClient()`: ưu tiên bearer token → AUTH_TOKEN → MSAL |

## Endpoints

| Method | Path | Auth Required | Purpose |
|--------|------|---------------|---------|
| GET | `/.well-known/oauth-protected-resource` | No | OAuth 2.1 resource metadata |
| GET | `/.well-known/oauth-authorization-server` | No | OAuth 2.1 authorization server metadata |
| GET | `/authorize` | No | OAuth authorize endpoint — proxy redirect_uri → Azure |
| POST | `/register` | No | Dynamic Client Registration — returns static client_id |
| POST | `/token` | No | Token exchange — proxy redirect_uri → Azure |
| GET/POST/DELETE | `/mcp` | Bearer token | MCP protocol requests |
| (middleware) | `/` (root) | No | Catch Azure callback (code+state) → redirect to Kiro |

## Sử dụng

```bash
# Build + start HTTP server with OAuth (port 3000)
npm run build
TEAMS_MCP_TRANSPORT=http TEAMS_MCP_OAUTH=true node dist/index.js

# Hoặc qua start.bat (option 3) — tự build trước khi start
# start.bat cũng hỗ trợ:
#   option 1: HTTP (port 3000)
#   option 2: HTTP (custom port)
#   option 3: HTTP + OAuth (port 3000)
#   option 4: stdio mode

# Custom port
TEAMS_MCP_PORT=8080 TEAMS_MCP_TRANSPORT=http TEAMS_MCP_OAUTH=true node dist/index.js
```

Kiro config (`.kiro/settings/mcp.json`):
```json
{
  "mcpServers": {
    "teams-mcp-oauth": {
      "url": "http://localhost:3000/mcp",
      "disabled": false
    }
  }
}
```

## Tại sao cần DCR Proxy + Callback Proxy?

MCP OAuth 2.1 spec yêu cầu authorization server hỗ trợ **Dynamic Client Registration (RFC 7591)**. Microsoft Entra ID không hỗ trợ DCR cho third-party clients.

Giải pháp: Teams-MCP host một DCR proxy endpoint `/register`, trả về static `client_id` của Microsoft Graph CLI app — một public client đã pre-register với Microsoft, không cần client secret, phù hợp cho PKCE flow.

### Callback Proxy — tại sao cần?

Azure AD app `14d82eec-...` (Microsoft Graph CLI public client) chỉ có registered redirect URI: `http://localhost`, `http://127.0.0.1` (origin only, không port, không path).

Kiro dùng redirect_uri có dạng `http://localhost:{random_port}/oauth/callback`:
- **Port khác** → Azure cho public client chấp nhận any port ✓
- **Path `/oauth/callback`** → Azure từ chối vì không khớp registered URI ✗

Do đó server phải làm **Callback Proxy**:

| Bước | redirect_uri thực tế |
|------|---------------------|
| Kiro → Server (`/authorize`) | `http://localhost:61618/oauth/callback` (Kiro's) |
| Server → Azure | `http://localhost:3000` (origin only, Azure chấp nhận) |
| Azure → Server (root `/`) | `http://localhost:3000/?code=...&state=...` |
| Server → Kiro (302 redirect) | `http://localhost:61618/oauth/callback?code=...&state=...` |
| Kiro → Server (`/token`) | `http://localhost:61618/oauth/callback` (Kiro's, trong body) |
| Server → Azure (`/token`) | `http://localhost:3000` (proxy, khớp authorize step) |

`pendingCallbacks` Map (keyed by `state`) là cầu nối giữa authorize step và callback step. Cleanup tự động sau 5 phút qua `setInterval`.

## Bảo mật

- **PKCE (S256):** Ngăn chặn authorization code interception attack
- **Không client secret:** Public client dùng PKCE thay vì shared secret
- **Token validation:** Mỗi token được validate qua `/me` trước khi chấp nhận
- **Per-request context:** Token được lưu trong `AsyncLocalStorage`, đảm bảo isolation giữa các concurrent requests
- **Short-lived tokens:** Access token hết hạn sau 1 giờ, refresh token tự động renew
- **Callback proxy state validation:** `pendingCallbacks` Map chỉ chấp nhận state đã được tạo trong authorize step, ngăn chặn CSRF
