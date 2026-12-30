import { InteractionRequiredAuthError, type ConfidentialClientApplication } from "@azure/msal-node";
import { ServiceUnavailableException, UnauthorizedException } from "@nestjs/common";
import { ConfigService } from "@nestjs/config";
import { Test } from "@nestjs/testing";
import { AuthService, mapOAuthError, MSAL_CLIENT_FACTORY } from "./auth.service";
import { SessionService } from "./session.service";
import { TokenCacheService } from "./token-cache.service";

const mockAccount = {
  homeAccountId: "home-user-1",
  environment: "login.windows.net",
  tenantId: "tenant-123",
  username: "alex@contoso.com",
  localAccountId: "local-1",
  name: "Alex Morgan",
};

function createMockMsalClient(
  overrides?: Partial<{
    getAuthCodeUrl: jest.Mock;
    acquireTokenByCode: jest.Mock;
    acquireTokenSilent: jest.Mock;
    serialize: jest.Mock;
    deserialize: jest.Mock;
    getAccountByHomeId: jest.Mock;
    removeAccount: jest.Mock;
  }>
): ConfidentialClientApplication {
  const tokenCache = {
    serialize: overrides?.serialize ?? jest.fn().mockReturnValue('{"cache":"serialized-v1"}'),
    deserialize: overrides?.deserialize ?? jest.fn(),
    getAccountByHomeId: overrides?.getAccountByHomeId ?? jest.fn().mockResolvedValue(mockAccount),
    removeAccount: overrides?.removeAccount ?? jest.fn().mockResolvedValue(undefined),
  };

  return {
    getAuthCodeUrl:
      overrides?.getAuthCodeUrl ??
      jest
        .fn()
        .mockResolvedValue(
          "https://login.microsoftonline.com/common/oauth2/v2.0/authorize?state=mock"
        ),
    acquireTokenByCode:
      overrides?.acquireTokenByCode ??
      jest.fn().mockResolvedValue({
        accessToken: "mock-access-token",
        account: mockAccount,
      }),
    acquireTokenSilent:
      overrides?.acquireTokenSilent ??
      jest.fn().mockResolvedValue({
        accessToken: "refreshed-access-token",
        account: mockAccount,
      }),
    getTokenCache: () => tokenCache,
  } as unknown as ConfidentialClientApplication;
}

describe("mapOAuthError", () => {
  it("maps admin consent errors explicitly", () => {
    expect(mapOAuthError("consent_required", "AADSTS90094: needs admin consent").code).toBe(
      "ADMIN_CONSENT_REQUIRED"
    );
    expect(mapOAuthError(undefined, "AADSTS65001: user has not consented").code).toBe(
      "ADMIN_CONSENT_REQUIRED"
    );
  });

  it("maps denied consent and revoked sessions", () => {
    expect(mapOAuthError("access_denied").code).toBe("CONSENT_DENIED");
    expect(mapOAuthError("invalid_grant").code).toBe("SESSION_EXPIRED");
  });
});

describe("AuthService", () => {
  const configuredMs = {
    clientId: "client-id-1",
    tenantId: "common",
    clientSecret: "client-secret-1",
    redirectUri: "https://localhost:3001/api/auth/microsoft/callback",
    authority: "https://login.microsoftonline.com/common",
    isConfigured: true,
  };

  let authService: AuthService;
  let tokenCacheService: TokenCacheService;
  let sessionService: SessionService;
  let mockClient: ConfidentialClientApplication;
  let msConfig: typeof configuredMs;

  beforeEach(async () => {
    msConfig = { ...configuredMs };
    mockClient = createMockMsalClient();
    global.fetch = jest.fn().mockResolvedValue({
      ok: true,
      json: async () => ({
        id: "graph-user-1",
        displayName: "Alex Morgan",
        mail: "alex@contoso.com",
        userPrincipalName: "alex@contoso.com",
      }),
    }) as jest.Mock;

    const moduleRef = await Test.createTestingModule({
      providers: [
        AuthService,
        TokenCacheService,
        SessionService,
        {
          provide: ConfigService,
          useValue: {
            get: () => msConfig,
          },
        },
        {
          provide: MSAL_CLIENT_FACTORY,
          useValue: () => mockClient,
        },
      ],
    }).compile();

    authService = moduleRef.get(AuthService);
    tokenCacheService = moduleRef.get(TokenCacheService);
    sessionService = moduleRef.get(SessionService);
  });

  afterEach(() => {
    jest.restoreAllMocks();
  });

  it("throws AUTH_NOT_CONFIGURED when Entra ID credentials are missing", async () => {
    msConfig.isConfigured = false;
    await expect(authService.createLoginUrl()).rejects.toThrow(ServiceUnavailableException);
  });

  it("creates PKCE login URL and completes callback with handoff code", async () => {
    const authUrl = await authService.createLoginUrl("alex@contoso.com");
    expect(authUrl).toContain("login.microsoftonline.com");

    const getAuthCodeUrlMock = mockClient.getAuthCodeUrl as jest.Mock;
    const calledWith = getAuthCodeUrlMock.mock.calls[0][0] as {
      state: string;
      codeChallenge: string;
      codeChallengeMethod: string;
      scopes: string[];
    };
    expect(calledWith.codeChallengeMethod).toBe("S256");
    expect(calledWith.scopes).toEqual([
      "openid",
      "profile",
      "offline_access",
      "User.Read",
      "Mail.Send",
    ]);

    const { handoffCode, session } = await authService.handleCallback({
      code: "auth-code-123",
      state: calledWith.state,
    });

    expect(handoffCode).toBeTruthy();
    expect(session.accountMismatch).toBe(false);
    expect(session.profile.email).toBe("alex@contoso.com");
    expect(tokenCacheService.has(mockAccount.homeAccountId)).toBe(true);

    const exchanged = authService.exchangeHandoffCode(handoffCode);
    expect(exchanged.sessionId).toBe(session.sessionId);

    // Single-use handoff code cannot be reused
    expect(() => authService.exchangeHandoffCode(handoffCode)).toThrow(UnauthorizedException);
  });

  it("flags account mismatch when authenticated email differs from Outlook mailbox", async () => {
    await authService.createLoginUrl("different@contoso.com");
    const state = (mockClient.getAuthCodeUrl as jest.Mock).mock.calls[0][0].state as string;

    const { session } = await authService.handleCallback({
      code: "auth-code-456",
      state,
    });

    expect(session.accountMismatch).toBe(true);
    expect(session.expectedEmail).toBe("different@contoso.com");
  });

  it("rejects callback with invalid or missing state", async () => {
    await expect(
      authService.handleCallback({
        code: "auth-code",
        state: "unknown-state",
      })
    ).rejects.toThrow(UnauthorizedException);
  });

  it("acquires token silently and persists rotated cache", async () => {
    const serializeMock = jest.fn().mockReturnValue('{"cache":"rotated-v2"}');
    mockClient = createMockMsalClient({ serialize: serializeMock });
    tokenCacheService.set(mockAccount.homeAccountId, '{"cache":"initial-v1"}');

    const token = await authService.acquireAccessTokenForUser(mockAccount.homeAccountId, [
      "Mail.Send",
    ]);
    expect(token).toBe("refreshed-access-token");
    expect(tokenCacheService.get(mockAccount.homeAccountId)).toBe('{"cache":"rotated-v2"}');
  });

  it("clears cached token and throws when InteractionRequiredAuthError occurs", async () => {
    mockClient = createMockMsalClient({
      acquireTokenSilent: jest
        .fn()
        .mockRejectedValue(new InteractionRequiredAuthError("invalid_grant", "Token revoked")),
    });
    tokenCacheService.set(mockAccount.homeAccountId, '{"cache":"stale"}');

    await expect(
      authService.acquireAccessTokenForUser(mockAccount.homeAccountId, ["Mail.Send"])
    ).rejects.toThrow(UnauthorizedException);
    expect(tokenCacheService.has(mockAccount.homeAccountId)).toBe(false);
  });

  it("removes session and server-side token cache on logout", async () => {
    const session = sessionService.createSession({
      userId: mockAccount.homeAccountId,
      account: mockAccount,
      profile: { id: "1", displayName: "Alex Morgan", email: "alex@contoso.com" },
      accountMismatch: false,
    });
    tokenCacheService.set(mockAccount.homeAccountId, '{"cache":"present"}');

    await authService.logout(session.sessionId);

    expect(sessionService.getSession(session.sessionId)).toBeUndefined();
    expect(tokenCacheService.has(mockAccount.homeAccountId)).toBe(false);
  });
});
