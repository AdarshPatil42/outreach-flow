import {
  ConfidentialClientApplication,
  CryptoProvider,
  InteractionRequiredAuthError,
  type AuthenticationResult,
  type Configuration,
} from "@azure/msal-node";
import {
  BadRequestException,
  Inject,
  Injectable,
  Logger,
  ServiceUnavailableException,
  UnauthorizedException,
} from "@nestjs/common";
import { ConfigService } from "@nestjs/config";
import { randomBytes } from "crypto";
import { MICROSOFT_GRAPH_SCOPES, type AppConfig } from "../config/configuration";
import type {
  AuthenticatedUserProfile,
  AuthStatusResponse,
  UserSession,
} from "./interfaces/auth.interfaces";
import { SessionService } from "./session.service";
import { TokenCacheService } from "./token-cache.service";

export const MSAL_CLIENT_FACTORY = "MSAL_CLIENT_FACTORY";

export type MsalClientFactory = (config: Configuration) => ConfidentialClientApplication;

export interface MappedOAuthError {
  readonly code: string;
  readonly message: string;
}

export function mapOAuthError(error?: string, description?: string): MappedOAuthError {
  const raw = `${error ?? ""} ${description ?? ""}`.toLowerCase();

  if (
    raw.includes("aadsts90094") ||
    raw.includes("aadsts900941") ||
    raw.includes("aadsts65001") ||
    raw.includes("admin consent") ||
    raw.includes("needs permission to access resources")
  ) {
    return {
      code: "ADMIN_CONSENT_REQUIRED",
      message:
        "Organizational admin approval is required to grant the requested Microsoft Graph permissions for this account.",
    };
  }

  if (raw.includes("aadsts50105")) {
    return {
      code: "USER_NOT_ASSIGNED",
      message: "Your Microsoft account is not assigned to this application by your organization.",
    };
  }

  if (error === "access_denied" || error === "consent_required") {
    return {
      code: "CONSENT_DENIED",
      message: "Microsoft sign-in or permission consent was cancelled or denied.",
    };
  }

  if (error === "invalid_grant" || error === "interaction_required") {
    return {
      code: "SESSION_EXPIRED",
      message: "Your Microsoft authorization has expired or was revoked. Please reconnect.",
    };
  }

  return {
    code: "AUTH_CALLBACK_FAILED",
    message: "Microsoft authentication could not be completed. Please try again.",
  };
}

@Injectable()
export class AuthService {
  private readonly logger = new Logger(AuthService.name);
  private readonly cryptoProvider = new CryptoProvider();

  constructor(
    private readonly configService: ConfigService,
    private readonly tokenCacheService: TokenCacheService,
    private readonly sessionService: SessionService,
    @Inject(MSAL_CLIENT_FACTORY)
    private readonly msalClientFactory: MsalClientFactory
  ) {}

  isConfigured(): boolean {
    return Boolean(this.getMicrosoftConfig().isConfigured);
  }

  async createLoginUrl(expectedEmail?: string): Promise<string> {
    const msConfig = this.assertConfigured();
    const { verifier, challenge } = await this.cryptoProvider.generatePkceCodes();
    const state = randomBytes(24).toString("base64url");

    this.sessionService.storePendingAuth({
      state,
      codeVerifier: verifier,
      expectedEmail: expectedEmail?.trim().toLowerCase() || undefined,
    });

    const msalClient = this.createMsalClient(msConfig);
    return msalClient.getAuthCodeUrl({
      scopes: [...MICROSOFT_GRAPH_SCOPES],
      redirectUri: msConfig.redirectUri,
      state,
      codeChallenge: challenge,
      codeChallengeMethod: "S256",
      loginHint: expectedEmail?.trim() || undefined,
      prompt: "select_account",
    });
  }

  async handleCallback(params: {
    code?: string;
    state?: string;
    error?: string;
    errorDescription?: string;
  }): Promise<{ handoffCode: string; session: UserSession }> {
    if (params.error) {
      const mapped = mapOAuthError(params.error, params.errorDescription);
      this.logger.warn(`Microsoft OAuth callback returned error code: ${mapped.code}`);
      throw new UnauthorizedException(mapped);
    }

    if (!params.state || !params.code) {
      throw new BadRequestException({
        code: "INVALID_CALLBACK",
        message: "Missing authorization code or state parameter in OAuth callback.",
      });
    }

    const pending = this.sessionService.consumePendingAuth(params.state);
    if (!pending) {
      throw new UnauthorizedException({
        code: "INVALID_AUTH_STATE",
        message: "Authentication session expired or state mismatch detected. Please try again.",
      });
    }

    const msConfig = this.assertConfigured();
    const msalClient = this.createMsalClient(msConfig);

    let tokenResult: AuthenticationResult;
    try {
      tokenResult = await msalClient.acquireTokenByCode({
        code: params.code,
        scopes: [...MICROSOFT_GRAPH_SCOPES],
        redirectUri: msConfig.redirectUri,
        codeVerifier: pending.codeVerifier,
      });
    } catch (error) {
      const msg = error instanceof Error ? error.message : String(error);
      const mapped = mapOAuthError(undefined, msg);
      this.logger.warn(`MSAL token exchange failed: ${mapped.code}`);
      throw new UnauthorizedException(mapped);
    }

    if (!tokenResult.account) {
      throw new UnauthorizedException({
        code: "ACCOUNT_MISSING",
        message: "Microsoft did not return an account record for this sign-in.",
      });
    }

    const userId = tokenResult.account.homeAccountId;
    this.tokenCacheService.set(userId, msalClient.getTokenCache().serialize());

    const profile = await this.fetchGraphProfile(tokenResult.accessToken, tokenResult.account);
    const normalizedExpected = pending.expectedEmail;
    const accountMismatch = Boolean(
      normalizedExpected &&
      profile.email.toLowerCase() !== normalizedExpected &&
      (profile.userPrincipalName?.toLowerCase() ?? "") !== normalizedExpected
    );

    const session = this.sessionService.createSession({
      userId,
      account: tokenResult.account,
      profile,
      expectedEmail: normalizedExpected,
      accountMismatch,
    });

    const handoffCode = this.sessionService.createHandoffCode(session.sessionId);
    return { handoffCode, session };
  }

  exchangeHandoffCode(handoffCode: string): UserSession {
    const session = this.sessionService.consumeHandoffCode(handoffCode);
    if (!session) {
      throw new UnauthorizedException({
        code: "INVALID_HANDOFF_CODE",
        message: "Authentication handoff code is invalid or expired. Please try connecting again.",
      });
    }
    return session;
  }

  getAuthStatus(sessionId: string | undefined): AuthStatusResponse {
    const authConfigured = this.isConfigured();
    if (!sessionId) {
      return {
        authenticated: false,
        authConfigured,
      };
    }

    const session = this.sessionService.getSession(sessionId);
    if (!session) {
      return {
        authenticated: false,
        authConfigured,
        errorCode: "SESSION_EXPIRED",
        message: "Your Microsoft session has expired. Please reconnect.",
      };
    }

    return {
      authenticated: true,
      authConfigured,
      user: session.profile,
      accountMismatch: session.accountMismatch,
      ...(session.expectedEmail ? { expectedEmail: session.expectedEmail } : {}),
    };
  }

  async acquireAccessTokenForUser(
    userId: string,
    scopes: readonly string[] = ["User.Read", "Mail.Send"]
  ): Promise<string> {
    const serializedCache = this.tokenCacheService.get(userId);
    if (!serializedCache) {
      throw new UnauthorizedException({
        code: "SESSION_EXPIRED",
        message: "No cached Microsoft token found for this account. Please reconnect.",
      });
    }

    const msConfig = this.assertConfigured();
    const msalClient = this.createMsalClient(msConfig);
    msalClient.getTokenCache().deserialize(serializedCache);

    const account = await msalClient.getTokenCache().getAccountByHomeId(userId);
    if (!account) {
      this.tokenCacheService.delete(userId);
      throw new UnauthorizedException({
        code: "SESSION_EXPIRED",
        message: "Cached Microsoft account is no longer available. Please reconnect.",
      });
    }

    try {
      const result = await msalClient.acquireTokenSilent({
        account,
        scopes: [...scopes],
      });

      // Persist rotated refresh token / updated cache state back to this user's isolated entry.
      this.tokenCacheService.set(userId, msalClient.getTokenCache().serialize());
      return result.accessToken;
    } catch (error) {
      if (error instanceof InteractionRequiredAuthError) {
        this.tokenCacheService.delete(userId);
        const mapped = mapOAuthError(error.errorCode, error.errorMessage);
        throw new UnauthorizedException({
          code: mapped.code === "ADMIN_CONSENT_REQUIRED" ? mapped.code : "SESSION_EXPIRED",
          message:
            mapped.code === "ADMIN_CONSENT_REQUIRED"
              ? mapped.message
              : "Your Microsoft session expired or was revoked. Please reconnect your account.",
        });
      }

      const msg = error instanceof Error ? error.message : String(error);
      this.logger.warn("Silent token acquisition failed unexpectedly.");
      const mapped = mapOAuthError(undefined, msg);
      throw new UnauthorizedException(mapped);
    }
  }

  async getAuthenticatedProfile(session: UserSession): Promise<AuthenticatedUserProfile> {
    const accessToken = await this.acquireAccessTokenForUser(session.userId, ["User.Read"]);
    return this.fetchGraphProfile(accessToken, session.account);
  }

  async logout(sessionId: string | undefined): Promise<void> {
    const session = this.sessionService.deleteSession(sessionId);
    if (!session) {
      return;
    }

    const serializedCache = this.tokenCacheService.get(session.userId);
    if (serializedCache && this.isConfigured()) {
      try {
        const msConfig = this.getMicrosoftConfig();
        const msalClient = this.createMsalClient(msConfig);
        msalClient.getTokenCache().deserialize(serializedCache);
        await msalClient.getTokenCache().removeAccount(session.account);
      } catch {
        // Proceed with deleting the user's cache entry regardless.
      }
    }
    this.tokenCacheService.delete(session.userId);
  }

  private getMicrosoftConfig(): AppConfig["microsoft"] {
    const config = this.configService.get<AppConfig["microsoft"]>("microsoft");
    if (!config) {
      return {
        clientId: "",
        tenantId: "common",
        clientSecret: "",
        redirectUri: "",
        authority: "https://login.microsoftonline.com/common",
        isConfigured: false,
      };
    }
    return config;
  }

  private assertConfigured(): AppConfig["microsoft"] {
    const msConfig = this.getMicrosoftConfig();
    if (!msConfig.isConfigured) {
      throw new ServiceUnavailableException({
        code: "AUTH_NOT_CONFIGURED",
        message:
          "Microsoft Entra ID credentials are not configured on the backend. Populate MICROSOFT_CLIENT_ID, MICROSOFT_CLIENT_SECRET, and MICROSOFT_REDIRECT_URI in backend/.env.",
      });
    }
    return msConfig;
  }

  private createMsalClient(msConfig: AppConfig["microsoft"]): ConfidentialClientApplication {
    return this.msalClientFactory({
      auth: {
        clientId: msConfig.clientId,
        authority: msConfig.authority,
        clientSecret: msConfig.clientSecret,
      },
    });
  }

  private async fetchGraphProfile(
    accessToken: string,
    account: UserSession["account"]
  ): Promise<AuthenticatedUserProfile> {
    try {
      const response = await fetch(
        "https://graph.microsoft.com/v1.0/me?$select=id,displayName,mail,userPrincipalName",
        {
          headers: {
            Authorization: `Bearer ${accessToken}`,
          },
        }
      );

      if (response.ok) {
        const data = (await response.json()) as {
          id?: string;
          displayName?: string;
          mail?: string | null;
          userPrincipalName?: string;
        };
        const email = data.mail || data.userPrincipalName || account.username;
        return {
          id: data.id || account.localAccountId,
          displayName: data.displayName || account.name || email,
          email,
          ...(data.userPrincipalName ? { userPrincipalName: data.userPrincipalName } : {}),
          ...(account.tenantId ? { tenantId: account.tenantId } : {}),
        };
      }
    } catch {
      this.logger.warn("Unable to reach Microsoft Graph /me; falling back to ID token profile.");
    }

    return {
      id: account.localAccountId,
      displayName: account.name || account.username,
      email: account.username,
      ...(account.tenantId ? { tenantId: account.tenantId } : {}),
    };
  }
}
