import type { AccountInfo } from "@azure/msal-node";

export interface AuthenticatedUserProfile {
  readonly id: string;
  readonly displayName: string;
  readonly email: string;
  readonly userPrincipalName?: string;
  readonly tenantId?: string;
}

export interface UserSession {
  readonly sessionId: string;
  readonly userId: string;
  readonly account: AccountInfo;
  readonly profile: AuthenticatedUserProfile;
  readonly expectedEmail?: string;
  readonly accountMismatch: boolean;
  readonly createdAt: string;
  readonly expiresAt: number;
}

export interface PendingAuthRequest {
  readonly state: string;
  readonly codeVerifier: string;
  readonly expectedEmail?: string;
  readonly createdAt: number;
}

export interface AuthHandoffEntry {
  readonly sessionId: string;
  readonly expiresAt: number;
}

export interface AuthStatusResponse {
  readonly authenticated: boolean;
  readonly authConfigured: boolean;
  readonly user?: AuthenticatedUserProfile;
  readonly accountMismatch?: boolean;
  readonly expectedEmail?: string;
  readonly errorCode?: string;
  readonly message?: string;
}
