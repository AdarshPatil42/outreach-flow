export interface AuthenticatedGraphUser {
  readonly id: string;
  readonly displayName: string;
  readonly email: string;
  readonly userPrincipalName?: string;
  readonly tenantId?: string;
}

export interface AuthStatusApiResponse {
  readonly authenticated: boolean;
  readonly authConfigured: boolean;
  readonly user?: AuthenticatedGraphUser;
  readonly accountMismatch?: boolean;
  readonly expectedEmail?: string;
  readonly errorCode?: string;
  readonly message?: string;
}

export interface ApiErrorBody {
  readonly statusCode?: number;
  readonly code?: string;
  readonly message?: string;
  readonly details?: readonly string[];
}

export type MicrosoftAuthState =
  | { readonly status: "loading" }
  | {
      readonly status: "unauthenticated";
      readonly authConfigured: boolean;
      readonly message?: string;
      readonly errorCode?: string;
    }
  | {
      readonly status: "authenticated";
      readonly authConfigured: boolean;
      readonly user: AuthenticatedGraphUser;
      readonly accountMismatch: boolean;
      readonly expectedEmail?: string;
    }
  | {
      readonly status: "error";
      readonly authConfigured: boolean;
      readonly errorCode?: string;
      readonly message: string;
    };

export type EmailContentType = "text" | "html";

export interface SendTestEmailPayload {
  readonly to: string;
  readonly subject: string;
  readonly body: string;
  readonly contentType: EmailContentType;
}

export interface SendTestEmailResult {
  readonly status: "accepted";
  readonly provider: string;
  readonly statusCode: number;
  readonly requestId?: string;
  readonly message: string;
}
