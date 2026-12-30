export interface AppConfig {
  readonly port: number;
  readonly frontendUrl: string;
  readonly sslEnabled: boolean;
  readonly microsoft: {
    readonly clientId: string;
    readonly tenantId: string;
    readonly clientSecret: string;
    readonly redirectUri: string;
    readonly authority: string;
    readonly isConfigured: boolean;
  };
}

export const MICROSOFT_GRAPH_SCOPES: readonly string[] = [
  "openid",
  "profile",
  "offline_access",
  "User.Read",
  "Mail.Send",
];

export default (): AppConfig => {
  const port = Number(process.env.PORT ?? "3001");
  const frontendUrl = (process.env.FRONTEND_URL ?? "https://localhost:3000").replace(/\/+$/, "");
  const sslEnabled = (process.env.SSL_ENABLED ?? "true").toLowerCase() !== "false";

  const clientId = (process.env.MICROSOFT_CLIENT_ID ?? "").trim();
  const tenantId = (process.env.MICROSOFT_TENANT_ID ?? "common").trim() || "common";
  const clientSecret = (process.env.MICROSOFT_CLIENT_SECRET ?? "").trim();
  const redirectUri = (
    process.env.MICROSOFT_REDIRECT_URI ?? "https://localhost:3001/api/auth/microsoft/callback"
  ).trim();

  return {
    port: Number.isFinite(port) && port > 0 ? port : 3001,
    frontendUrl,
    sslEnabled,
    microsoft: {
      clientId,
      tenantId,
      clientSecret,
      redirectUri,
      authority: `https://login.microsoftonline.com/${tenantId}`,
      isConfigured: Boolean(clientId && clientSecret && redirectUri),
    },
  };
};
