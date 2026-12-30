import type { OutlookConnectionState } from "../types/outlook.types";

export interface ConnectionStatusMeta {
  readonly label: string;
  readonly color: "success" | "warning" | "danger" | "informative";
}

export function getConnectionStatusMeta(
  status: OutlookConnectionState["status"]
): ConnectionStatusMeta {
  switch (status) {
    case "connected":
      return { label: "Connected to Outlook", color: "success" };
    case "loading":
      return { label: "Connecting...", color: "informative" };
    case "standalone":
      return { label: "Browser Preview", color: "warning" };
    case "unsupported":
      return { label: "Unsupported Host", color: "warning" };
    case "error":
      return { label: "Connection Error", color: "danger" };
  }
}

export function getUserInitials(displayName: string, emailAddress: string): string {
  const source = displayName.trim() || emailAddress.split("@")[0]?.trim() || "OF";
  const parts = source
    .replace(/[._-]+/g, " ")
    .split(/\s+/)
    .filter(Boolean);

  if (parts.length >= 2) {
    const first = parts[0]?.[0] ?? "";
    const last = parts[parts.length - 1]?.[0] ?? "";
    return `${first}${last}`.toUpperCase();
  }

  return source.slice(0, 2).toUpperCase();
}

export function formatAccountType(accountType?: string): string | undefined {
  if (!accountType) {
    return undefined;
  }

  const normalized = accountType.trim().toLowerCase();
  const labels: Record<string, string> = {
    office365: "Microsoft 365",
    enterprise: "Exchange Enterprise",
    outlookcom: "Outlook.com",
    gmail: "Gmail",
    yahoo: "Yahoo",
    icloud: "iCloud",
  };

  return labels[normalized] ?? accountType;
}
