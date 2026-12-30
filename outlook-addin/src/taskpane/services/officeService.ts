import type { MailboxUserProfile, OutlookConnectionState } from "../types/outlook.types";

const OFFICE_INIT_TIMEOUT_MS = 8000;

function formatPlatformName(platform?: Office.PlatformType): string {
  if (!platform) {
    return "Unknown Platform";
  }

  switch (platform) {
    case Office.PlatformType.PC:
      return "Windows";
    case Office.PlatformType.OfficeOnline:
      return "Web";
    case Office.PlatformType.Mac:
      return "macOS";
    case Office.PlatformType.iOS:
      return "iOS";
    case Office.PlatformType.Android:
      return "Android";
    case Office.PlatformType.Universal:
      return "Windows (Universal)";
    default:
      return String(platform);
  }
}

function readMailboxUserProfile(): MailboxUserProfile {
  const mailbox = Office.context?.mailbox;
  if (!mailbox || !mailbox.userProfile) {
    throw new Error(
      "Mailbox user profile is unavailable. Verify that the add-in is running inside an active Outlook mailbox."
    );
  }

  const displayName = mailbox.userProfile.displayName?.trim() || "Unknown User";
  const emailAddress = mailbox.userProfile.emailAddress?.trim() || "Unavailable";
  const accountType = mailbox.userProfile.accountType?.trim() || undefined;

  return {
    displayName,
    emailAddress,
    ...(accountType ? { accountType } : {}),
  };
}

function resolveOfficeHost(info: {
  host: Office.HostType;
  platform: Office.PlatformType;
}): OutlookConnectionState {
  if (!info.host) {
    return {
      status: "standalone",
      message:
        "OutreachFlow was opened outside Microsoft Outlook. Sideload and open it from the Outlook ribbon to connect your mailbox context.",
    };
  }

  if (info.host !== Office.HostType.Outlook) {
    return {
      status: "unsupported",
      hostName: String(info.host),
      message: `OutreachFlow is designed for Microsoft Outlook and does not support ${String(info.host)}.`,
    };
  }

  try {
    const profile = readMailboxUserProfile();
    return {
      status: "connected",
      profile,
      platform: formatPlatformName(info.platform),
    };
  } catch (error) {
    return {
      status: "error",
      message:
        error instanceof Error
          ? error.message
          : "Unable to read the current Outlook mailbox profile.",
    };
  }
}

/**
 * Initializes Office.js using Office.onReady() and reads the active Outlook
 * mailbox user profile without exposing personal data to console logs.
 *
 * Note: Reading mailbox.userProfile provides host context only and does not
 * perform Microsoft Graph authentication or authorization.
 */
export async function initializeOutlookContext(
  timeoutMs: number = OFFICE_INIT_TIMEOUT_MS
): Promise<OutlookConnectionState> {
  if (typeof window === "undefined" || typeof Office === "undefined" || !Office.onReady) {
    return {
      status: "standalone",
      message:
        "Office.js is not available in this browser session. Open OutreachFlow inside Microsoft Outlook to view your connected mailbox profile.",
    };
  }

  let timeoutHandle: ReturnType<typeof setTimeout> | undefined;

  try {
    const info = await Promise.race([
      Office.onReady(),
      new Promise<never>((_resolve, reject) => {
        timeoutHandle = setTimeout(() => {
          reject(
            new Error(
              "Timed out waiting for Office.js to initialize. Try reloading the task pane or restarting Outlook."
            )
          );
        }, timeoutMs);
      }),
    ]);

    return resolveOfficeHost(info);
  } catch (error) {
    return {
      status: "error",
      message:
        error instanceof Error
          ? error.message
          : "An unexpected error occurred while initializing Office.js.",
    };
  } finally {
    if (timeoutHandle !== undefined) {
      clearTimeout(timeoutHandle);
    }
  }
}
