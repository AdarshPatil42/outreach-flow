import type {
  ApiErrorBody,
  AuthStatusApiResponse,
  SendTestEmailPayload,
  SendTestEmailResult,
} from "../types/auth.types";

export const BACKEND_BASE_URL = "https://localhost:3001";
const API_BASE_URL = `${BACKEND_BASE_URL}/api`;

export class ApiRequestError extends Error {
  readonly code: string;
  readonly statusCode?: number;

  constructor(message: string, code = "REQUEST_FAILED", statusCode?: number) {
    super(message);
    this.name = "ApiRequestError";
    this.code = code;
    this.statusCode = statusCode;
  }
}

async function parseResponse<T>(response: Response): Promise<T> {
  if (response.ok) {
    return (await response.json()) as T;
  }

  let body: ApiErrorBody = {};
  try {
    body = (await response.json()) as ApiErrorBody;
  } catch {
    // Non-JSON error body
  }

  const message =
    body.details && body.details.length > 0
      ? body.details.join(" ")
      : body.message || `Request failed with HTTP ${response.status}.`;

  throw new ApiRequestError(message, body.code || "REQUEST_FAILED", response.status);
}

export async function getAuthStatus(): Promise<AuthStatusApiResponse> {
  try {
    const response = await fetch(`${API_BASE_URL}/auth/status`, {
      method: "GET",
      credentials: "include",
      headers: { Accept: "application/json" },
    });
    return parseResponse<AuthStatusApiResponse>(response);
  } catch (error) {
    if (error instanceof ApiRequestError) {
      throw error;
    }
    throw new ApiRequestError(
      "Unable to reach the OutreachFlow backend at https://localhost:3001. Verify that the backend server is running and its HTTPS certificate is trusted.",
      "BACKEND_UNREACHABLE"
    );
  }
}

export async function exchangeSessionHandoff(handoffCode: string): Promise<AuthStatusApiResponse> {
  try {
    const response = await fetch(`${API_BASE_URL}/auth/session/exchange`, {
      method: "POST",
      credentials: "include",
      headers: {
        "Content-Type": "application/json",
        Accept: "application/json",
      },
      body: JSON.stringify({ handoffCode }),
    });
    return parseResponse<AuthStatusApiResponse>(response);
  } catch (error) {
    if (error instanceof ApiRequestError) {
      throw error;
    }
    throw new ApiRequestError(
      "Unable to complete session exchange with the OutreachFlow backend.",
      "BACKEND_UNREACHABLE"
    );
  }
}

export async function disconnectMicrosoftAccount(): Promise<void> {
  try {
    const response = await fetch(`${API_BASE_URL}/auth/logout`, {
      method: "POST",
      credentials: "include",
      headers: { Accept: "application/json" },
    });
    await parseResponse<{ disconnected: boolean }>(response);
  } catch (error) {
    if (error instanceof ApiRequestError) {
      throw error;
    }
    throw new ApiRequestError(
      "Unable to disconnect account because the backend is unreachable.",
      "BACKEND_UNREACHABLE"
    );
  }
}

export async function sendTestEmail(payload: SendTestEmailPayload): Promise<SendTestEmailResult> {
  try {
    const response = await fetch(`${API_BASE_URL}/email/send-test`, {
      method: "POST",
      credentials: "include",
      headers: {
        "Content-Type": "application/json",
        Accept: "application/json",
      },
      body: JSON.stringify(payload),
    });
    return parseResponse<SendTestEmailResult>(response);
  } catch (error) {
    if (error instanceof ApiRequestError) {
      throw error;
    }
    throw new ApiRequestError(
      "Unable to reach the backend to send the test email.",
      "BACKEND_UNREACHABLE"
    );
  }
}

interface DialogMessagePayload {
  readonly type: "auth-success" | "auth-error";
  readonly handoffCode?: string;
  readonly errorCode?: string;
  readonly message?: string;
}

/**
 * Opens Microsoft OAuth 2.0 Authorization Code + PKCE flow via the official
 * Office.context.ui.displayDialogAsync API so login works cleanly inside
 * Outlook on the web, new Outlook, and classic Outlook WebView2.
 */
export function openMicrosoftAuthDialog(expectedEmail?: string): Promise<string> {
  return new Promise((resolve, reject) => {
    if (typeof Office === "undefined" || !Office.context?.ui?.displayDialogAsync) {
      reject(
        new ApiRequestError(
          "Microsoft sign-in dialog is only available inside Microsoft Outlook.",
          "DIALOG_UNAVAILABLE"
        )
      );
      return;
    }

    const startUrl = new URL("/auth-callback.html", window.location.origin);
    startUrl.searchParams.set("action", "start");
    if (expectedEmail) {
      startUrl.searchParams.set("expectedEmail", expectedEmail);
    }

    Office.context.ui.displayDialogAsync(
      startUrl.toString(),
      { height: 65, width: 45, promptBeforeOpen: false },
      (asyncResult) => {
        if (asyncResult.status !== Office.AsyncResultStatus.Succeeded) {
          reject(
            new ApiRequestError(
              asyncResult.error?.message || "Unable to open the Microsoft sign-in window.",
              "DIALOG_OPEN_FAILED"
            )
          );
          return;
        }

        const dialog = asyncResult.value;
        let settled = false;

        dialog.addEventHandler(
          Office.EventType.DialogMessageReceived,
          (arg: { message: string } | { error: number }) => {
            if (settled) {
              return;
            }
            settled = true;
            dialog.close();

            if (!("message" in arg)) {
              reject(new ApiRequestError("Authentication dialog failed.", "DIALOG_ERROR"));
              return;
            }

            try {
              const payload = JSON.parse(arg.message) as DialogMessagePayload;
              if (payload.type === "auth-success" && payload.handoffCode) {
                resolve(payload.handoffCode);
                return;
              }
              reject(
                new ApiRequestError(
                  payload.message || "Microsoft authentication could not be completed.",
                  payload.errorCode || "AUTH_CALLBACK_FAILED"
                )
              );
            } catch {
              reject(
                new ApiRequestError(
                  "Received an invalid response from the authentication dialog.",
                  "DIALOG_INVALID_RESPONSE"
                )
              );
            }
          }
        );

        dialog.addEventHandler(Office.EventType.DialogEventReceived, () => {
          if (settled) {
            return;
          }
          settled = true;
          reject(
            new ApiRequestError(
              "Microsoft sign-in window was closed before completing.",
              "CANCELLED"
            )
          );
        });
      }
    );
  });
}
