import { useCallback, useEffect, useState } from "react";
import {
  ApiRequestError,
  disconnectMicrosoftAccount,
  exchangeSessionHandoff,
  getAuthStatus,
  openMicrosoftAuthDialog,
} from "../services/apiService";
import type { AuthStatusApiResponse, MicrosoftAuthState } from "../types/auth.types";

function mapStatusToState(status: AuthStatusApiResponse): MicrosoftAuthState {
  if (status.authenticated && status.user) {
    return {
      status: "authenticated",
      authConfigured: status.authConfigured,
      user: status.user,
      accountMismatch: Boolean(status.accountMismatch),
      ...(status.expectedEmail ? { expectedEmail: status.expectedEmail } : {}),
    };
  }

  return {
    status: "unauthenticated",
    authConfigured: status.authConfigured,
    ...(status.errorCode ? { errorCode: status.errorCode } : {}),
    ...(status.message ? { message: status.message } : {}),
  };
}

export interface UseMicrosoftAuthResult {
  readonly authState: MicrosoftAuthState;
  readonly isBusy: boolean;
  readonly connect: () => Promise<void>;
  readonly disconnect: () => Promise<void>;
  readonly refresh: () => Promise<void>;
}

export function useMicrosoftAuth(expectedEmail?: string): UseMicrosoftAuthResult {
  const [authState, setAuthState] = useState<MicrosoftAuthState>({ status: "loading" });
  const [isBusy, setIsBusy] = useState(false);

  const refresh = useCallback(async () => {
    setAuthState({ status: "loading" });
    try {
      const response = await getAuthStatus();
      setAuthState(mapStatusToState(response));
    } catch (error) {
      const apiError = error instanceof ApiRequestError ? error : undefined;
      setAuthState({
        status: "error",
        authConfigured: false,
        ...(apiError ? { errorCode: apiError.code } : {}),
        message: apiError?.message || "Unable to verify Microsoft authentication status.",
      });
    }
  }, []);

  useEffect(() => {
    void refresh();
  }, [refresh]);

  const connect = useCallback(async () => {
    setIsBusy(true);
    try {
      const handoffCode = await openMicrosoftAuthDialog(expectedEmail);
      const sessionResponse = await exchangeSessionHandoff(handoffCode);
      setAuthState(mapStatusToState(sessionResponse));
    } catch (error) {
      const apiError = error instanceof ApiRequestError ? error : undefined;
      if (apiError?.code === "CANCELLED") {
        setAuthState((prev) =>
          prev.status === "authenticated"
            ? prev
            : {
                status: "unauthenticated",
                authConfigured: true,
                message: "Microsoft sign-in was cancelled.",
              }
        );
      } else {
        setAuthState({
          status: "error",
          authConfigured: apiError?.code !== "AUTH_NOT_CONFIGURED",
          ...(apiError ? { errorCode: apiError.code } : {}),
          message: apiError?.message || "Microsoft sign-in failed. Please try again.",
        });
      }
    } finally {
      setIsBusy(false);
    }
  }, [expectedEmail]);

  const disconnect = useCallback(async () => {
    setIsBusy(true);
    try {
      await disconnectMicrosoftAccount();
      setAuthState({
        status: "unauthenticated",
        authConfigured: true,
        message: "Microsoft account disconnected.",
      });
    } catch (error) {
      const apiError = error instanceof ApiRequestError ? error : undefined;
      if (apiError?.statusCode === 401) {
        setAuthState({
          status: "unauthenticated",
          authConfigured: true,
        });
      } else {
        setAuthState({
          status: "error",
          authConfigured: true,
          ...(apiError ? { errorCode: apiError.code } : {}),
          message: apiError?.message || "Unable to disconnect Microsoft account.",
        });
      }
    } finally {
      setIsBusy(false);
    }
  }, []);

  return { authState, isBusy, connect, disconnect, refresh };
}
