import { useCallback, useEffect, useState } from "react";
import { initializeOutlookContext } from "../services/officeService";
import type { OutlookConnectionState } from "../types/outlook.types";

export interface UseOutlookContextResult {
  readonly state: OutlookConnectionState;
  readonly retry: () => void;
}

export function useOutlookContext(): UseOutlookContextResult {
  const [state, setState] = useState<OutlookConnectionState>({ status: "loading" });
  const [attempt, setAttempt] = useState(0);

  useEffect(() => {
    let active = true;
    setState({ status: "loading" });

    void initializeOutlookContext().then((result) => {
      if (active) {
        setState(result);
      }
    });

    return () => {
      active = false;
    };
  }, [attempt]);

  const retry = useCallback(() => {
    setAttempt((current) => current + 1);
  }, []);

  return { state, retry };
}
