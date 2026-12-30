const BACKEND_LOGIN_URL = "https://localhost:3001/api/auth/microsoft/login";

function setStatus(text: string): void {
  const el = document.getElementById("status");
  if (el) {
    el.textContent = text;
  }
}

function sendToParent(payload: Record<string, string>): void {
  const message = JSON.stringify(payload);
  if (typeof Office !== "undefined" && Office.context?.ui?.messageParent) {
    Office.context.ui.messageParent(message);
  } else {
    setStatus(payload.message || "Authentication completed. You may close this window.");
  }
}

function runCallback(): void {
  const params = new URLSearchParams(window.location.search);
  const action = params.get("action");

  if (action === "start") {
    const loginUrl = new URL(BACKEND_LOGIN_URL);
    const expectedEmail = params.get("expectedEmail");
    if (expectedEmail) {
      loginUrl.searchParams.set("expectedEmail", expectedEmail);
    }
    setStatus("Redirecting to Microsoft sign-in...");
    window.location.replace(loginUrl.toString());
    return;
  }

  const handoffCode = params.get("handoff");
  const errorCode = params.get("error");
  const message = params.get("message");

  if (handoffCode) {
    sendToParent({
      type: "auth-success",
      handoffCode,
    });
    return;
  }

  sendToParent({
    type: "auth-error",
    errorCode: errorCode || "AUTH_CALLBACK_FAILED",
    message: message || "Microsoft authentication could not be completed.",
  });
}

if (typeof Office !== "undefined" && Office.onReady) {
  Office.onReady(() => {
    runCallback();
  });
} else {
  runCallback();
}
