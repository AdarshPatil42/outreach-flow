import { FluentProvider, webLightTheme } from "@fluentui/react-components";
import { fireEvent, render, screen } from "@testing-library/react";
import { describe, expect, it, vi } from "vitest";
import { MicrosoftAuthCard } from "./MicrosoftAuthCard";

function renderCard(props: Parameters<typeof MicrosoftAuthCard>[0]) {
  return render(
    <FluentProvider theme={webLightTheme}>
      <MicrosoftAuthCard {...props} />
    </FluentProvider>
  );
}

describe("MicrosoftAuthCard", () => {
  it("renders Connect button when unauthenticated and Outlook is connected", () => {
    const onConnect = vi.fn();
    renderCard({
      authState: { status: "unauthenticated", authConfigured: true },
      isBusy: false,
      isOutlookConnected: true,
      onConnect,
      onDisconnect: vi.fn(),
      onRefresh: vi.fn(),
    });

    expect(screen.getByText("Not Connected")).toBeInTheDocument();
    const button = screen.getByRole("button", { name: /connect microsoft account/i });
    expect(button).toBeEnabled();
    fireEvent.click(button);
    expect(onConnect).toHaveBeenCalledTimes(1);
  });

  it("shows Entra ID warning when backend credentials are missing", () => {
    renderCard({
      authState: { status: "unauthenticated", authConfigured: false },
      isBusy: false,
      isOutlookConnected: true,
      onConnect: vi.fn(),
      onDisconnect: vi.fn(),
      onRefresh: vi.fn(),
    });

    expect(screen.getByText("Entra ID setup required")).toBeInTheDocument();
  });

  it("renders authenticated account and mismatch warning when emails differ", () => {
    const onDisconnect = vi.fn();
    renderCard({
      authState: {
        status: "authenticated",
        authConfigured: true,
        user: {
          id: "u1",
          displayName: "Alex Morgan",
          email: "alex.graph@contoso.com",
        },
        accountMismatch: true,
        expectedEmail: "alex.mailbox@contoso.com",
      },
      isBusy: false,
      isOutlookConnected: true,
      onConnect: vi.fn(),
      onDisconnect,
      onRefresh: vi.fn(),
    });

    expect(screen.getByText("Connected")).toBeInTheDocument();
    expect(screen.getByText("alex.graph@contoso.com")).toBeInTheDocument();
    expect(screen.getByText("Account mismatch detected")).toBeInTheDocument();

    fireEvent.click(screen.getByRole("button", { name: /disconnect account/i }));
    expect(onDisconnect).toHaveBeenCalledTimes(1);
  });

  it("renders admin consent error heading clearly", () => {
    renderCard({
      authState: {
        status: "error",
        authConfigured: true,
        errorCode: "ADMIN_CONSENT_REQUIRED",
        message: "Admin approval is required.",
      },
      isBusy: false,
      isOutlookConnected: true,
      onConnect: vi.fn(),
      onDisconnect: vi.fn(),
      onRefresh: vi.fn(),
    });

    expect(screen.getByText("Admin approval required")).toBeInTheDocument();
    expect(screen.getByText("Admin approval is required.")).toBeInTheDocument();
  });
});
