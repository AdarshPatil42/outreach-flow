import { FluentProvider, webLightTheme } from "@fluentui/react-components";
import { fireEvent, render, screen, waitFor } from "@testing-library/react";
import { beforeEach, describe, expect, it, vi } from "vitest";
import * as apiService from "../services/apiService";
import * as officeService from "../services/officeService";
import { App } from "./App";

function renderApp() {
  return render(
    <FluentProvider theme={webLightTheme}>
      <App />
    </FluentProvider>
  );
}

describe("App", () => {
  beforeEach(() => {
    vi.restoreAllMocks();
    vi.spyOn(apiService, "getAuthStatus").mockResolvedValue({
      authenticated: false,
      authConfigured: true,
    });
  });

  it("shows loading state while connecting to Outlook", () => {
    vi.spyOn(officeService, "initializeOutlookContext").mockReturnValue(new Promise(() => {}));

    renderApp();

    expect(screen.getByText("OutreachFlow")).toBeInTheDocument();
    expect(screen.getByText("Simplify Outreach. Automate Follow-ups.")).toBeInTheDocument();
    expect(screen.getByRole("status")).toBeInTheDocument();
    expect(screen.getByText("Connecting...")).toBeInTheDocument();
  });

  it("renders mailbox user profile when connected to Outlook", async () => {
    vi.spyOn(officeService, "initializeOutlookContext").mockResolvedValue({
      status: "connected",
      platform: "Web",
      profile: {
        displayName: "Jordan Patel",
        emailAddress: "jordan.patel@contoso.com",
        accountType: "office365",
      },
    });

    renderApp();

    await waitFor(() => {
      expect(screen.getByText("Connected to Outlook")).toBeInTheDocument();
    });

    expect(screen.getByText("Welcome, Jordan Patel")).toBeInTheDocument();
    expect(screen.getAllByText("Jordan Patel").length).toBeGreaterThanOrEqual(1);
    expect(screen.getByText("jordan.patel@contoso.com")).toBeInTheDocument();
    expect(screen.getByText("Client: Outlook (Web)")).toBeInTheDocument();
    expect(screen.getByText("Account: Microsoft 365")).toBeInTheDocument();
  });

  it("renders browser preview warning when opened outside Outlook", async () => {
    vi.spyOn(officeService, "initializeOutlookContext").mockResolvedValue({
      status: "standalone",
      message: "Office.js is not available in this browser session.",
    });

    renderApp();

    await waitFor(() => {
      expect(screen.getByText("Browser Preview")).toBeInTheDocument();
    });
    expect(screen.getByText("Opened outside Microsoft Outlook")).toBeInTheDocument();
  });

  it("renders error state and retries when Try again is clicked", async () => {
    const spy = vi
      .spyOn(officeService, "initializeOutlookContext")
      .mockResolvedValueOnce({
        status: "error",
        message: "Failed to initialize Office.js.",
      })
      .mockResolvedValueOnce({
        status: "connected",
        platform: "Windows",
        profile: {
          displayName: "Samira Rao",
          emailAddress: "samira.rao@contoso.com",
        },
      });

    renderApp();

    await waitFor(() => {
      expect(screen.getByText("Connection Error")).toBeInTheDocument();
    });
    expect(screen.getByText("Failed to initialize Office.js.")).toBeInTheDocument();

    fireEvent.click(screen.getByRole("button", { name: /try again/i }));

    await waitFor(() => {
      expect(screen.getByText("Connected to Outlook")).toBeInTheDocument();
    });
    expect(spy).toHaveBeenCalledTimes(2);
    expect(screen.getByText("samira.rao@contoso.com")).toBeInTheDocument();
  });
});
