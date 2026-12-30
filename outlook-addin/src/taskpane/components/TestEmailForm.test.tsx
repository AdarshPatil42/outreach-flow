import { FluentProvider, webLightTheme } from "@fluentui/react-components";
import { fireEvent, render, screen, waitFor } from "@testing-library/react";
import { beforeEach, describe, expect, it, vi } from "vitest";
import * as apiService from "../services/apiService";
import { TestEmailForm } from "./TestEmailForm";

function renderForm(defaultRecipient = "recipient@example.com") {
  return render(
    <FluentProvider theme={webLightTheme}>
      <TestEmailForm defaultRecipient={defaultRecipient} />
    </FluentProvider>
  );
}

describe("TestEmailForm", () => {
  beforeEach(() => {
    vi.restoreAllMocks();
  });

  it("submits test email and shows 202 Accepted message", async () => {
    const spy = vi.spyOn(apiService, "sendTestEmail").mockResolvedValue({
      status: "accepted",
      provider: "microsoft-graph",
      statusCode: 202,
      message: "Email accepted by Microsoft Graph for sending (202 Accepted).",
    });

    renderForm("test@contoso.com");

    fireEvent.click(screen.getByRole("button", { name: /send test email/i }));

    await waitFor(() => {
      expect(screen.getByText("Accepted by Microsoft Graph (HTTP 202)")).toBeInTheDocument();
    });
    expect(spy).toHaveBeenCalledWith(
      expect.objectContaining({
        to: "test@contoso.com",
        contentType: "text",
      })
    );
  });

  it("shows error banner when sendTestEmail fails", async () => {
    vi.spyOn(apiService, "sendTestEmail").mockRejectedValue(
      new apiService.ApiRequestError("Mail.Send denied.", "MAIL_SEND_FORBIDDEN", 403)
    );

    renderForm("test@contoso.com");

    fireEvent.click(screen.getByRole("button", { name: /send test email/i }));

    await waitFor(() => {
      expect(screen.getByText("Send failed")).toBeInTheDocument();
    });
    expect(screen.getByText("Mail.Send denied.")).toBeInTheDocument();
  });
});
