import { describe, expect, it } from "vitest";
import { formatAccountType, getConnectionStatusMeta, getUserInitials } from "./profileUtils";

describe("profileUtils", () => {
  it("computes initials from multi-word display names", () => {
    expect(getUserInitials("Alex Morgan", "alex@example.com")).toBe("AM");
    expect(getUserInitials("Maria del Carmen", "maria@example.com")).toBe("MC");
  });

  it("falls back to email prefix when display name is blank", () => {
    expect(getUserInitials("   ", "jane.doe@example.com")).toBe("JD");
    expect(getUserInitials("", "alex@example.com")).toBe("AL");
  });

  it("formats known Outlook account types", () => {
    expect(formatAccountType("office365")).toBe("Microsoft 365");
    expect(formatAccountType("outlookCom")).toBe("Outlook.com");
    expect(formatAccountType("enterprise")).toBe("Exchange Enterprise");
    expect(formatAccountType("customType")).toBe("customType");
    expect(formatAccountType(undefined)).toBeUndefined();
  });

  it("returns expected status metadata", () => {
    expect(getConnectionStatusMeta("connected")).toEqual({
      label: "Connected to Outlook",
      color: "success",
    });
    expect(getConnectionStatusMeta("loading").color).toBe("informative");
    expect(getConnectionStatusMeta("standalone").color).toBe("warning");
    expect(getConnectionStatusMeta("unsupported").color).toBe("warning");
    expect(getConnectionStatusMeta("error").color).toBe("danger");
  });
});
