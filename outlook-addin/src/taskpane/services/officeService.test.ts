import { afterEach, describe, expect, it, vi } from "vitest";
import { initializeOutlookContext } from "./officeService";

interface GlobalWithOffice {
  Office?: Partial<typeof Office>;
}

const globalRef = globalThis as unknown as GlobalWithOffice;

describe("initializeOutlookContext", () => {
  afterEach(() => {
    delete globalRef.Office;
    vi.useRealTimers();
  });

  it("returns standalone state when Office.js is unavailable", async () => {
    delete globalRef.Office;
    const result = await initializeOutlookContext();
    expect(result.status).toBe("standalone");
  });

  it("returns connected state with mailbox profile in Outlook", async () => {
    globalRef.Office = {
      HostType: {
        Outlook: "Outlook",
        Word: "Word",
      } as unknown as typeof Office.HostType,
      PlatformType: {
        OfficeOnline: "OfficeOnline",
        PC: "PC",
      } as unknown as typeof Office.PlatformType,
      onReady: vi.fn().mockResolvedValue({
        host: "Outlook",
        platform: "OfficeOnline",
      }),
      context: {
        mailbox: {
          userProfile: {
            displayName: "Taylor Reed",
            emailAddress: "taylor.reed@contoso.com",
            accountType: "office365",
          },
        },
      } as unknown as typeof Office.context,
    };

    const result = await initializeOutlookContext();
    expect(result).toEqual({
      status: "connected",
      platform: "Web",
      profile: {
        displayName: "Taylor Reed",
        emailAddress: "taylor.reed@contoso.com",
        accountType: "office365",
      },
    });
  });

  it("returns unsupported state for non-Outlook Office hosts", async () => {
    globalRef.Office = {
      HostType: {
        Outlook: "Outlook",
        Word: "Word",
      } as unknown as typeof Office.HostType,
      PlatformType: {
        PC: "PC",
      } as unknown as typeof Office.PlatformType,
      onReady: vi.fn().mockResolvedValue({
        host: "Word",
        platform: "PC",
      }),
    };

    const result = await initializeOutlookContext();
    expect(result.status).toBe("unsupported");
  });

  it("returns standalone state when Office.onReady resolves without host", async () => {
    globalRef.Office = {
      HostType: { Outlook: "Outlook" } as unknown as typeof Office.HostType,
      PlatformType: { PC: "PC" } as unknown as typeof Office.PlatformType,
      onReady: vi.fn().mockResolvedValue({
        host: null,
        platform: null,
      }),
    };

    const result = await initializeOutlookContext();
    expect(result.status).toBe("standalone");
  });

  it("returns error state when mailbox userProfile is missing", async () => {
    globalRef.Office = {
      HostType: { Outlook: "Outlook" } as unknown as typeof Office.HostType,
      PlatformType: { PC: "PC" } as unknown as typeof Office.PlatformType,
      onReady: vi.fn().mockResolvedValue({
        host: "Outlook",
        platform: "PC",
      }),
      context: {} as unknown as typeof Office.context,
    };

    const result = await initializeOutlookContext();
    expect(result.status).toBe("error");
  });

  it("returns error state when Office.onReady rejects", async () => {
    globalRef.Office = {
      onReady: vi.fn().mockRejectedValue(new Error("Office initialization failed")),
    };

    const result = await initializeOutlookContext();
    expect(result).toEqual({
      status: "error",
      message: "Office initialization failed",
    });
  });

  it("returns error state when Office.onReady times out", async () => {
    vi.useFakeTimers();
    globalRef.Office = {
      onReady: vi.fn().mockReturnValue(new Promise(() => {})),
    };

    const promise = initializeOutlookContext(100);
    await vi.advanceTimersByTimeAsync(150);
    const result = await promise;

    expect(result.status).toBe("error");
    if (result.status === "error") {
      expect(result.message).toContain("Timed out");
    }
  });
});
