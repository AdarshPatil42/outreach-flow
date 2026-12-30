import {
  BadRequestException,
  ForbiddenException,
  HttpException,
  ServiceUnavailableException,
  UnauthorizedException,
} from "@nestjs/common";
import { GraphEmailProvider } from "./graph.provider";

describe("GraphEmailProvider", () => {
  let provider: GraphEmailProvider;

  beforeEach(() => {
    provider = new GraphEmailProvider();
  });

  afterEach(() => {
    jest.restoreAllMocks();
  });

  it("sends plain text email and returns accepted status on HTTP 202", async () => {
    const fetchMock = jest.fn().mockResolvedValue({
      status: 202,
      ok: true,
      headers: new Headers({ "request-id": "req-abc-123" }),
    });
    global.fetch = fetchMock as jest.Mock;

    const result = await provider.sendEmail(
      {
        to: "prospect@example.com",
        subject: "Quick Hello",
        body: "Testing Microsoft Graph sendMail.",
        contentType: "text",
        saveToSentItems: true,
      },
      "mock-token"
    );

    expect(result).toMatchObject({
      status: "accepted",
      provider: "microsoft-graph",
      statusCode: 202,
      requestId: "req-abc-123",
    });
    expect(result.message.toLowerCase()).toContain("delivery");

    const [url, init] = fetchMock.mock.calls[0] as [string, RequestInit];
    expect(url).toBe("https://graph.microsoft.com/v1.0/me/sendMail");
    const parsedBody = JSON.parse(String(init.body));
    expect(parsedBody.saveToSentItems).toBe(true);
    expect(parsedBody.message.body.contentType).toBe("Text");
    expect(parsedBody.message.toRecipients[0].emailAddress.address).toBe("prospect@example.com");
  });

  it("maps HTML contentType correctly", async () => {
    const fetchMock = jest.fn().mockResolvedValue({
      status: 202,
      ok: true,
      headers: new Headers(),
    });
    global.fetch = fetchMock as jest.Mock;

    await provider.sendEmail(
      {
        to: "prospect@example.com",
        subject: "HTML test",
        body: "<p>Hello</p>",
        contentType: "html",
      },
      "mock-token"
    );

    const parsedBody = JSON.parse(
      String((fetchMock.mock.calls[0] as [string, RequestInit])[1].body)
    );
    expect(parsedBody.message.body.contentType).toBe("HTML");
  });

  it("throws UnauthorizedException on HTTP 401", async () => {
    global.fetch = jest.fn().mockResolvedValue({
      status: 401,
      ok: false,
      headers: new Headers(),
      json: async () => ({ error: { code: "InvalidAuthenticationToken" } }),
    }) as jest.Mock;

    await expect(
      provider.sendEmail({ to: "a@b.com", subject: "s", body: "b", contentType: "text" }, "tok")
    ).rejects.toThrow(UnauthorizedException);
  });

  it("throws ForbiddenException on HTTP 403", async () => {
    global.fetch = jest.fn().mockResolvedValue({
      status: 403,
      ok: false,
      headers: new Headers(),
      json: async () => ({ error: { code: "ErrorAccessDenied" } }),
    }) as jest.Mock;

    await expect(
      provider.sendEmail({ to: "a@b.com", subject: "s", body: "b", contentType: "text" }, "tok")
    ).rejects.toThrow(ForbiddenException);
  });

  it("throws 429 HttpException with Retry-After seconds when rate limited", async () => {
    global.fetch = jest.fn().mockResolvedValue({
      status: 429,
      ok: false,
      headers: new Headers({ "retry-after": "30" }),
      json: async () => ({ error: { code: "ApplicationThrottled" } }),
    }) as jest.Mock;

    try {
      await provider.sendEmail(
        { to: "a@b.com", subject: "s", body: "b", contentType: "text" },
        "tok"
      );
      fail("Expected rate limit exception");
    } catch (error) {
      expect(error).toBeInstanceOf(HttpException);
      expect((error as HttpException).getStatus()).toBe(429);
      expect((error as HttpException).getResponse()).toMatchObject({
        code: "RATE_LIMITED",
        retryAfterSeconds: 30,
      });
    }
  });

  it("throws BadRequestException on HTTP 400", async () => {
    global.fetch = jest.fn().mockResolvedValue({
      status: 400,
      ok: false,
      headers: new Headers(),
      json: async () => ({ error: { code: "ErrorInvalidRecipients", message: "Bad recipient" } }),
    }) as jest.Mock;

    await expect(
      provider.sendEmail({ to: "a@b.com", subject: "s", body: "b", contentType: "text" }, "tok")
    ).rejects.toThrow(BadRequestException);
  });

  it("throws ServiceUnavailableException on network failure", async () => {
    global.fetch = jest.fn().mockRejectedValue(new Error("ECONNRESET")) as jest.Mock;

    await expect(
      provider.sendEmail({ to: "a@b.com", subject: "s", body: "b", contentType: "text" }, "tok")
    ).rejects.toThrow(ServiceUnavailableException);
  });
});
