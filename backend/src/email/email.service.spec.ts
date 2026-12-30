import { Test } from "@nestjs/testing";
import { AuthService } from "../auth/auth.service";
import type { UserSession } from "../auth/interfaces/auth.interfaces";
import { EmailService } from "./email.service";
import { EMAIL_PROVIDER, type EmailProvider } from "./providers/email-provider.interface";

describe("EmailService", () => {
  it("acquires a Mail.Send token for the user and delegates to EmailProvider", async () => {
    const mockProvider: EmailProvider = {
      providerName: "microsoft-graph",
      sendEmail: jest.fn().mockResolvedValue({
        status: "accepted",
        provider: "microsoft-graph",
        statusCode: 202,
        message: "Accepted",
      }),
    };

    const mockAuthService = {
      acquireAccessTokenForUser: jest.fn().mockResolvedValue("graph-access-token"),
    };

    const moduleRef = await Test.createTestingModule({
      providers: [
        EmailService,
        { provide: EMAIL_PROVIDER, useValue: mockProvider },
        { provide: AuthService, useValue: mockAuthService },
      ],
    }).compile();

    const emailService = moduleRef.get(EmailService);
    const session = { userId: "user-123" } as UserSession;

    const result = await emailService.sendTestEmail(session, {
      to: "  prospect@example.com ",
      subject: " Hello ",
      body: "Body text",
    });

    expect(mockAuthService.acquireAccessTokenForUser).toHaveBeenCalledWith("user-123", [
      "Mail.Send",
    ]);
    expect(mockProvider.sendEmail).toHaveBeenCalledWith(
      {
        to: "prospect@example.com",
        subject: "Hello",
        body: "Body text",
        contentType: "text",
        saveToSentItems: true,
      },
      "graph-access-token"
    );
    expect(result.status).toBe("accepted");
  });
});
