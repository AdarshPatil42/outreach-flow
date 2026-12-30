import { Inject, Injectable } from "@nestjs/common";
import { AuthService } from "../auth/auth.service";
import type { UserSession } from "../auth/interfaces/auth.interfaces";
import type { SendTestEmailDto } from "./dto/send-test-email.dto";
import {
  EMAIL_PROVIDER,
  type EmailProvider,
  type EmailSendResult,
} from "./providers/email-provider.interface";

@Injectable()
export class EmailService {
  constructor(
    @Inject(EMAIL_PROVIDER)
    private readonly emailProvider: EmailProvider,
    private readonly authService: AuthService
  ) {}

  async sendTestEmail(session: UserSession, dto: SendTestEmailDto): Promise<EmailSendResult> {
    const accessToken = await this.authService.acquireAccessTokenForUser(session.userId, [
      "Mail.Send",
    ]);

    return this.emailProvider.sendEmail(
      {
        to: dto.to.trim(),
        subject: dto.subject.trim(),
        body: dto.body,
        contentType: dto.contentType ?? "text",
        saveToSentItems: true,
      },
      accessToken
    );
  }
}
