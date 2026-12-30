import { Body, Controller, HttpCode, HttpStatus, Post, UseGuards } from "@nestjs/common";
import {
  ApiAcceptedResponse,
  ApiCookieAuth,
  ApiOperation,
  ApiTags,
  ApiTooManyRequestsResponse,
  ApiUnauthorizedResponse,
} from "@nestjs/swagger";
import { AuthGuard, SESSION_COOKIE_NAME } from "../auth/guards/auth.guard";
import type { UserSession } from "../auth/interfaces/auth.interfaces";
import { CurrentSession } from "../common/decorators/current-session.decorator";
import { SendTestEmailDto } from "./dto/send-test-email.dto";
import { EmailService } from "./email.service";
import type { EmailSendResult } from "./providers/email-provider.interface";

@ApiTags("Email")
@Controller("email")
export class EmailController {
  constructor(private readonly emailService: EmailService) {}

  @Post("send-test")
  @HttpCode(HttpStatus.ACCEPTED)
  @UseGuards(AuthGuard)
  @ApiCookieAuth(SESSION_COOKIE_NAME)
  @ApiOperation({
    summary: "Send a single test email directly via Microsoft Graph API (/me/sendMail)",
  })
  @ApiAcceptedResponse({
    description:
      "Microsoft Graph accepted the email request (202 Accepted). Final delivery is not yet confirmed.",
  })
  @ApiUnauthorizedResponse({ description: "Not authenticated or session expired" })
  @ApiTooManyRequestsResponse({ description: "Microsoft Graph rate limit reached" })
  async sendTestEmail(
    @CurrentSession() session: UserSession,
    @Body() dto: SendTestEmailDto
  ): Promise<EmailSendResult> {
    return this.emailService.sendTestEmail(session, dto);
  }
}
