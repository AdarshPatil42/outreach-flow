import {
  BadRequestException,
  ForbiddenException,
  HttpException,
  HttpStatus,
  Injectable,
  Logger,
  ServiceUnavailableException,
  UnauthorizedException,
} from "@nestjs/common";
import type { EmailProvider, EmailSendResult, SendEmailRequest } from "./email-provider.interface";

const GRAPH_SEND_MAIL_URL = "https://graph.microsoft.com/v1.0/me/sendMail";

interface GraphErrorPayload {
  error?: {
    code?: string;
    message?: string;
  };
}

@Injectable()
export class GraphEmailProvider implements EmailProvider {
  readonly providerName = "microsoft-graph";
  private readonly logger = new Logger(GraphEmailProvider.name);

  async sendEmail(request: SendEmailRequest, accessToken: string): Promise<EmailSendResult> {
    const payload = {
      message: {
        subject: request.subject,
        body: {
          contentType: request.contentType === "html" ? "HTML" : "Text",
          content: request.body,
        },
        toRecipients: [
          {
            emailAddress: {
              address: request.to,
            },
          },
        ],
      },
      saveToSentItems: request.saveToSentItems ?? true,
    };

    let response: Response;
    try {
      response = await fetch(GRAPH_SEND_MAIL_URL, {
        method: "POST",
        headers: {
          Authorization: `Bearer ${accessToken}`,
          "Content-Type": "application/json",
        },
        body: JSON.stringify(payload),
      });
    } catch {
      this.logger.warn("Network failure while calling Microsoft Graph /me/sendMail.");
      throw new ServiceUnavailableException({
        code: "GRAPH_UNAVAILABLE",
        message: "Unable to reach Microsoft Graph API. Please try again.",
      });
    }

    const requestId = response.headers.get("request-id") ?? undefined;

    if (response.status === HttpStatus.ACCEPTED) {
      return {
        status: "accepted",
        provider: this.providerName,
        statusCode: response.status,
        ...(requestId ? { requestId } : {}),
        message:
          "Email accepted by Microsoft Graph for sending (202 Accepted). Check Sent Items and the recipient inbox to confirm final delivery.",
      };
    }

    if (response.ok) {
      return {
        status: "accepted",
        provider: this.providerName,
        statusCode: response.status,
        ...(requestId ? { requestId } : {}),
        message: "Email request submitted to Microsoft Graph.",
      };
    }

    return this.handleGraphError(response, requestId);
  }

  private async handleGraphError(response: Response, requestId?: string): Promise<never> {
    let errorCode = "";
    let errorMessage = "";

    try {
      const parsed = (await response.json()) as GraphErrorPayload;
      errorCode = parsed.error?.code ?? "";
      errorMessage = parsed.error?.message ?? "";
    } catch {
      // Ignore malformed error body; map by HTTP status.
    }

    this.logger.warn(
      `Microsoft Graph /me/sendMail failed with HTTP ${response.status}` +
        (errorCode ? ` (${errorCode})` : "") +
        (requestId ? ` [request-id=${requestId}]` : "")
    );

    if (response.status === HttpStatus.UNAUTHORIZED) {
      throw new UnauthorizedException({
        code: "TOKEN_EXPIRED",
        message: "Your Microsoft access token expired or was rejected. Please reconnect.",
      });
    }

    if (response.status === HttpStatus.FORBIDDEN) {
      throw new ForbiddenException({
        code: "MAIL_SEND_FORBIDDEN",
        message:
          "Microsoft Graph denied Mail.Send access. Confirm delegated Mail.Send permission is granted and allowed by your organization.",
      });
    }

    if (response.status === HttpStatus.TOO_MANY_REQUESTS) {
      const retryAfterHeader = response.headers.get("retry-after");
      const retryAfterSeconds = retryAfterHeader ? Number(retryAfterHeader) : undefined;
      throw new HttpException(
        {
          code: "RATE_LIMITED",
          message: retryAfterSeconds
            ? `Microsoft Graph rate limit reached. Please retry after ${retryAfterSeconds} seconds.`
            : "Microsoft Graph rate limit reached. Please wait briefly and try again.",
          ...(Number.isFinite(retryAfterSeconds) ? { retryAfterSeconds } : {}),
        },
        HttpStatus.TOO_MANY_REQUESTS
      );
    }

    if (response.status >= 400 && response.status < 500) {
      throw new BadRequestException({
        code: errorCode || "INVALID_EMAIL_REQUEST",
        message: errorMessage || "Microsoft Graph rejected the email request.",
      });
    }

    throw new ServiceUnavailableException({
      code: "GRAPH_UNAVAILABLE",
      message: "Microsoft Graph is temporarily unavailable. Please try again later.",
    });
  }
}
