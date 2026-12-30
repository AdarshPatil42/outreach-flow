export const EMAIL_PROVIDER = "EMAIL_PROVIDER";

export type EmailContentType = "text" | "html";

export interface SendEmailRequest {
  readonly to: string;
  readonly subject: string;
  readonly body: string;
  readonly contentType: EmailContentType;
  readonly saveToSentItems?: boolean;
}

export interface EmailSendResult {
  readonly status: "accepted";
  readonly provider: string;
  readonly statusCode: number;
  readonly requestId?: string;
  readonly message: string;
}

export interface EmailProvider {
  readonly providerName: string;
  sendEmail(request: SendEmailRequest, accessToken: string): Promise<EmailSendResult>;
}
