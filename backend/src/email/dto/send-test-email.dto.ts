import { ApiProperty, ApiPropertyOptional } from "@nestjs/swagger";
import { IsEmail, IsIn, IsNotEmpty, IsOptional, IsString, MaxLength } from "class-validator";
import type { EmailContentType } from "../providers/email-provider.interface";

export class SendTestEmailDto {
  @ApiProperty({
    description: "Recipient email address",
    example: "recipient@example.com",
  })
  @IsEmail({}, { message: "Please enter a valid recipient email address." })
  to: string;

  @ApiProperty({
    description: "Email subject line",
    example: "OutreachFlow Phase 2 Test Email",
    maxLength: 200,
  })
  @IsString()
  @IsNotEmpty({ message: "Email subject is required." })
  @MaxLength(200)
  subject: string;

  @ApiProperty({
    description: "Plain text or HTML email body",
    example: "Hello! This is an automated test email sent via Microsoft Graph API.",
    maxLength: 20000,
  })
  @IsString()
  @IsNotEmpty({ message: "Email body is required." })
  @MaxLength(20000)
  body: string;

  @ApiPropertyOptional({
    description: "Body content format",
    enum: ["text", "html"],
    default: "text",
  })
  @IsOptional()
  @IsIn(["text", "html"])
  contentType?: EmailContentType;
}
