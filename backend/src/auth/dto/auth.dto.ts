import { ApiProperty, ApiPropertyOptional } from "@nestjs/swagger";
import { IsEmail, IsIn, IsNotEmpty, IsOptional, IsString } from "class-validator";

export class LoginQueryDto {
  @ApiPropertyOptional({
    description: "Active Outlook mailbox email address used for login_hint and mismatch detection",
    example: "alex@contoso.com",
  })
  @IsOptional()
  @IsEmail()
  expectedEmail?: string;

  @ApiPropertyOptional({
    description:
      "Set to 'json' to return the authorization URL instead of issuing an HTTP redirect",
    enum: ["redirect", "json"],
  })
  @IsOptional()
  @IsIn(["redirect", "json"])
  mode?: "redirect" | "json";
}

export class ExchangeSessionDto {
  @ApiProperty({
    description: "One-time opaque handoff code received from the Outlook OAuth dialog callback",
  })
  @IsString()
  @IsNotEmpty()
  handoffCode: string;
}
