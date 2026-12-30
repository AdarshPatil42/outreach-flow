import {
  Body,
  Controller,
  Get,
  HttpCode,
  HttpStatus,
  Post,
  Query,
  Req,
  Res,
  UseGuards,
} from "@nestjs/common";
import { ConfigService } from "@nestjs/config";
import {
  ApiCookieAuth,
  ApiOkResponse,
  ApiOperation,
  ApiQuery,
  ApiTags,
  ApiUnauthorizedResponse,
} from "@nestjs/swagger";
import type { Request, Response } from "express";
import {
  CurrentSession,
  type AuthenticatedRequest,
} from "../common/decorators/current-session.decorator";
import type { AppConfig } from "../config/configuration";
import { AuthService } from "./auth.service";
import { ExchangeSessionDto, LoginQueryDto } from "./dto/auth.dto";
import { AuthGuard, SESSION_COOKIE_NAME } from "./guards/auth.guard";
import type { AuthStatusResponse, UserSession } from "./interfaces/auth.interfaces";

const SESSION_COOKIE_MAX_AGE_MS = 8 * 60 * 60 * 1000;

@ApiTags("Authentication")
@Controller("auth")
export class AuthController {
  constructor(
    private readonly authService: AuthService,
    private readonly configService: ConfigService
  ) {}

  @Get("microsoft/login")
  @ApiOperation({ summary: "Initiate Microsoft OAuth 2.0 Authorization Code + PKCE login" })
  @ApiQuery({ name: "expectedEmail", required: false, type: String })
  @ApiQuery({ name: "mode", required: false, enum: ["redirect", "json"] })
  async login(@Query() query: LoginQueryDto, @Res() res: Response): Promise<void> {
    const authorizationUrl = await this.authService.createLoginUrl(query.expectedEmail);
    if (query.mode === "json") {
      res.status(HttpStatus.OK).json({ authorizationUrl });
      return;
    }
    res.redirect(HttpStatus.FOUND, authorizationUrl);
  }

  @Get("microsoft/callback")
  @ApiOperation({ summary: "Handle Microsoft OAuth callback and redirect to add-in dialog bridge" })
  async callback(
    @Query("code") code: string | undefined,
    @Query("state") state: string | undefined,
    @Query("error") error: string | undefined,
    @Query("error_description") errorDescription: string | undefined,
    @Res() res: Response
  ): Promise<void> {
    const frontendUrl =
      this.configService.get<AppConfig["frontendUrl"]>("frontendUrl") ?? "https://localhost:3000";
    const callbackPage = `${frontendUrl}/auth-callback.html`;

    try {
      const { handoffCode } = await this.authService.handleCallback({
        code,
        state,
        error,
        errorDescription,
      });

      const redirectTarget = new URL(callbackPage);
      redirectTarget.searchParams.set("handoff", handoffCode);
      res.redirect(HttpStatus.FOUND, redirectTarget.toString());
    } catch (err) {
      const redirectTarget = new URL(callbackPage);
      const { errorCode, message } = extractErrorDetails(err);
      redirectTarget.searchParams.set("error", errorCode);
      redirectTarget.searchParams.set("message", message);
      res.redirect(HttpStatus.FOUND, redirectTarget.toString());
    }
  }

  @Post("session/exchange")
  @HttpCode(HttpStatus.OK)
  @ApiOperation({
    summary: "Exchange one-time OAuth dialog handoff code for an HttpOnly session cookie",
  })
  exchangeSession(
    @Body() body: ExchangeSessionDto,
    @Res({ passthrough: true }) res: Response
  ): AuthStatusResponse {
    const session = this.authService.exchangeHandoffCode(body.handoffCode);
    const sslEnabled = this.configService.get<boolean>("sslEnabled") ?? true;

    res.cookie(SESSION_COOKIE_NAME, session.sessionId, {
      httpOnly: true,
      secure: sslEnabled,
      sameSite: sslEnabled ? "none" : "lax",
      maxAge: SESSION_COOKIE_MAX_AGE_MS,
      path: "/",
    });

    return {
      authenticated: true,
      authConfigured: true,
      user: session.profile,
      accountMismatch: session.accountMismatch,
      ...(session.expectedEmail ? { expectedEmail: session.expectedEmail } : {}),
    };
  }

  @Get("status")
  @ApiOperation({ summary: "Check Microsoft authentication status for the current session" })
  @ApiOkResponse({ description: "Current authentication status" })
  status(@Req() req: Request): AuthStatusResponse {
    const cookies = req.cookies as Record<string, string | undefined> | undefined;
    return this.authService.getAuthStatus(cookies?.[SESSION_COOKIE_NAME]);
  }

  @Get("profile")
  @UseGuards(AuthGuard)
  @ApiCookieAuth(SESSION_COOKIE_NAME)
  @ApiOperation({ summary: "Retrieve authenticated Microsoft Graph user profile" })
  @ApiUnauthorizedResponse({ description: "Not authenticated or session expired" })
  async profile(@CurrentSession() session: UserSession) {
    const userProfile = await this.authService.getAuthenticatedProfile(session);
    return {
      user: userProfile,
      accountMismatch: session.accountMismatch,
      ...(session.expectedEmail ? { expectedEmail: session.expectedEmail } : {}),
    };
  }

  @Post("logout")
  @HttpCode(HttpStatus.OK)
  @UseGuards(AuthGuard)
  @ApiCookieAuth(SESSION_COOKIE_NAME)
  @ApiOperation({ summary: "Disconnect Microsoft account and clear server-side token cache" })
  async logout(@Req() req: AuthenticatedRequest, @Res({ passthrough: true }) res: Response) {
    const sslEnabled = this.configService.get<boolean>("sslEnabled") ?? true;
    await this.authService.logout(req.sessionId);

    res.clearCookie(SESSION_COOKIE_NAME, {
      httpOnly: true,
      secure: sslEnabled,
      sameSite: sslEnabled ? "none" : "lax",
      path: "/",
    });

    return { disconnected: true };
  }
}

function extractErrorDetails(err: unknown): { errorCode: string; message: string } {
  if (err && typeof err === "object" && "getResponse" in err) {
    const response = (err as { getResponse: () => unknown }).getResponse();
    if (response && typeof response === "object") {
      const record = response as Record<string, unknown>;
      return {
        errorCode: typeof record.code === "string" ? record.code : "AUTH_CALLBACK_FAILED",
        message:
          typeof record.message === "string"
            ? record.message
            : "Microsoft authentication failed. Please try again.",
      };
    }
  }
  return {
    errorCode: "AUTH_CALLBACK_FAILED",
    message: "Microsoft authentication failed. Please try again.",
  };
}
