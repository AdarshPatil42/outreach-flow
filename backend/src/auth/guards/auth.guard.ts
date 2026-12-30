import { CanActivate, ExecutionContext, Injectable, UnauthorizedException } from "@nestjs/common";
import type { AuthenticatedRequest } from "../../common/decorators/current-session.decorator";
import { SessionService } from "../session.service";

export const SESSION_COOKIE_NAME = "outreachflow_session";

@Injectable()
export class AuthGuard implements CanActivate {
  constructor(private readonly sessionService: SessionService) {}

  canActivate(context: ExecutionContext): boolean {
    const request = context.switchToHttp().getRequest<AuthenticatedRequest>();
    const cookies = request.cookies as Record<string, string | undefined> | undefined;
    const sessionId = cookies?.[SESSION_COOKIE_NAME];

    if (!sessionId) {
      throw new UnauthorizedException({
        code: "NOT_AUTHENTICATED",
        message: "Microsoft account is not connected. Please sign in to continue.",
      });
    }

    const session = this.sessionService.getSession(sessionId);
    if (!session) {
      throw new UnauthorizedException({
        code: "SESSION_EXPIRED",
        message: "Your OutreachFlow session has expired. Please reconnect your Microsoft account.",
      });
    }

    request.sessionId = sessionId;
    request.userSession = session;
    return true;
  }
}
