import { createParamDecorator, ExecutionContext } from "@nestjs/common";
import type { Request } from "express";
import type { UserSession } from "../../auth/interfaces/auth.interfaces";

export interface AuthenticatedRequest extends Request {
  userSession?: UserSession;
  sessionId?: string;
}

export const CurrentSession = createParamDecorator(
  (_data: unknown, ctx: ExecutionContext): UserSession => {
    const request = ctx.switchToHttp().getRequest<AuthenticatedRequest>();
    if (!request.userSession) {
      throw new Error("Authenticated session missing on request context.");
    }
    return request.userSession;
  }
);
