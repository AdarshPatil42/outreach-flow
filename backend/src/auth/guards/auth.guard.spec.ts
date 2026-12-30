import { ExecutionContext, UnauthorizedException } from "@nestjs/common";
import { AuthGuard, SESSION_COOKIE_NAME } from "./auth.guard";
import { SessionService } from "../session.service";

describe("AuthGuard", () => {
  let guard: AuthGuard;
  let sessionService: SessionService;

  beforeEach(() => {
    sessionService = new SessionService();
    guard = new AuthGuard(sessionService);
  });

  function createContext(request: Record<string, unknown>): ExecutionContext {
    return {
      switchToHttp: () => ({
        getRequest: () => request,
      }),
    } as unknown as ExecutionContext;
  }

  it("throws UnauthorizedException when session cookie is missing", () => {
    expect(() => guard.canActivate(createContext({ cookies: {} }))).toThrow(UnauthorizedException);
  });

  it("throws UnauthorizedException when session is expired or unknown", () => {
    expect(() =>
      guard.canActivate(createContext({ cookies: { [SESSION_COOKIE_NAME]: "invalid" } }))
    ).toThrow(UnauthorizedException);
  });

  it("attaches userSession and allows request for valid session", () => {
    const session = sessionService.createSession({
      userId: "user-1",
      account: {
        homeAccountId: "user-1",
        environment: "login.windows.net",
        tenantId: "tenant-1",
        username: "alex@contoso.com",
        localAccountId: "local-1",
      },
      profile: {
        id: "graph-1",
        displayName: "Alex",
        email: "alex@contoso.com",
      },
      accountMismatch: false,
    });

    const req: Record<string, unknown> = {
      cookies: { [SESSION_COOKIE_NAME]: session.sessionId },
    };

    expect(guard.canActivate(createContext(req))).toBe(true);
    expect(req.userSession).toEqual(session);
    expect(req.sessionId).toBe(session.sessionId);
  });
});
