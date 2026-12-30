import { Injectable } from "@nestjs/common";
import { randomBytes } from "crypto";
import type {
  AuthHandoffEntry,
  PendingAuthRequest,
  UserSession,
} from "./interfaces/auth.interfaces";

const AUTH_REQUEST_TTL_MS = 10 * 60 * 1000; // 10 minutes
const HANDOFF_TTL_MS = 60 * 1000; // 60 seconds (single-use)
const SESSION_TTL_MS = 8 * 60 * 60 * 1000; // 8 hours

@Injectable()
export class SessionService {
  private readonly pendingAuthRequests = new Map<string, PendingAuthRequest>();
  private readonly handoffCodes = new Map<string, AuthHandoffEntry>();
  private readonly sessions = new Map<string, UserSession>();

  storePendingAuth(request: Omit<PendingAuthRequest, "createdAt">): void {
    this.pruneExpired();
    this.pendingAuthRequests.set(request.state, {
      ...request,
      createdAt: Date.now(),
    });
  }

  consumePendingAuth(state: string): PendingAuthRequest | undefined {
    this.pruneExpired();
    const entry = this.pendingAuthRequests.get(state);
    if (!entry) {
      return undefined;
    }
    this.pendingAuthRequests.delete(state);
    if (Date.now() - entry.createdAt > AUTH_REQUEST_TTL_MS) {
      return undefined;
    }
    return entry;
  }

  createSession(data: Omit<UserSession, "sessionId" | "createdAt" | "expiresAt">): UserSession {
    this.pruneExpired();
    const sessionId = randomBytes(32).toString("base64url");
    const session: UserSession = {
      ...data,
      sessionId,
      createdAt: new Date().toISOString(),
      expiresAt: Date.now() + SESSION_TTL_MS,
    };
    this.sessions.set(sessionId, session);
    return session;
  }

  getSession(sessionId: string | undefined): UserSession | undefined {
    if (!sessionId) {
      return undefined;
    }
    this.pruneExpired();
    const session = this.sessions.get(sessionId);
    if (!session || session.expiresAt <= Date.now()) {
      this.sessions.delete(sessionId);
      return undefined;
    }
    return session;
  }

  deleteSession(sessionId: string | undefined): UserSession | undefined {
    if (!sessionId) {
      return undefined;
    }
    const existing = this.sessions.get(sessionId);
    this.sessions.delete(sessionId);
    return existing;
  }

  createHandoffCode(sessionId: string): string {
    this.pruneExpired();
    const code = randomBytes(32).toString("base64url");
    this.handoffCodes.set(code, {
      sessionId,
      expiresAt: Date.now() + HANDOFF_TTL_MS,
    });
    return code;
  }

  consumeHandoffCode(code: string): UserSession | undefined {
    this.pruneExpired();
    const entry = this.handoffCodes.get(code);
    if (!entry) {
      return undefined;
    }
    this.handoffCodes.delete(code);
    if (entry.expiresAt <= Date.now()) {
      return undefined;
    }
    return this.getSession(entry.sessionId);
  }

  private pruneExpired(): void {
    const now = Date.now();
    for (const [state, req] of this.pendingAuthRequests.entries()) {
      if (now - req.createdAt > AUTH_REQUEST_TTL_MS) {
        this.pendingAuthRequests.delete(state);
      }
    }
    for (const [code, entry] of this.handoffCodes.entries()) {
      if (entry.expiresAt <= now) {
        this.handoffCodes.delete(code);
      }
    }
    for (const [id, session] of this.sessions.entries()) {
      if (session.expiresAt <= now) {
        this.sessions.delete(id);
      }
    }
  }
}
