import { Injectable } from "@nestjs/common";

/**
 * Per-user in-memory MSAL serialized token cache.
 *
 * Phase 2 scope: keeps authentication state isolated per user without
 * database persistence. Cache entries are lost when the backend restarts.
 * Phase 3 will replace this backing store with encrypted SQLite/Prisma storage.
 */
@Injectable()
export class TokenCacheService {
  private readonly caches = new Map<string, string>();

  get(userId: string): string | undefined {
    return this.caches.get(userId);
  }

  set(userId: string, serializedCache: string): void {
    this.caches.set(userId, serializedCache);
  }

  delete(userId: string): void {
    this.caches.delete(userId);
  }

  has(userId: string): boolean {
    return this.caches.has(userId);
  }
}
