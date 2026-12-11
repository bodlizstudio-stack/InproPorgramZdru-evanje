import { createHash, createHmac, randomBytes, timingSafeEqual } from "node:crypto";
import type http from "node:http";

const SESSION_COOKIE = "inpro_session";
const SESSION_TTL_MS = 12 * 60 * 60 * 1000;
const RATE_WINDOW_MS = 15 * 60 * 1000;
const MAX_FAILURES = 5;

type Attempt = { count: number; resetAt: number };

export class AccessAuth {
  private readonly accessDigest: Buffer;
  private readonly secret: Buffer;
  private readonly stateless: boolean;
  private readonly sessions = new Map<string, number>();
  private readonly revoked = new Set<string>();
  private readonly attempts = new Map<string, Attempt>();

  constructor(accessCode: string, sessionSecret: string, minimumAccessCodeLength = 16, stateless = false) {
    if (typeof accessCode !== "string" || accessCode.length < minimumAccessCodeLength) {
      throw new Error(`ACCESS_CODE mora biti dolg vsaj ${minimumAccessCodeLength} znakov.`);
    }
    if (typeof sessionSecret !== "string" || Buffer.byteLength(sessionSecret, "utf8") < 32) throw new Error("SESSION_SECRET mora vsebovati vsaj 32 bajtov.");
    this.accessDigest = createHash("sha256").update(accessCode, "utf8").digest();
    this.secret = Buffer.from(sessionSecret, "utf8");
    this.stateless = stateless;
  }

  private clientIp(req: http.IncomingMessage): string {
    return (req.socket.remoteAddress || "unknown").replace(/^::ffff:/i, "").toLowerCase();
  }

  private token(req: http.IncomingMessage): string | null {
    const values = (req.headers.cookie || "").split(";").map((part) => part.trim())
      .filter((part) => part.startsWith(SESSION_COOKIE + "="));
    if (values.length !== 1) return null;
    return values[0].slice(SESSION_COOKIE.length + 1);
  }

  private sessionId(token: string | null, now: number): string | null {
    if (!token || token.length > 256) return null;
    const parts = token.split(".");
    if (parts.length !== 2 || !/^[A-Za-z0-9_-]+$/.test(parts[0]) || !/^[A-Za-z0-9_-]+$/.test(parts[1])) return null;
    const expected = createHmac("sha256", this.secret).update(parts[0]).digest();
    const actual = Buffer.from(parts[1], "base64url");
    if (actual.length !== expected.length || !timingSafeEqual(actual, expected)) return null;
    const payload = Buffer.from(parts[0], "base64url").toString("utf8");
    const split = payload.indexOf(":");
    if (split < 1) return null;
    const expiresAt = Number(payload.slice(0, split));
    const id = payload.slice(split + 1);
    if (!Number.isSafeInteger(expiresAt) || expiresAt <= now || !/^[A-Za-z0-9_-]{40,50}$/.test(id)) return null;
    if (this.stateless) return this.revoked.has(id) ? null : id;
    return this.sessions.get(id) === expiresAt ? id : null;
  }

  hasSession(req: http.IncomingMessage, now = Date.now()): boolean {
    const id = this.sessionId(this.token(req), now);
    return id !== null;
  }

  verifyCode(code: string): boolean {
    const digest = createHash("sha256").update(code, "utf8").digest();
    return timingSafeEqual(digest, this.accessDigest);
  }

  blockedFor(ip: string, now = Date.now()): number {
    const attempt = this.attempts.get(ip);
    if (!attempt) return 0;
    if (attempt.resetAt <= now) { this.attempts.delete(ip); return 0; }
    return attempt.count >= MAX_FAILURES ? Math.ceil((attempt.resetAt - now) / 1000) : 0;
  }

  failedLogin(ip: string, now = Date.now()): number {
    let attempt = this.attempts.get(ip);
    if (!attempt || attempt.resetAt <= now) attempt = { count: 0, resetAt: now + RATE_WINDOW_MS };
    attempt.count++;
    this.attempts.delete(ip);
    this.attempts.set(ip, attempt);
    if (this.attempts.size > 5000) {
      for (const [key, value] of this.attempts) if (value.resetAt <= now) this.attempts.delete(key);
      while (this.attempts.size > 5000) this.attempts.delete(this.attempts.keys().next().value as string);
    }
    return this.blockedFor(ip, now);
  }

  clearFailures(ip: string): void {
    this.attempts.delete(ip);
  }

  createSession(now = Date.now()): string {
    for (const [id, expiry] of this.sessions) if (expiry <= now) this.sessions.delete(id);
    const id = randomBytes(32).toString("base64url");
    const expiry = now + SESSION_TTL_MS;
    this.sessions.set(id, expiry);
    const payload = Buffer.from(`${expiry}:${id}`).toString("base64url");
    const signature = createHmac("sha256", this.secret).update(payload).digest("base64url");
    return `${payload}.${signature}`;
  }

  revokeSession(req: http.IncomingMessage): void {
    const id = this.sessionId(this.token(req), Date.now());
    if (!id) return;
    this.sessions.delete(id);
    if (this.stateless) {
      this.revoked.add(id);
      if (this.revoked.size > 5000) {
        const first = this.revoked.values().next().value;
        if (first) this.revoked.delete(first);
      }
    }
  }

  cookie(token: string | null, secure: boolean): string {
    const flags = `Path=/; HttpOnly; SameSite=Lax${secure ? "; Secure" : ""}`;
    return token
      ? `${SESSION_COOKIE}=${token}; ${flags}; Max-Age=${SESSION_TTL_MS / 1000}`
      : `${SESSION_COOKIE}=; ${flags}; Max-Age=0; Expires=Thu, 01 Jan 1970 00:00:00 GMT`;
  }

  clientIpFor(req: http.IncomingMessage): string {
    return this.clientIp(req);
  }
}
