import crypto from "crypto";

const IS_PROD = process.env.NODE_ENV === "production";
let warnedDevKey = false;

function getEncryptionKey(): Buffer {
  const raw = process.env.ENCRYPTION_KEY?.trim();
  if (!raw) {
    if (IS_PROD) {
      throw new Error("ENCRYPTION_KEY environment variable is required in production.");
    }
    if (!warnedDevKey) {
      warnedDevKey = true;
      console.warn(
        "[Security] ENCRYPTION_KEY not set — using a local dev key. Set a 32-byte ENCRYPTION_KEY before deploying to production."
      );
    }
    return crypto.createHash("sha256").update("syncpulse-local-dev-encryption-key").digest();
  }
  // Support 64-char hex directly or derive 32-byte key from any passphrase
  if (/^[0-9a-fA-F]{64}$/.test(raw)) {
    return Buffer.from(raw, "hex");
  }
  return crypto.createHash("sha256").update(raw).digest();
}

function getSessionSecret(): Buffer {
  const raw = process.env.SESSION_SECRET?.trim() || process.env.ENCRYPTION_KEY?.trim();
  if (!raw) {
    if (IS_PROD) {
      throw new Error("SESSION_SECRET (or ENCRYPTION_KEY) environment variable is required in production.");
    }
    return crypto.createHash("sha256").update("syncpulse-local-dev-session-secret").digest();
  }
  return crypto.createHash("sha256").update(`session:${raw}`).digest();
}

/**
 * Encrypt any JSON-serializable value with AES-256-GCM.
 * Format: v1:<iv_b64url>:<tag_b64url>:<ciphertext_b64url>
 */
export function encryptJson(value: unknown): string {
  const key = getEncryptionKey();
  const iv = crypto.randomBytes(12);
  const cipher = crypto.createCipheriv("aes-256-gcm", key, iv);
  const plaintext = Buffer.from(JSON.stringify(value), "utf8");
  const encrypted = Buffer.concat([cipher.update(plaintext), cipher.final()]);
  const tag = cipher.getAuthTag();
  return `v1:${iv.toString("base64url")}:${tag.toString("base64url")}:${encrypted.toString("base64url")}`;
}

export function decryptJson<T>(payload: string | null | undefined): T | null {
  if (!payload) return null;
  const parts = payload.split(":");
  if (parts.length !== 4 || parts[0] !== "v1") {
    throw new Error("Invalid encrypted payload format.");
  }
  const [, ivStr, tagStr, dataStr] = parts;
  const key = getEncryptionKey();
  const iv = Buffer.from(ivStr, "base64url");
  const tag = Buffer.from(tagStr, "base64url");
  const data = Buffer.from(dataStr, "base64url");

  const decipher = crypto.createDecipheriv("aes-256-gcm", key, iv);
  decipher.setAuthTag(tag);
  const decrypted = Buffer.concat([decipher.update(data), decipher.final()]);
  return JSON.parse(decrypted.toString("utf8")) as T;
}

function signPayload(payloadObj: Record<string, unknown>): string {
  const encoded = Buffer.from(JSON.stringify(payloadObj), "utf8").toString("base64url");
  const sig = crypto.createHmac("sha256", getSessionSecret()).update(encoded).digest("base64url");
  return `${encoded}.${sig}`;
}

function verifyPayload<T extends Record<string, unknown>>(token: string | null | undefined): T | null {
  if (!token) return null;
  const dotIdx = token.indexOf(".");
  if (dotIdx <= 0) return null;
  const encoded = token.slice(0, dotIdx);
  const sig = token.slice(dotIdx + 1);
  const expected = crypto.createHmac("sha256", getSessionSecret()).update(encoded).digest("base64url");

  const sigBuf = Buffer.from(sig);
  const expBuf = Buffer.from(expected);
  if (sigBuf.length !== expBuf.length || !crypto.timingSafeEqual(sigBuf, expBuf)) {
    return null;
  }

  try {
    const parsed = JSON.parse(Buffer.from(encoded, "base64url").toString("utf8")) as T;
    if (typeof parsed.exp === "number" && Date.now() > parsed.exp) {
      return null;
    }
    return parsed;
  } catch {
    return null;
  }
}

export function signSessionToken(tenantId: string, ttlDays = 30): string {
  return signPayload({
    tid: tenantId,
    iat: Date.now(),
    exp: Date.now() + ttlDays * 24 * 60 * 60 * 1000,
  });
}

export function verifySessionToken(token: string | null | undefined): { tenantId: string } | null {
  const parsed = verifyPayload<{ tid?: string; exp?: number }>(token);
  if (!parsed?.tid) return null;
  return { tenantId: parsed.tid };
}

export function signOAuthState(data: { tenantId?: string; provider: "hubspot" | "microsoft" }): string {
  return signPayload({
    ...data,
    nonce: crypto.randomBytes(8).toString("hex"),
    exp: Date.now() + 15 * 60 * 1000, // 15 minutes
  });
}

export function verifyOAuthState(
  stateToken: string | null | undefined,
  expectedProvider: "hubspot" | "microsoft"
): { tenantId?: string } | null {
  const parsed = verifyPayload<{ tenantId?: string; provider?: string; exp?: number }>(stateToken);
  if (!parsed || parsed.provider !== expectedProvider) return null;
  return { tenantId: parsed.tenantId };
}
