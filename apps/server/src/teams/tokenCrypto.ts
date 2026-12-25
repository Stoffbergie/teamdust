// @effect-diagnostics nodeBuiltinImport:off globalJsonInEffect:off globalDate:off -- Cryptographic and JWT helpers for local Teams 2 token decryption.
import * as NodeCrypto from "node:crypto";

export interface ExtractedToken {
  readonly host: string;
  readonly name: string;
  readonly token: string;
  readonly audience?: string;
  readonly upn?: string;
  readonly displayName?: string;
  readonly tenantId?: string;
  readonly oid?: string;
  readonly skypeId?: string;
  readonly expiresAt: string;
}

export interface DiscoveredAccount {
  readonly upn: string;
  readonly displayName?: string;
  readonly tenantId: string;
  readonly skypeId: string;
}

export interface CachedPresenceEntry {
  readonly mri: string;
  readonly availability: string;
  readonly activity: string;
}

export interface CookieRow {
  readonly host_key: string;
  readonly name: string;
  readonly encrypted_value: Uint8Array;
}

/**
 * Opens cookies by the tag they start with. Both keys come from the same Keychain password.
 * Chromium writes `v11` for an app outside the default data folder, as Teams does since December 2026.
 */
export interface DecryptionKeys {
  readonly v10: Buffer;
  readonly v11: Buffer;
}

const ENCRYPTION_TAG_LENGTH = 3;
const CDL_WORKER_PREFIX =
  "https://cdl-worker/cdl-worker-cache-manager/cdl-worker-aggregated-user-data/";
const JWT_PATTERN = "eyJ[A-Za-z0-9_-]+\\.eyJ[A-Za-z0-9_-]+\\.[A-Za-z0-9_-]+";

/** Derives the 16-byte AES-128-CBC keys used by Chromium Safe Storage on macOS. */
export function deriveDecryptionKeys(safeStorageKey: Buffer): DecryptionKeys {
  const deriveKey = (salt: string) => NodeCrypto.pbkdf2Sync(safeStorageKey, salt, 1003, 16, "sha1");
  return { v10: deriveKey("saltysalt"), v11: deriveKey("pepper") };
}

function decryptValue(encrypted: Buffer, keys: DecryptionKeys): string {
  const tag = encrypted.toString("latin1", 0, ENCRYPTION_TAG_LENGTH);
  if (tag !== "v10" && tag !== "v11") return encrypted.toString("utf8");
  const iv = Buffer.alloc(16, 0x20);
  const decipher = NodeCrypto.createDecipheriv("aes-128-cbc", keys[tag], iv);
  const encryptedBody = encrypted.subarray(ENCRYPTION_TAG_LENGTH);
  const decrypted = Buffer.concat([decipher.update(encryptedBody), decipher.final()]);
  return decrypted.toString("utf8");
}

function extractJwt(raw: string): string {
  for (const pattern of [
    `Bearer%3D(${JWT_PATTERN})`,
    `Bearer%20(${JWT_PATTERN})`,
    `(${JWT_PATTERN})`,
  ]) {
    const match = new RegExp(pattern).exec(raw);
    if (match?.[1]) return match[1];
  }
  return "";
}

/** Decodes the JSON payload segment of a JWT without verifying its signature. */
export function decodeJwtPayload(token: string): Record<string, unknown> | null {
  const payload = token.split(".")[1];
  if (!payload) return null;
  try {
    return JSON.parse(Buffer.from(payload, "base64url").toString("utf8")) as Record<
      string,
      unknown
    >;
  } catch {
    return null;
  }
}

/** Extracts the Azure AD object identifier (oid) claim from a decoded JWT payload. */
export function extractTokenOid(payload: Record<string, unknown> | null): string | undefined {
  if (payload === null) return undefined;
  const raw = payload.oid;
  if (typeof raw !== "string") return undefined;
  const trimmed = raw.trim();
  return trimmed.length > 0 ? trimmed : undefined;
}

function resolveSkypeId(
  payload: Record<string, unknown> | null,
  oid: string | undefined,
): string | undefined {
  if (typeof payload?.skypeid === "string" && payload.skypeid.length > 0) {
    return payload.skypeid;
  }
  return oid !== undefined ? `orgid:${oid}` : undefined;
}

function parseTokenFromDecrypted(
  row: CookieRow,
  decrypted: string,
  nowSeconds: number,
): ExtractedToken | null {
  const jwt = extractJwt(decrypted);
  if (jwt.length === 0) return null;
  const payload = decodeJwtPayload(jwt);
  const exp = typeof payload?.exp === "number" ? payload.exp : 0;
  if (exp < nowSeconds) return null;

  const oid = extractTokenOid(payload);
  const skypeId = resolveSkypeId(payload, oid);
  const displayName =
    typeof payload?.name === "string" && payload.name.trim().length > 0
      ? payload.name.trim()
      : undefined;

  return {
    host: row.host_key,
    name: row.name,
    token: jwt,
    ...(typeof payload?.aud === "string" ? { audience: payload.aud } : {}),
    ...(typeof payload?.upn === "string" ? { upn: payload.upn } : {}),
    ...(displayName !== undefined ? { displayName } : {}),
    ...(typeof payload?.tid === "string" ? { tenantId: payload.tid } : {}),
    ...(oid !== undefined ? { oid } : {}),
    ...(skypeId !== undefined ? { skypeId } : {}),
    expiresAt: new Date(exp * 1000).toISOString(),
  };
}

/** Decrypts cookie rows and returns active JWT tokens sorted by newest expiration first. */
export function extractTokensWithKeys(
  rows: ReadonlyArray<CookieRow>,
  keys: DecryptionKeys,
): { readonly tokens: ReadonlyArray<ExtractedToken>; readonly decryptFailures: number } {
  const nowSeconds = Math.floor(Date.now() / 1000);
  const tokens: Array<ExtractedToken> = [];
  let decryptFailures = 0;

  for (const row of rows) {
    let decrypted = "";
    try {
      decrypted = decryptValue(Buffer.from(row.encrypted_value), keys);
    } catch {
      decryptFailures += 1;
      continue;
    }
    const parsed = parseTokenFromDecrypted(row, decrypted, nowSeconds);
    if (parsed !== null) tokens.push(parsed);
  }

  tokens.sort((a, b) => b.expiresAt.localeCompare(a.expiresAt));
  return { tokens, decryptFailures };
}

function extractJsonObject(bytes: Buffer, start: number): Buffer | null {
  if (bytes[start] !== 123) return null;
  let depth = 0;
  let inString = false;
  let escaped = false;
  for (let index = start; index < bytes.length; index += 1) {
    const byte = bytes[index];
    if (inString) {
      if (escaped) {
        escaped = false;
      } else if (byte === 92) {
        escaped = true;
      } else if (byte === 34) {
        inString = false;
      }
      continue;
    }
    if (byte === 34) {
      inString = true;
    } else if (byte === 123) {
      depth += 1;
    } else if (byte === 125) {
      depth -= 1;
      if (depth === 0) return bytes.subarray(start, index + 1);
    }
  }
  return null;
}

/** Parses one cached Teams 2 Service Worker presence entry from raw cache bytes. */
export function parseCachedPresenceEntry(bytes: Buffer): CachedPresenceEntry | null {
  const markerIndex = bytes.indexOf(CDL_WORKER_PREFIX);
  if (markerIndex < 0) return null;
  const jsonStart = bytes.indexOf("{", markerIndex + CDL_WORKER_PREFIX.length);
  if (jsonStart < 0) return null;
  const jsonBytes = extractJsonObject(bytes, jsonStart);
  if (jsonBytes === null) return null;
  try {
    const envelope = JSON.parse(jsonBytes.toString("utf8")) as {
      presence?: {
        mri?: string;
        presence?: { availability?: string; activity?: string };
      };
    };
    const mri = envelope.presence?.mri?.trim();
    const availability = envelope.presence?.presence?.availability?.trim() ?? "PresenceUnknown";
    const activity = envelope.presence?.presence?.activity?.trim() ?? availability;
    if (!mri) return null;
    return { mri, availability, activity };
  } catch {
    return null;
  }
}
