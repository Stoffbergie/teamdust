// @effect-diagnostics nodeBuiltinImport:off globalDate:off globalJsonInEffect:off -- Adapter boundary reading macOS Teams 2 cookies, Keychain, and Service Worker cache.
import * as NodeChildProcess from "node:child_process";
import * as NodeFS from "node:fs";
import * as NodeOS from "node:os";
import * as NodePath from "node:path";
import { DatabaseSync } from "node:sqlite";

import type { DesktopKeychainUnlockResult, DesktopTeamsDataAccess } from "@teamdust/contracts";

import { readCachedDecryptionKeys, writeCachedDecryptionKeys } from "./decryptionKeyCache.ts";
import {
  decodeJwtPayload,
  deriveDecryptionKeys,
  extractTokenOid,
  extractTokensWithKeys,
  parseCachedPresenceEntry,
  type CachedPresenceEntry,
  type CookieRow,
  type DecryptionKeys,
  type DiscoveredAccount,
  type ExtractedToken,
} from "./tokenCrypto.ts";

export { decodeJwtPayload, extractTokenOid };
export type { CachedPresenceEntry, DiscoveredAccount, ExtractedToken };

const PRESENCE_CACHE_TTL_MS = 30_000;
const TOKEN_CACHE_TTL_MS = 60_000;
const SQLITE_BUSY_TIMEOUT_MS = 5_000;
const COOKIES_SELECT_SQL = `SELECT host_key, name, encrypted_value
  FROM cookies
  WHERE (host_key LIKE '%teams%' OR host_key LIKE '%skype%')
    AND (name = 'authtoken' OR name = 'skypetoken_asm')
  ORDER BY expires_utc DESC`;

let cachedPresenceState: {
  expiresAt: number;
  entries: ReadonlyArray<CachedPresenceEntry>;
} | null = null;

let cachedTokenState: {
  readonly dbPath: string;
  readonly fingerprint: string;
  readonly cachedAtMs: number;
  readonly tokens: ReadonlyArray<ExtractedToken>;
} | null = null;

let inFlightKeyPromise: Promise<Buffer> | null = null;
let cachedKeyRejected = false;

/** Clears the in-memory Teams token cache so the next read re-parses the local Cookies store. */
export function invalidateTokenCache(): void {
  cachedTokenState = null;
}

function filterActiveTokens(tokens: ReadonlyArray<ExtractedToken>): ReadonlyArray<ExtractedToken> {
  const nowMs = Date.now();
  return tokens.filter((token) => Date.parse(token.expiresAt) > nowMs);
}

function statSidecar(filePath: string): string {
  try {
    const stats = NodeFS.statSync(filePath);
    return `${stats.mtimeMs}:${stats.size}`;
  } catch {
    return "missing";
  }
}

function readCookiesFingerprint(dbPath: string): string {
  const mainStats = NodeFS.statSync(dbPath);
  const wal = statSidecar(`${dbPath}-wal`);
  const journal = statSidecar(`${dbPath}-journal`);
  return `${mainStats.mtimeMs}:${mainStats.size}|${wal}|${journal}`;
}

function cookiesDbPath(): string {
  return NodePath.join(
    NodeOS.homedir(),
    "Library/Containers/com.microsoft.teams2/Data/Library/Application Support/Microsoft/MSTeams/EBWebView/WV2Profile_tfw/Cookies",
  );
}

function serviceWorkerCachePath(): string {
  return NodePath.join(
    NodeOS.homedir(),
    "Library/Containers/com.microsoft.teams2/Data/Library/Application Support/Microsoft/MSTeams/EBWebView/WV2Profile_tfw/Service Worker/CacheStorage",
  );
}

function rememberDecryptionKeys(keys: DecryptionKeys): void {
  writeCachedDecryptionKeys(keys);
  cachedKeyRejected = false;
}

function isDesktopSetupCompleted(): boolean {
  const setupPath = NodePath.join(
    NodeOS.homedir(),
    "Library",
    "Application Support",
    "Teamdust",
    "setup.json",
  );
  try {
    const parsed = JSON.parse(NodeFS.readFileSync(setupPath, "utf8")) as { completed?: unknown };
    return parsed.completed === true;
  } catch {
    return false;
  }
}

function shouldDeferKeychainPrompt(): boolean {
  return process.env.TEAMDUST_DESKTOP_SETUP === "1" && !isDesktopSetupCompleted();
}

function readKeychainSafeStorageKey(): Promise<Buffer> {
  return new Promise<Buffer>((resolve, reject) => {
    NodeChildProcess.execFile(
      "security",
      [
        "find-generic-password",
        "-w",
        "-s",
        "Microsoft Teams Safe Storage",
        "-a",
        "Microsoft Teams",
      ],
      { encoding: "utf8" },
      (error, stdout) => {
        if (error !== null) {
          reject(error);
          return;
        }
        resolve(Buffer.from(stdout.trimEnd(), "utf8"));
      },
    );
  });
}

function getSafeStorageKey(): Promise<Buffer> {
  if (inFlightKeyPromise !== null) return inFlightKeyPromise;
  const pending = readKeychainSafeStorageKey().finally(() => {
    if (inFlightKeyPromise === pending) {
      inFlightKeyPromise = null;
    }
  });
  inFlightKeyPromise = pending;
  return pending;
}

function errorCodeOf(error: unknown): string | null {
  if (typeof error === "object" && error !== null && "code" in error) {
    const code = (error as { code?: unknown }).code;
    return typeof code === "string" ? code : null;
  }
  return null;
}

function probeCookiesAccess(dbPath: string): DesktopTeamsDataAccess {
  if (process.platform !== "darwin") return "readable";
  try {
    const fd = NodeFS.openSync(dbPath, "r");
    NodeFS.closeSync(fd);
    return "readable";
  } catch (error) {
    const code = errorCodeOf(error);
    if (code === "ENOENT") return "teamsNotFound";
    if (code === "EPERM" || code === "EACCES") return "fullDiskAccessRequired";
    return "unreadable";
  }
}

function assertCookiesReadable(dbPath: string): void {
  const access = probeCookiesAccess(dbPath);
  if (access === "readable") return;
  if (access === "teamsNotFound") {
    throw new Error("Microsoft Teams 2 cookies database was not found on this Mac.");
  }
  if (access === "fullDiskAccessRequired") {
    throw new Error(
      "Allow Full Disk Access in System Settings so Teamdust can read Microsoft Teams.",
    );
  }
  throw new Error("Microsoft Teams 2 cookies database could not be read on this Mac.");
}

/** Reports macOS Teams Cookies readability and whether the local Keychain key is already cached. */
export function probeLocalTeamsAccess(): {
  readonly teamsData: DesktopTeamsDataAccess;
  readonly keychainCached: boolean;
} {
  if (process.platform !== "darwin") {
    return { teamsData: "readable", keychainCached: true };
  }
  return {
    teamsData: probeCookiesAccess(cookiesDbPath()),
    keychainCached: !cachedKeyRejected && readCachedDecryptionKeys() !== null,
  };
}

/** Prompts macOS Keychain for Microsoft Teams Safe Storage and caches the derived local keys. */
export async function unlockTeamsKeychain(): Promise<DesktopKeychainUnlockResult> {
  if (process.platform !== "darwin") return { ok: true, error: null };
  try {
    const safeStorageKey = await getSafeStorageKey();
    const decryptionKeys = deriveDecryptionKeys(safeStorageKey);
    rememberDecryptionKeys(decryptionKeys);
    invalidateTokenCache();
    return { ok: true, error: null };
  } catch {
    return {
      ok: false,
      error: "Keychain access wasn't granted. Click Allow or Always Allow when macOS prompts.",
    };
  }
}

function queryCookiesDb(dbPath: string, readOnly: boolean): ReadonlyArray<CookieRow> {
  const db = new DatabaseSync(dbPath, {
    ...(readOnly ? { readOnly: true } : {}),
    timeout: SQLITE_BUSY_TIMEOUT_MS,
  });
  try {
    const rows = db.prepare(COOKIES_SELECT_SQL).all() as Array<Record<string, unknown>>;
    return rows.map((row) => ({
      host_key: String(row.host_key ?? ""),
      name: String(row.name ?? ""),
      encrypted_value:
        row.encrypted_value instanceof Uint8Array
          ? new Uint8Array(row.encrypted_value)
          : new Uint8Array(),
    }));
  } finally {
    db.close();
  }
}

function copyIfExists(source: string, destination: string): void {
  try {
    NodeFS.copyFileSync(source, destination);
  } catch (error) {
    if (errorCodeOf(error) !== "ENOENT") throw error;
  }
}

function readCookieRowsViaSnapshot(dbPath: string): ReadonlyArray<CookieRow> {
  const tempDir = NodeFS.mkdtempSync(NodePath.join(NodeOS.tmpdir(), "teamdust-cookies-"));
  try {
    NodeFS.chmodSync(tempDir, 0o700);
    const snapshotDb = NodePath.join(tempDir, "Cookies");
    NodeFS.copyFileSync(dbPath, snapshotDb);
    copyIfExists(`${dbPath}-wal`, `${snapshotDb}-wal`);
    copyIfExists(`${dbPath}-journal`, `${snapshotDb}-journal`);
    return queryCookiesDb(snapshotDb, false);
  } finally {
    NodeFS.rmSync(tempDir, { recursive: true, force: true });
  }
}

function readCookieRows(dbPath: string): ReadonlyArray<CookieRow> {
  try {
    return queryCookiesDb(dbPath, true);
  } catch {
    return readCookieRowsViaSnapshot(dbPath);
  }
}

function getFreshCachedTokens(
  dbPath: string,
  fingerprint: string,
  nowMs: number,
): ReadonlyArray<ExtractedToken> | null {
  if (
    cachedTokenState === null ||
    cachedTokenState.dbPath !== dbPath ||
    cachedTokenState.fingerprint !== fingerprint ||
    nowMs - cachedTokenState.cachedAtMs >= TOKEN_CACHE_TTL_MS
  ) {
    return null;
  }
  const active = filterActiveTokens(cachedTokenState.tokens);
  return active.length > 0 && active.length === cachedTokenState.tokens.length ? active : null;
}

async function extractTeamsTokens(): Promise<ReadonlyArray<ExtractedToken>> {
  if (process.platform !== "darwin") {
    throw new Error(
      "Live Teams 2 session extraction requires macOS with Microsoft Teams 2 signed in. Use --fake mode on Linux.",
    );
  }
  const dbPath = cookiesDbPath();
  assertCookiesReadable(dbPath);
  const nowMs = Date.now();
  const fingerprint = readCookiesFingerprint(dbPath);
  const freshCached = getFreshCachedTokens(dbPath, fingerprint, nowMs);
  if (freshCached !== null) return freshCached;

  const rows = readCookieRows(dbPath);
  const cachedKeys = cachedKeyRejected ? null : readCachedDecryptionKeys();
  if (cachedKeys !== null) {
    const outcome = extractTokensWithKeys(rows, cachedKeys);
    if (outcome.tokens.length > 0 || outcome.decryptFailures === 0) {
      cachedTokenState = { dbPath, fingerprint, cachedAtMs: nowMs, tokens: outcome.tokens };
      return filterActiveTokens(outcome.tokens);
    }
    cachedKeyRejected = true;
  }
  if (shouldDeferKeychainPrompt()) {
    throw new Error("Allow macOS Keychain access in Teamdust setup to connect Microsoft Teams.");
  }
  const safeStorageKey = await getSafeStorageKey();
  const decryptionKeys = deriveDecryptionKeys(safeStorageKey);
  const outcome = extractTokensWithKeys(rows, decryptionKeys);
  rememberDecryptionKeys(decryptionKeys);
  cachedTokenState = { dbPath, fingerprint, cachedAtMs: nowMs, tokens: outcome.tokens };
  return filterActiveTokens(outcome.tokens);
}

/** Discovers signed-in Teams accounts from local authtoken cookies. */
export async function discoverTeamsAccounts(): Promise<ReadonlyArray<DiscoveredAccount>> {
  const seen = new Set<string>();
  const accounts: Array<DiscoveredAccount> = [];
  const tokens = await extractTeamsTokens();
  for (const token of tokens) {
    if (token.name !== "authtoken" || !token.tenantId) continue;
    const key = `${token.tenantId}\x1f${token.upn ?? ""}`;
    if (seen.has(key)) continue;
    seen.add(key);
    accounts.push({
      tenantId: token.tenantId,
      upn: token.upn ?? token.tenantId,
      ...(token.displayName !== undefined ? { displayName: token.displayName } : {}),
      skypeId: token.skypeId ?? "",
    });
  }
  return accounts;
}

/** Returns the freshest authtoken strictly matching the requested tenant id. */
export async function getAuthTokenForTenant(tenantId: string): Promise<ExtractedToken | null> {
  const targetTenantId = tenantId.trim();
  if (targetTenantId.length === 0) {
    throw new Error("getAuthTokenForTenant requires a non-empty tenantId.");
  }
  const tokens = await extractTeamsTokens();
  return (
    tokens.find((token) => token.name === "authtoken" && token.tenantId === targetTenantId) ?? null
  );
}

function collectFiles(dirPath: string): ReadonlyArray<string> {
  const found: Array<string> = [];
  for (const entry of NodeFS.readdirSync(dirPath, { withFileTypes: true })) {
    const entryPath = NodePath.join(dirPath, entry.name);
    if (entry.isDirectory()) {
      found.push(...collectFiles(entryPath));
    } else if (entry.isFile()) {
      found.push(entryPath);
    }
  }
  return found;
}

function loadPresenceEntriesFromDisk(): ReadonlyArray<CachedPresenceEntry> {
  const cachePath = serviceWorkerCachePath();
  if (!NodeFS.existsSync(cachePath)) return [];
  const byMri = new Map<string, CachedPresenceEntry>();
  for (const filePath of collectFiles(cachePath)) {
    try {
      const entry = parseCachedPresenceEntry(NodeFS.readFileSync(filePath));
      if (entry !== null) byMri.set(entry.mri.toLowerCase(), entry);
    } catch {}
  }
  return [...byMri.values()];
}

/** Scans the local Teams 2 Service Worker CDL cache for recently seen user presence. */
export function scanLocalTeamsPresence(
  userMris: ReadonlyArray<string>,
): ReadonlyArray<CachedPresenceEntry> {
  if (process.platform !== "darwin") return [];
  const now = Date.now();
  let entries: ReadonlyArray<CachedPresenceEntry>;
  if (cachedPresenceState !== null && cachedPresenceState.expiresAt > now) {
    entries = cachedPresenceState.entries;
  } else {
    entries = loadPresenceEntriesFromDisk();
    cachedPresenceState = { entries, expiresAt: now + PRESENCE_CACHE_TTL_MS };
  }

  if (userMris.length === 0) return entries;
  const map = new Map(entries.map((entry) => [entry.mri.toLowerCase(), entry]));
  return userMris
    .map((mri) => map.get(mri.trim().toLowerCase()))
    .filter((entry): entry is CachedPresenceEntry => entry !== undefined);
}
