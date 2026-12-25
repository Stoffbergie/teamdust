// @effect-diagnostics nodeBuiltinImport:off -- Adapter boundary keeping the derived Teams keys on this Mac.
import * as NodeFS from "node:fs";
import * as NodeOS from "node:os";
import * as NodePath from "node:path";

import type { DecryptionKeys } from "./tokenCrypto.ts";

const KEY_BYTES = 16;

function cachedKeyPath(): string {
  return NodePath.join(
    NodeOS.homedir(),
    "Library/Application Support/Teamdust/teams-safe-storage-key.bin",
  );
}

/**
 * Reads the keys kept on this Mac. A file from before Teams wrote `v11` lacks one, so it is
 * skipped.
 */
export function readCachedDecryptionKeys(): DecryptionKeys | null {
  const filePath = cachedKeyPath();
  if (!NodeFS.existsSync(filePath)) return null;
  const cached = NodeFS.readFileSync(filePath);
  if (cached.length !== 2 * KEY_BYTES) return null;
  return { v10: cached.subarray(0, KEY_BYTES), v11: cached.subarray(KEY_BYTES) };
}

/** Keeps the keys in a file only this user can read. */
export function writeCachedDecryptionKeys({ v10, v11 }: DecryptionKeys): void {
  const filePath = cachedKeyPath();
  NodeFS.mkdirSync(NodePath.dirname(filePath), { recursive: true });
  NodeFS.writeFileSync(filePath, Buffer.concat([v10, v11]), { mode: 0o600 });
  NodeFS.chmodSync(filePath, 0o600);
}
