import * as Effect from "effect/Effect";
import * as Exit from "effect/Exit";
import { useCallback, useState, type Dispatch, type SetStateAction } from "react";

import type { DesktopSetupStatus } from "@teamdust/contracts";

import { TeamdustClient } from "../rpc/client.ts";
import { runTeamdust } from "../rpc/runtime.ts";
import { failureMessage } from "./failures.ts";
import type { SetupSessionProbe } from "./setupState.ts";

const INITIAL_SESSION: SetupSessionProbe = {
  status: "idle",
  accounts: [],
  error: null,
};

/** Applies a shallow update to a nullable setup status snapshot. */
export function patchSetupStatus(
  prev: DesktopSetupStatus | null,
  patch: Partial<DesktopSetupStatus>,
): DesktopSetupStatus | null {
  return prev === null ? null : { ...prev, ...patch };
}

function triggerBackgroundSync(): void {
  const syncEffect = Effect.gen(function* () {
    const client = yield* TeamdustClient;
    return yield* client["engine.syncNow"]();
  });
  void runTeamdust(syncEffect).catch(() => undefined);
}

/** Probes signed-in Microsoft Teams accounts through the local RPC server. */
export function useSessionProbe(preview: DesktopSetupStatus | null, onProbeError?: () => void) {
  const [session, setSession] = useState<SetupSessionProbe>(INITIAL_SESSION);

  const probeSession = useCallback(() => {
    if (preview !== null) {
      setSession({ status: "ready", accounts: ["you@example.com"], error: null });
      return;
    }
    setSession((prev) => ({ ...prev, status: "checking", error: null }));
    const effect = Effect.gen(function* () {
      const client = yield* TeamdustClient;
      return yield* client["accounts.list"]();
    });
    void runTeamdust(effect)
      .then((exit) => {
        if (!Exit.isSuccess(exit)) {
          setSession({
            status: "error",
            accounts: [],
            error: failureMessage(exit.cause),
          });
          onProbeError?.();
          return;
        }
        const accounts = exit.value;
        if (accounts.length === 0) {
          setSession({ status: "empty", accounts: [], error: null });
          return;
        }
        setSession({ status: "ready", accounts: accounts.map((acc) => acc.upn), error: null });
        triggerBackgroundSync();
      })
      .catch((error: unknown) => {
        setSession({
          status: "error",
          accounts: [],
          error: error instanceof Error ? error.message : String(error),
        });
        onProbeError?.();
      });
  }, [onProbeError, preview]);

  return { session, probeSession };
}

/** Triggers macOS Keychain decryption key caching and refreshes session status. */
export function useKeychainUnlock(options: {
  readonly preview: DesktopSetupStatus | null;
  readonly setStatus: Dispatch<SetStateAction<DesktopSetupStatus | null>>;
  readonly refreshStatus: () => void;
  readonly probeSession: () => void;
}) {
  const { preview, setStatus, refreshStatus, probeSession } = options;
  const [unlocking, setUnlocking] = useState(false);
  const [unlockError, setUnlockError] = useState<string | null>(null);

  const unlockKeychain = useCallback(() => {
    if (preview !== null) {
      setStatus((prev) => patchSetupStatus(prev, { keychainCached: true }));
      probeSession();
      return;
    }
    const desktop = window.teamdustDesktop;
    if (desktop === undefined) return;
    setUnlocking(true);
    setUnlockError(null);
    void desktop
      .unlockTeamsKeychain()
      .then((result) => {
        setUnlocking(false);
        if (!result.ok) {
          setUnlockError(result.error ?? "Keychain access wasn’t granted.");
          return;
        }
        refreshStatus();
        probeSession();
      })
      .catch((error: unknown) => {
        setUnlocking(false);
        setUnlockError(error instanceof Error ? error.message : String(error));
      });
  }, [preview, probeSession, refreshStatus, setStatus]);

  return { unlocking, unlockError, unlockKeychain };
}

/** Triggers notification and microphone/camera macOS permission requests during setup. */
export function usePermissionActions(
  preview: DesktopSetupStatus | null,
  setStatus: Dispatch<SetStateAction<DesktopSetupStatus | null>>,
) {
  const [requestingMedia, setRequestingMedia] = useState<"microphone" | "camera" | null>(null);

  const allowNotifications = useCallback(() => {
    if (preview !== null) {
      setStatus((prev) =>
        prev === null
          ? null
          : { ...prev, notifications: { ...prev.notifications, app: "allowed" } },
      );
      return;
    }
    void window.teamdustDesktop?.allowNotifications().then((next) => setStatus(next));
  }, [preview, setStatus]);

  const requestMedia = useCallback(
    (kind: "microphone" | "camera") => {
      if (preview !== null) {
        setStatus((prev) => patchSetupStatus(prev, { [kind]: "granted" }));
        return;
      }
      const desktop = window.teamdustDesktop;
      if (desktop === undefined) return;
      setRequestingMedia(kind);
      void desktop
        .requestMediaAccess(kind)
        .then((next) => {
          setRequestingMedia(null);
          setStatus(next);
        })
        .catch(() => setRequestingMedia(null));
    },
    [preview, setStatus],
  );

  return { requestingMedia, allowNotifications, requestMedia };
}
