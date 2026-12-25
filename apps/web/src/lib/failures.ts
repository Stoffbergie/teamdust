import * as Cause from "effect/Cause";
import * as Option from "effect/Option";

const DETERMINISTIC_SEND_ERROR_TAGS = new Set([
  "ReadOnlyModeError",
  "TenantMismatchError",
  "InvalidInputError",
  "ConversationNotFoundError",
]);

/** The plain sentence a failed request carries, without Effect's wrapping. */
export function failureMessage(cause: Cause.Cause<unknown>): string {
  const failure = Cause.squash(cause);
  return failure instanceof Error ? failure.message : String(failure);
}

export function classifySendFailure(cause: Cause.Cause<unknown>): {
  readonly deterministic: boolean;
  readonly message: string;
} {
  const errOpt = Cause.findErrorOption(cause);
  if (Option.isSome(errOpt)) {
    const err = errOpt.value;
    if (typeof err === "object" && err !== null && "_tag" in err && typeof err._tag === "string") {
      const msg =
        "message" in err && typeof err.message === "string" ? err.message : String(err._tag);
      return {
        deterministic: DETERMINISTIC_SEND_ERROR_TAGS.has(err._tag),
        message: msg,
      };
    }
    if (err instanceof Error) {
      return { deterministic: false, message: err.message };
    }
  }
  return { deterministic: false, message: Cause.pretty(cause) };
}
