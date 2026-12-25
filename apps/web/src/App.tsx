import * as Clock from "effect/Clock";
import * as Effect from "effect/Effect";
import * as Exit from "effect/Exit";
import * as Schedule from "effect/Schedule";
import * as Stream from "effect/Stream";
import { useCallback, useEffect, useMemo, useRef, useState } from "react";

// @effect-diagnostics cryptoRandomUUID:off -- Browser UI generates optimistic clientMessageId UUIDs with Web Crypto.
import type {
  Account,
  ActivityItem,
  Availability,
  BookmarkedMessage,
  CalendarEvent,
  CallQualityPreset,
  CallSnapshot,
  Conversation,
  DesktopCommandLineTool,
  DesktopLaunchAtLogin,
  DesktopNotificationTarget,
  DesktopUpdateState,
  EngineStatus,
  LocalConnection,
  MeetingRsvpAction,
  Message,
  MessageMention,
  PresenceInfo,
  ReadReceiptReader,
  ScopeCounts,
  SearchResult,
  SettableAvailability,
  Team,
  ThemeMode,
  ThemeState,
  UserProfile,
} from "@teamdust/contracts";
import { canonicalUserMri } from "@teamdust/shared/avatarMri";
import { escapeHtml } from "@teamdust/shared/messageFormat";

import {
  type CallDeviceSelection,
  type CallMediaDevices,
  EMPTY_CALL_DEVICES,
  enumerateCallDevices,
  loadCallDeviceSelection,
  resolveAvailableDeviceId,
  saveCallDeviceSelection,
} from "./calling/callDevices.ts";
import {
  WebRtcCallEngine,
  type CallMediaStats,
  type RemoteMediaTrack,
} from "./calling/WebRtcCallEngine.ts";
import { ActivityPane, type ActivityOpenTarget } from "./components/ActivityPane.tsx";
import { CalendarPane } from "./components/CalendarPane.tsx";
import { CallPreJoinModal, type CallLaunchTarget } from "./components/CallPreJoinModal.tsx";
import { CallAudioSinks, CallMiniBar, CallStage } from "./components/CallStage.tsx";
import { CommandPalette, type PaletteAction } from "./components/CommandPalette.tsx";
import {
  ConversationList,
  type ChatKindFilter,
  type SavedTab,
  type SelectedConversation,
} from "./components/ConversationList.tsx";
import {
  ForwardMessageModal,
  NewChatModal,
  ShortcutsModal,
  SnoozeModal,
} from "./components/Modals.tsx";
import { NavRail, type Place } from "./components/NavRail.tsx";
import { SearchPane } from "./components/SearchPane.tsx";
import {
  ThreadPane,
  type DisplayMessage,
  type JumpToMessageRequest,
  type PendingMessageStatus,
  type SendRejection,
} from "./components/ThreadPane.tsx";
import { Button } from "./components/ui/button.tsx";
import { formatClock } from "./lib/dayWords.ts";
import {
  migrateLegacyOutboxToDrafts,
  removeInFlightPendingDraft,
  saveInFlightPendingDraft,
  useDraftConversationIds,
} from "./lib/drafts.ts";
import { classifySendFailure, failureMessage } from "./lib/failures.ts";
import { conversationCacheKey, createMessageLruCache } from "./lib/messageCache.ts";
import {
  applyConfirmedSendPreview,
  EMPTY_MESSAGE_PAGINATION,
  type MessagePaginationState,
  patchConversation,
  pruneConfirmedPendingMessages,
  resolveFirstPagePagination,
} from "./lib/optimisticState.ts";
import { SETTABLE_AVAILABILITY } from "./lib/presence.ts";
import { isInActiveMeeting, shouldDeliverDesktopNotification } from "./lib/smartNotify.ts";
import { applyThemeState } from "./lib/themeApply.ts";
import { useNowMillis } from "./lib/useNow.ts";
import { TeamdustClient } from "./rpc/client.ts";
import { runTeamdust } from "./rpc/runtime.ts";

interface PendingNavigationTarget extends Omit<DesktopNotificationTarget, "rootMessageId"> {
  readonly rootMessageId?: string | null | undefined;
}

const REALTIME_DEGRADED_GRACE_MS = 4_000;
const RECONNECT_DEBOUNCE_MS = 2_000;

function escapePlainTextToHtml(text: string): string {
  const escaped = text
    .replaceAll("&", "&amp;")
    .replaceAll("<", "&lt;")
    .replaceAll(">", "&gt;")
    .replaceAll('"', "&quot;")
    .replaceAll("'", "&#39;")
    .replaceAll("\n", "<br/>");
  return `<p>${escaped}</p>`;
}

interface PendingMessage {
  readonly clientMessageId: string;
  readonly tenantId: string;
  readonly conversationId: string;
  readonly rootMessageId: string | null;
  readonly replyToMessageId: string | null;
  readonly subject: string | null;
  readonly contentHtml: string;
  readonly plainText: string;
  readonly mentions: ReadonlyArray<MessageMention>;
  readonly quote: Message["quote"];
  readonly fromMri: string;
  readonly fromDisplayName: string;
  readonly createdAt: string;
  readonly status: PendingMessageStatus;
  readonly errorMessage: string | null;
}

function compareMessages(a: Message, b: Message): number {
  const byTime = a.createdAt.localeCompare(b.createdAt);
  return byTime !== 0 ? byTime : a.id.localeCompare(b.id);
}

function mergeConfirmedMessage(
  list: ReadonlyArray<Message>,
  incoming: Message,
): ReadonlyArray<Message> {
  const idx = list.findIndex((item) => item.id === incoming.id);
  const next =
    idx === -1 ? [...list, incoming] : list.map((item, i) => (i === idx ? incoming : item));
  return next.sort(compareMessages);
}

function pendingToDisplayMessage(pending: PendingMessage): DisplayMessage {
  return {
    id: `pending:${pending.clientMessageId}`,
    conversationId: pending.conversationId,
    tenantId: pending.tenantId,
    rootMessageId: pending.rootMessageId,
    subject: pending.subject,
    fromMri: pending.fromMri,
    fromDisplayName: pending.fromDisplayName,
    contentHtml: pending.contentHtml,
    plainText: pending.plainText,
    messageType: "RichText/Html",
    createdAt: pending.createdAt,
    editedAt: null,
    deleted: false,
    isSelf: true,
    pinned: false,
    bookmarked: false,
    reactions: [],
    attachments: [],
    cards: [],
    quote: pending.quote,
    mentions: pending.mentions,
    replyCount: 0,
    readByCount: 1,
    pendingStatus: pending.status,
    pendingError: pending.errorMessage,
    clientMessageId: pending.clientMessageId,
  };
}

function applyOptimisticReaction(
  message: Message,
  reactionKey: string,
  currentlyReacted: boolean,
  selfMri: string,
): Message {
  const existing = message.reactions.find((reaction) => reaction.key === reactionKey);
  if (currentlyReacted) {
    if (existing === undefined) return message;
    const nextUsers =
      selfMri.length > 0
        ? existing.userMris.filter((mri) => mri !== selfMri)
        : existing.userMris.slice(0, Math.max(0, existing.userMris.length - 1));
    const nextCount = Math.max(0, existing.count - 1);
    const nextReactions =
      nextCount === 0
        ? message.reactions.filter((reaction) => reaction.key !== reactionKey)
        : message.reactions.map((reaction) =>
            reaction.key === reactionKey
              ? { ...reaction, count: nextCount, userMris: nextUsers, selfReacted: false }
              : reaction,
          );
    return { ...message, reactions: nextReactions };
  }
  if (existing !== undefined) {
    const nextUsers =
      selfMri.length > 0 && !existing.userMris.includes(selfMri)
        ? [...existing.userMris, selfMri]
        : existing.userMris;
    const nextReactions = message.reactions.map((reaction) =>
      reaction.key === reactionKey
        ? { ...reaction, count: reaction.count + 1, userMris: nextUsers, selfReacted: true }
        : reaction,
    );
    return { ...message, reactions: nextReactions };
  }
  return {
    ...message,
    reactions: [
      ...message.reactions,
      {
        key: reactionKey,
        count: 1,
        userMris: selfMri.length > 0 ? [selfMri] : [],
        selfReacted: true,
      },
    ],
  };
}

function fetchAccountSlices(allActivityTenants = false) {
  return runTeamdust(
    Effect.gen(function* () {
      const rpc = yield* TeamdustClient;
      const [status, accounts] = yield* Effect.all(
        [
          rpc["engine.getStatus"](),
          rpc["accounts.list"]().pipe(Effect.orElseSucceed(() => [] as ReadonlyArray<Account>)),
        ],
        { concurrency: "unbounded" },
      );
      if (status.state === "needsTeams" || accounts.length === 0) {
        return {
          status,
          accounts,
          counts: EMPTY_COUNTS,
          conversations: [] as ReadonlyArray<Conversation>,
          teams: [] as ReadonlyArray<Team>,
          calendar: [] as ReadonlyArray<CalendarEvent>,
          activity: [] as ReadonlyArray<ActivityItem>,
          presence: [] as ReadonlyArray<PresenceInfo>,
          bookmarkedMessages: [] as ReadonlyArray<BookmarkedMessage>,
        };
      }
      const [counts, conversations, teams, calendar, activity, presence, bookmarkedMessages] =
        yield* Effect.all(
          [
            rpc["counts.get"]({}),
            rpc["conversations.list"]({}),
            rpc["teams.list"]({}),
            rpc["calendar.list"]({}),
            rpc["activity.list"](allActivityTenants ? { allTenants: true, limit: 100 } : {}),
            rpc["presence.get"]({ mris: [] }),
            rpc["messages.listBookmarked"]({}),
          ],
          { concurrency: "unbounded" },
        );
      return {
        status,
        accounts,
        counts,
        conversations,
        teams,
        calendar,
        activity,
        presence,
        bookmarkedMessages,
      };
    }),
  );
}

function isEditableElement(target: EventTarget | null): boolean {
  if (!(target instanceof HTMLElement)) return false;
  if (target.isContentEditable) return true;
  const tag = target.tagName;
  return tag === "INPUT" || tag === "TEXTAREA" || tag === "SELECT";
}

const KIND_EMPTY_TEXT: Record<ChatKindFilter, string> = {
  all: "No chats yet.",
  dm: "No direct chats.",
  group: "No group chats.",
  meeting: "No meeting chats.",
};

function conversationNoun(conversation: Conversation): string {
  return conversation.kind === "channel" ? "channel" : "chat";
}

function describeAppUpdateState(state: DesktopUpdateState | null): string | undefined {
  if (state === null) return undefined;
  switch (state.status) {
    case "downloaded":
      return state.downloadedVersion === null
        ? "Restart to install"
        : `Restart for v${state.downloadedVersion}`;
    case "downloading":
      return `Downloading ${state.progressPercent ?? 0}%`;
    case "available":
      return state.availableVersion === null
        ? "Downloading update"
        : `Downloading v${state.availableVersion}`;
    case "checking":
      return "Checking…";
    case "upToDate":
      return `Up to date (v${state.currentVersion})`;
    case "disabled":
      return state.message ?? undefined;
    case "idle":
    case "error":
      return `v${state.currentVersion}`;
  }
}

function describeLaunchAtLogin(
  state: DesktopLaunchAtLogin | null,
  error: string | null,
): string | undefined {
  if (error !== null) return error;
  if (state === null) return undefined;
  if (!state.canChange) return "Installed macOS app only";
  if (state.needsApproval) return "Approve in System Settings";
  return state.enabled ? "On" : "Off";
}

function describeCommandLineTool(
  tool: DesktopCommandLineTool | null,
  error: string | null,
): string | undefined {
  if (error !== null) return error;
  if (tool === null) return undefined;
  if (tool.path === null) return "Installed app only";
  if (tool.problem !== null) return tool.problem;
  return tool.linkedAt !== null
    ? "Linked in ~/.local/bin (ensure it is in PATH)"
    : "Link into ~/.local/bin";
}

const EMPTY_COUNTS: ScopeCounts = {
  unreadChats: 0,
  unreadChannels: 0,
  unreadActivity: 0,
  savedCount: 0,
  bookmarkedCount: 0,
  snoozedCount: 0,
  upcomingMeetingsToday: 0,
};

const MESSAGE_PAGE_SIZE = 50;

interface TypingEntry {
  readonly userMri: string;
  readonly displayName: string;
  readonly expiresAtMs: number;
}

function mergeMessages(
  existing: ReadonlyArray<Message>,
  incoming: ReadonlyArray<Message>,
): ReadonlyArray<Message> {
  if (incoming.length === 0) return existing;
  const byId = new Map<string, Message>();
  for (const item of existing) byId.set(item.id, item);
  for (const item of incoming) byId.set(item.id, item);
  return [...byId.values()].sort(compareMessages);
}

function fetchMessagesPage(options: {
  readonly tenantId: string;
  readonly conversationId: string;
  readonly rootMessageId?: string | undefined;
  readonly before?: string | undefined;
  readonly limit?: number | undefined;
}) {
  return runTeamdust(
    Effect.gen(function* () {
      const rpc = yield* TeamdustClient;
      return yield* rpc["messages.list"]({
        tenantId: options.tenantId,
        conversationId: options.conversationId,
        ...(options.rootMessageId ? { rootMessageId: options.rootMessageId } : {}),
        ...(options.before ? { before: options.before } : {}),
        limit: options.limit ?? MESSAGE_PAGE_SIZE,
      });
    }),
  );
}

function fetchCoreSnapshot() {
  return runTeamdust(
    Effect.gen(function* () {
      const rpc = yield* TeamdustClient;
      const [status, accounts, themeState, connections] = yield* Effect.all(
        [
          rpc["engine.getStatus"](),
          rpc["accounts.list"]().pipe(Effect.orElseSucceed(() => [] as ReadonlyArray<Account>)),
          rpc["themes.list"](),
          rpc["localAccess.list"](),
        ],
        { concurrency: "unbounded" },
      );
      if (status.state === "needsTeams" || accounts.length === 0) {
        return {
          status,
          accounts,
          counts: EMPTY_COUNTS,
          conversations: [] as ReadonlyArray<Conversation>,
          teams: [] as ReadonlyArray<Team>,
          calendar: [] as ReadonlyArray<CalendarEvent>,
          activity: [] as ReadonlyArray<ActivityItem>,
          presence: [] as ReadonlyArray<PresenceInfo>,
          bookmarkedMessages: [] as ReadonlyArray<BookmarkedMessage>,
          themeState,
          connections,
        };
      }
      const [counts, conversations, teams, calendar, activity, presence, bookmarkedMessages] =
        yield* Effect.all(
          [
            rpc["counts.get"]({}),
            rpc["conversations.list"]({}),
            rpc["teams.list"]({}),
            rpc["calendar.list"]({}),
            rpc["activity.list"]({}),
            rpc["presence.get"]({ mris: [] }),
            rpc["messages.listBookmarked"]({}),
          ],
          { concurrency: "unbounded" },
        );
      return {
        status,
        accounts,
        counts,
        conversations,
        teams,
        calendar,
        activity,
        presence,
        bookmarkedMessages,
        themeState,
        connections,
      };
    }),
  );
}

const CALL_CLIENT_ID =
  typeof crypto !== "undefined" && typeof crypto.randomUUID === "function"
    ? crypto.randomUUID()
    : `client-${Date.now()}`;

export function App() {
  const nowMillis = useNowMillis();
  const [status, setStatus] = useState<EngineStatus | null>(null);
  const [accounts, setAccounts] = useState<ReadonlyArray<Account>>([]);
  const [counts, setCounts] = useState<ScopeCounts | null>(null);
  const [conversations, setConversations] = useState<ReadonlyArray<Conversation>>([]);
  const [teams, setTeams] = useState<ReadonlyArray<Team>>([]);
  const [calendar, setCalendar] = useState<ReadonlyArray<CalendarEvent>>([]);
  const [activity, setActivity] = useState<ReadonlyArray<ActivityItem>>([]);
  const [presenceList, setPresenceList] = useState<ReadonlyArray<PresenceInfo>>([]);
  const [bookmarkedMessages, setBookmarkedMessages] = useState<ReadonlyArray<BookmarkedMessage>>(
    [],
  );
  const [themeState, setThemeState] = useState<ThemeState | null>(null);
  const [localConnections, setLocalConnections] = useState<ReadonlyArray<LocalConnection>>([]);
  const [appUpdate, setAppUpdate] = useState<DesktopUpdateState | null>(null);
  const [launchAtLogin, setLaunchAtLogin] = useState<DesktopLaunchAtLogin | null>(null);
  const [launchAtLoginError, setLaunchAtLoginError] = useState<string | null>(null);
  const [cliTool, setCliTool] = useState<DesktopCommandLineTool | null>(null);
  const [cliToolError, setCliToolError] = useState<string | null>(null);

  const [sidebarCollapsed, setSidebarCollapsed] = useState(false);
  const [place, setPlace] = useState<Place>("chats");
  const [kindFilter, setKindFilter] = useState<ChatKindFilter>("all");
  const [savedTab, setSavedTab] = useState<SavedTab>("chats");
  const [searchActive, setSearchActive] = useState(false);
  const [searchQuery, setSearchQuery] = useState("");
  const [searchResults, setSearchResults] = useState<ReadonlyArray<SearchResult>>([]);
  const [searching, setSearching] = useState(false);

  const [selected, setSelected] = useState<SelectedConversation | null>(null);
  const [messages, setMessages] = useState<ReadonlyArray<Message>>([]);
  const [readReceipts, setReadReceipts] = useState<ReadonlyArray<ReadReceiptReader>>([]);
  const [pendingMessagesByKey, setPendingMessagesByKey] = useState<
    Readonly<Record<string, ReadonlyArray<PendingMessage>>>
  >({});
  const [pagination, setPagination] = useState<MessagePaginationState>(EMPTY_MESSAGE_PAGINATION);
  const [loadingOlderTarget, setLoadingOlderTarget] = useState<SelectedConversation | null>(null);
  const [typingByConversation, setTypingByConversation] = useState<
    Readonly<Record<string, ReadonlyArray<TypingEntry>>>
  >({});
  const [replyTo, setReplyTo] = useState<Message | null>(null);
  const [threadRoot, setThreadRoot] = useState<Message | null>(null);
  const [threadReplies, setThreadReplies] = useState<ReadonlyArray<Message>>([]);
  const [forwardTarget, setForwardTarget] = useState<Message | null>(null);
  const [jumpRequest, setJumpRequest] = useState<JumpToMessageRequest | null>(null);
  const jumpSeqRef = useRef(0);
  const profileCacheRef = useRef<Map<string, UserProfile | null>>(new Map());
  const activeAccountRef = useRef<Account | null>(null);
  const accountsRef = useRef<ReadonlyArray<Account>>([]);

  const [paletteOpen, setPaletteOpen] = useState(false);
  const [newChatOpen, setNewChatOpen] = useState(false);
  const [snoozeOpen, setSnoozeOpen] = useState(false);
  const [shortcutsOpen, setShortcutsOpen] = useState(false);
  const [showAllActivityAccounts, setShowAllActivityAccounts] = useState(false);
  const [manualUnreadSelection, setManualUnreadSelection] = useState<SelectedConversation | null>(
    null,
  );
  const [windowFocused, setWindowFocused] = useState<boolean>(
    () => typeof document !== "undefined" && !document.hidden && document.hasFocus(),
  );
  const [error, setError] = useState<string | null>(null);
  const [realtimeDegradedReady, setRealtimeDegradedReady] = useState(false);
  const [reconnecting, setReconnecting] = useState(false);

  const [callLaunchTarget, setCallLaunchTarget] = useState<CallLaunchTarget | null>(null);
  const [callJoining, setCallJoining] = useState(false);
  const [callJoinError, setCallJoinError] = useState<string | null>(null);
  const [activeCall, setActiveCall] = useState<CallSnapshot | null>(null);
  const [callMinimized, setCallMinimized] = useState(false);
  const [localCallStream, setLocalCallStream] = useState<MediaStream | null>(null);
  const [remoteCallTracks, setRemoteCallTracks] = useState<ReadonlyArray<RemoteMediaTrack>>([]);
  const [speakingWhileMuted, setSpeakingWhileMuted] = useState(false);
  const [callChatMessages, setCallChatMessages] = useState<ReadonlyArray<Message>>([]);
  const [callDevices, setCallDevices] = useState<CallMediaDevices>(EMPTY_CALL_DEVICES);
  const [callDeviceSelection, setCallDeviceSelection] = useState<CallDeviceSelection>(() =>
    loadCallDeviceSelection(),
  );
  const [callStats, setCallStats] = useState<CallMediaStats>({
    audioCodec: null,
    videoCodec: null,
    rttMs: null,
    sendKbps: 0,
    recvKbps: 0,
    packetLossPct: null,
    resolution: null,
    iceState: "idle",
  });
  const callEngineRef = useRef<WebRtcCallEngine | null>(null);
  const activeCallRef = useRef<CallSnapshot | null>(null);
  const ownedCallIdRef = useRef<string | null>(null);
  const callTenantIdRef = useRef<string | null>(null);
  const callDeviceSelectionRef = useRef<CallDeviceSelection>(callDeviceSelection);
  const audioSwitchSeqRef = useRef(0);
  const videoSwitchSeqRef = useRef(0);
  const handleToggleCallMuteRef = useRef<() => void>(() => {});
  const handleLeaveCallRef = useRef<() => void>(() => {});
  const refreshCallChatMessagesRef = useRef<(tenantId: string, conversationId: string) => void>(
    () => {},
  );

  useEffect(() => {
    activeCallRef.current = activeCall;
  }, [activeCall]);

  useEffect(() => {
    callDeviceSelectionRef.current = callDeviceSelection;
  }, [callDeviceSelection]);

  const applyEnumeratedCallDevices = useCallback((next: CallMediaDevices) => {
    setCallDevices(next);
    setCallDeviceSelection((prev) => {
      const resolved: CallDeviceSelection = {
        audioInputId:
          next.microphones.length > 0
            ? resolveAvailableDeviceId(prev.audioInputId, next.microphones)
            : prev.audioInputId,
        audioOutputId:
          next.speakers.length > 0
            ? resolveAvailableDeviceId(prev.audioOutputId, next.speakers)
            : prev.audioOutputId,
        videoInputId:
          next.cameras.length > 0
            ? resolveAvailableDeviceId(prev.videoInputId, next.cameras)
            : prev.videoInputId,
      };
      if (
        resolved.audioInputId === prev.audioInputId &&
        resolved.audioOutputId === prev.audioOutputId &&
        resolved.videoInputId === prev.videoInputId
      ) {
        return prev;
      }
      saveCallDeviceSelection(resolved);
      return resolved;
    });
  }, []);

  const refreshCallDevices = useCallback(async () => {
    const next = await enumerateCallDevices();
    applyEnumeratedCallDevices(next);
  }, [applyEnumeratedCallDevices]);

  const handleChangeCallDevices = useCallback(
    (next: CallDeviceSelection) => {
      const prev = callDeviceSelectionRef.current;
      callDeviceSelectionRef.current = next;
      setCallDeviceSelection(next);
      saveCallDeviceSelection(next);
      const engine = callEngineRef.current;
      if (activeCallRef.current === null || engine === null) return;

      const reconcileDeviceSwitch = (params: {
        readonly key: "audioInputId" | "videoInputId";
        readonly seqRef: { current: number };
        readonly switchPromise: Promise<{
          readonly ok: boolean;
          readonly activeDeviceId: string | null;
        }>;
        readonly requestedId: string | null;
        readonly previousId: string | null;
      }) => {
        const { key, seqRef, switchPromise, requestedId, previousId } = params;
        const seq = ++seqRef.current;
        void switchPromise.then((result) => {
          if (seq !== seqRef.current) return;
          const resolvedId = result.ok ? result.activeDeviceId : previousId;
          if (resolvedId === requestedId) return;
          const current = callDeviceSelectionRef.current;
          if (current[key] === requestedId) {
            const corrected = { ...current, [key]: resolvedId };
            callDeviceSelectionRef.current = corrected;
            saveCallDeviceSelection(corrected);
            setCallDeviceSelection(corrected);
          }
          void refreshCallDevices();
        });
      };

      if (next.audioInputId !== prev.audioInputId) {
        reconcileDeviceSwitch({
          key: "audioInputId",
          seqRef: audioSwitchSeqRef,
          switchPromise: engine.switchAudioInput(next.audioInputId ?? undefined),
          requestedId: next.audioInputId,
          previousId: prev.audioInputId,
        });
      }
      if (next.videoInputId !== prev.videoInputId) {
        reconcileDeviceSwitch({
          key: "videoInputId",
          seqRef: videoSwitchSeqRef,
          switchPromise: engine.switchVideoInput(next.videoInputId ?? undefined),
          requestedId: next.videoInputId,
          previousId: prev.videoInputId,
        });
      }
    },
    [refreshCallDevices],
  );

  useEffect(() => {
    if (callLaunchTarget === null && activeCall === null) return;
    let cancelled = false;
    const syncDevices = () => {
      void enumerateCallDevices().then((next) => {
        if (!cancelled) applyEnumeratedCallDevices(next);
      });
    };
    syncDevices();
    if (typeof navigator === "undefined" || !navigator.mediaDevices?.addEventListener) {
      return () => {
        cancelled = true;
      };
    }
    navigator.mediaDevices.addEventListener("devicechange", syncDevices);
    return () => {
      cancelled = true;
      navigator.mediaDevices.removeEventListener("devicechange", syncDevices);
    };
  }, [activeCall, applyEnumeratedCallDevices, callLaunchTarget]);

  const getCallEngine = useCallback((): WebRtcCallEngine => {
    if (callEngineRef.current !== null) return callEngineRef.current;
    const engine = new WebRtcCallEngine({
      onLocalStreamChange: (stream) => setLocalCallStream(stream),
      onRemoteTracksChange: (tracks) => setRemoteCallTracks(tracks),
      onStatsChange: (stats) => setCallStats(stats),
      onSpeakingWhileMutedChange: (speaking) => setSpeakingWhileMuted(speaking),
      onAudioInputFallback: () => {
        setCallDeviceSelection((prev) => {
          if (prev.audioInputId === null) return prev;
          const next = { ...prev, audioInputId: null };
          saveCallDeviceSelection(next);
          return next;
        });
        void refreshCallDevices();
      },
      onVideoInputFallback: () => {
        setCallDeviceSelection((prev) => {
          if (prev.videoInputId === null) return prev;
          const next = { ...prev, videoInputId: null };
          saveCallDeviceSelection(next);
          return next;
        });
        void refreshCallDevices();
      },
      onHardwareMuteToggle: () => {
        handleToggleCallMuteRef.current();
      },
      onScreenShareStopped: () => {
        const current = activeCallRef.current;
        if (current === null) return;
        void runTeamdust(
          Effect.gen(function* () {
            const rpc = yield* TeamdustClient;
            yield* rpc["calls.updateLocalState"]({
              callId: current.callId,
              screenSharing: false,
            });
          }),
        );
      },
      onRenegotiationOffer: async (sdpOffer, audioOnly) => {
        const current = activeCallRef.current;
        if (current === null) return false;
        const exit = await runTeamdust(
          Effect.gen(function* () {
            const rpc = yield* TeamdustClient;
            return yield* rpc["calls.sendRenegotiationOffer"]({
              callId: current.callId,
              sdpOffer,
              audioOnly,
            });
          }),
        );
        return Exit.isSuccess(exit);
      },
    });
    callEngineRef.current = engine;
    return engine;
  }, [refreshCallDevices]);

  useEffect(() => {
    const onBeforeUnload = () => {
      callEngineRef.current?.dispose();
    };
    window.addEventListener("beforeunload", onBeforeUnload);
    return () => {
      window.removeEventListener("beforeunload", onBeforeUnload);
      callEngineRef.current?.dispose();
      callEngineRef.current = null;
    };
  }, []);

  useEffect(() => {
    if (callLaunchTarget === null || activeCallRef.current !== null) return;
    const activeTenantId = status?.activeTenantId ?? undefined;
    void runTeamdust(
      Effect.gen(function* () {
        const rpc = yield* TeamdustClient;
        return yield* rpc["calls.prepareMedia"](activeTenantId ? { tenantId: activeTenantId } : {});
      }),
    );
  }, [callLaunchTarget, status?.activeTenantId]);

  useEffect(() => {
    const desktop = window.teamdustDesktop;
    if (!desktop) return;
    let nextMeeting: {
      readonly title: string;
      readonly joinUrl: string;
      readonly startsInMinutes: number;
    } | null = null;
    if (activeCall === null) {
      let bestStartMs = Number.POSITIVE_INFINITY;
      for (const event of calendar) {
        if (!event.joinUrl || event.responseStatus === "declined") continue;
        const startMs = Date.parse(event.startAt);
        const endMs = Date.parse(event.endAt);
        if (!Number.isFinite(startMs)) continue;
        const minutesUntil = Math.round((startMs - nowMillis) / 60_000);
        const ongoing = Number.isFinite(endMs) && nowMillis >= startMs && nowMillis <= endMs;
        if ((minutesUntil <= 15 && minutesUntil >= -5) || ongoing) {
          if (startMs < bestStartMs) {
            bestStartMs = startMs;
            nextMeeting = {
              title: event.subject,
              joinUrl: event.joinUrl,
              startsInMinutes: Math.max(0, minutesUntil),
            };
          }
        }
      }
    }
    desktop.syncCallTrayState({
      activeCall:
        activeCall !== null
          ? { title: activeCall.title, muted: activeCall.muted, phase: activeCall.phase }
          : null,
      nextMeeting,
    });
  }, [activeCall, calendar, nowMillis]);

  useEffect(() => {
    const desktop = window.teamdustDesktop;
    if (!desktop) return;
    return desktop.onCallTrayAction((action) => {
      if (action.kind === "toggleMute") {
        handleToggleCallMuteRef.current();
      } else if (action.kind === "expandCall") {
        setCallMinimized(false);
      } else if (action.kind === "leaveCall") {
        handleLeaveCallRef.current();
      } else if (action.kind === "joinMeeting") {
        if (activeCallRef.current !== null) return;
        setCallJoinError(null);
        setCallLaunchTarget({
          kind: "meeting",
          title: action.title,
          joinUrl: action.joinUrl,
        });
      }
    });
  }, []);

  useEffect(() => {
    const controller = new AbortController();
    void runTeamdust(
      Effect.gen(function* () {
        const rpc = yield* TeamdustClient;
        yield* Stream.runForEach(rpc["calls.subscribe"]({ clientId: CALL_CLIENT_ID }), (event) =>
          Effect.sync(() => {
            if (event._tag === "StateChanged") {
              if (event.snapshot === null) {
                if (ownedCallIdRef.current !== null || activeCallRef.current !== null) {
                  ownedCallIdRef.current = null;
                  callTenantIdRef.current = null;
                  setActiveCall(null);
                  setCallChatMessages([]);
                  callEngineRef.current?.dispose();
                  setCallMinimized(false);
                }
                return;
              }
              if (event.snapshot.ownerClientId !== CALL_CLIENT_ID) {
                return;
              }
              ownedCallIdRef.current = event.snapshot.callId;
              setActiveCall(event.snapshot);
            } else if (event._tag === "RemoteAnswer") {
              if (ownedCallIdRef.current !== event.callId) return;
              void getCallEngine()
                .applyRemoteAnswer(event.sdp)
                .catch(() => {});
            } else if (event._tag === "RemoteOffer") {
              if (ownedCallIdRef.current !== event.callId) return;
              void getCallEngine()
                .handleRemoteOffer(event.sdp)
                .then((sdpAnswer) => {
                  if (sdpAnswer.length === 0) return;
                  return runTeamdust(
                    Effect.gen(function* () {
                      const client = yield* TeamdustClient;
                      yield* client["calls.sendRenegotiationAnswer"]({
                        callId: event.callId,
                        sdpAnswer,
                        mediaAnswerUrl: event.mediaAnswerUrl,
                        mediaLegId: event.mediaLegId,
                      });
                    }),
                  );
                })
                .catch(() => {});
            } else if (event._tag === "CallEnded") {
              if (ownedCallIdRef.current !== event.callId) return;
              ownedCallIdRef.current = null;
              callTenantIdRef.current = null;
              callEngineRef.current?.dispose();
              setActiveCall(null);
              setCallChatMessages([]);
              setCallMinimized(false);
            }
          }),
        );
      }),
      { signal: controller.signal },
    );
    return () => {
      controller.abort();
    };
  }, []);

  const handleConfirmJoinCall = useCallback(
    async (options: {
      readonly audioOnly: boolean;
      readonly qualityPreset: CallQualityPreset;
      readonly initialMuted: boolean;
    }) => {
      const target = callLaunchTarget;
      if (target === null || callJoining) return;
      if (activeCallRef.current !== null) {
        setCallJoinError("Already in an active call. Leave the current call first.");
        return;
      }
      setCallJoining(true);
      setCallJoinError(null);
      const activeTenantId = status?.activeTenantId ?? undefined;
      try {
        const prepResult = await runTeamdust(
          Effect.gen(function* () {
            const rpc = yield* TeamdustClient;
            return yield* rpc["calls.prepareMedia"](
              activeTenantId ? { tenantId: activeTenantId } : {},
            );
          }),
        );
        if (Exit.isFailure(prepResult)) {
          setCallJoinError(failureMessage(prepResult.cause));
          return;
        }
        if (activeCallRef.current !== null) {
          setCallJoinError("Already in an active call. Leave the current call first.");
          return;
        }
        const selectedDevices = callDeviceSelectionRef.current;
        const engine = getCallEngine();
        const sdpOffer = await engine.createOfferSession({
          iceServers: prepResult.value.iceServers,
          audioOnly: options.audioOnly,
          qualityPreset: options.qualityPreset,
          initialMuted: options.initialMuted,
          ...(selectedDevices.audioInputId ? { audioDeviceId: selectedDevices.audioInputId } : {}),
          ...(selectedDevices.videoInputId ? { videoDeviceId: selectedDevices.videoInputId } : {}),
        });
        const joinResult = await runTeamdust(
          Effect.gen(function* () {
            const rpc = yield* TeamdustClient;
            if (target.kind === "meeting" && target.joinUrl) {
              return yield* rpc["calls.joinMeeting"]({
                ...(activeTenantId ? { tenantId: activeTenantId } : {}),
                clientId: CALL_CLIENT_ID,
                joinUrl: target.joinUrl,
                title: target.title,
                ...(target.conversationId ? { conversationId: target.conversationId } : {}),
                sdpOffer,
                audioOnly: options.audioOnly,
                qualityPreset: options.qualityPreset,
                initialMuted: options.initialMuted,
              });
            }
            return yield* rpc["calls.startOneToOne"]({
              ...(activeTenantId ? { tenantId: activeTenantId } : {}),
              clientId: CALL_CLIENT_ID,
              peerMri: target.peerMri ?? "",
              peerDisplayName: target.peerDisplayName ?? target.title,
              ...(target.conversationId ? { conversationId: target.conversationId } : {}),
              sdpOffer,
              audioOnly: options.audioOnly,
              qualityPreset: options.qualityPreset,
              initialMuted: options.initialMuted,
            });
          }),
        );
        if (Exit.isFailure(joinResult)) {
          engine.dispose();
          setCallJoinError(failureMessage(joinResult.cause));
          return;
        }
        ownedCallIdRef.current = joinResult.value.callId;
        callTenantIdRef.current = activeTenantId ?? activeAccountRef.current?.tenantId ?? null;
        setActiveCall(joinResult.value);
        setCallMinimized(false);
        setCallLaunchTarget(null);
      } catch (err) {
        callEngineRef.current?.dispose();
        setCallJoinError(err instanceof Error ? err.message : String(err));
      } finally {
        setCallJoining(false);
      }
    },
    [callJoining, callLaunchTarget, getCallEngine, status?.activeTenantId],
  );

  const handleSetCallMuted = useCallback((nextMuted: boolean) => {
    const current = activeCallRef.current;
    if (current === null) return;
    callEngineRef.current?.setMuted(nextMuted);
    void runTeamdust(
      Effect.gen(function* () {
        const rpc = yield* TeamdustClient;
        yield* rpc["calls.updateLocalState"]({ callId: current.callId, muted: nextMuted });
      }),
    );
  }, []);

  const handleToggleCallMute = useCallback(() => {
    const current = activeCallRef.current;
    if (current === null) return;
    handleSetCallMuted(!current.muted);
  }, [handleSetCallMuted]);

  const handleToggleCallCamera = useCallback(() => {
    const current = activeCallRef.current;
    if (current === null) return;
    const nextCamera = !current.cameraOn;
    void getCallEngine()
      .setCameraEnabled(nextCamera)
      .then((actual) =>
        runTeamdust(
          Effect.gen(function* () {
            const rpc = yield* TeamdustClient;
            yield* rpc["calls.updateLocalState"]({
              callId: current.callId,
              cameraOn: actual,
              ...(actual ? { audioOnly: false } : {}),
            });
          }),
        ),
      );
  }, [getCallEngine]);

  const handleToggleCallScreenShare = useCallback(() => {
    const current = activeCallRef.current;
    if (current === null) return;
    const nextShare = !current.screenSharing;
    void getCallEngine()
      .setScreenShareEnabled(nextShare)
      .then((actual) =>
        runTeamdust(
          Effect.gen(function* () {
            const rpc = yield* TeamdustClient;
            yield* rpc["calls.updateLocalState"]({
              callId: current.callId,
              screenSharing: actual,
            });
          }),
        ),
      );
  }, [getCallEngine]);

  const handleSelectCallPreset = useCallback(
    (preset: CallQualityPreset) => {
      const current = activeCallRef.current;
      if (current === null) return;
      void getCallEngine()
        .applyQualityParameters(preset)
        .then((cameraActive) =>
          runTeamdust(
            Effect.gen(function* () {
              const rpc = yield* TeamdustClient;
              yield* rpc["calls.updateLocalState"]({
                callId: current.callId,
                qualityPreset: preset,
                audioOnly: preset === "audio",
                cameraOn: cameraActive,
              });
            }),
          ),
        );
    },
    [getCallEngine],
  );

  const handleLeaveCall = useCallback(() => {
    const current = activeCallRef.current;
    ownedCallIdRef.current = null;
    callTenantIdRef.current = null;
    callEngineRef.current?.dispose();
    setActiveCall(null);
    setCallChatMessages([]);
    setCallMinimized(false);
    if (current === null) return;
    void runTeamdust(
      Effect.gen(function* () {
        const rpc = yield* TeamdustClient;
        yield* rpc["calls.leave"]({ callId: current.callId });
      }),
    );
  }, []);

  useEffect(() => {
    handleToggleCallMuteRef.current = handleToggleCallMute;
    handleLeaveCallRef.current = handleLeaveCall;
  }, [handleLeaveCall, handleToggleCallMute]);

  const selectedRef = useRef<SelectedConversation | null>(null);
  const activeTenantIdRef = useRef<string | null>(null);
  const showAllActivityAccountsRef = useRef(false);
  const activityScopeEpochRef = useRef(0);
  const pendingNotificationTargetRef = useRef<PendingNavigationTarget | null>(null);
  const outOfListConversationRef = useRef<Conversation | null>(null);
  const navigationSeqRef = useRef(0);
  const threadRootRef = useRef<Message | null>(null);
  const conversationsRef = useRef<ReadonlyArray<Conversation>>([]);
  const calendarRef = useRef<ReadonlyArray<CalendarEvent>>([]);
  const statusRef = useRef<EngineStatus | null>(null);
  const selfAvailabilityRef = useRef<Availability>("Available");
  const bookmarkedMessagesRef = useRef<ReadonlyArray<BookmarkedMessage>>([]);
  const accountEpochRef = useRef(0);
  const paginationRef = useRef(pagination);
  const loadingOlderRef = useRef(false);
  const messagesLoadSeqRef = useRef(0);
  const notifiedMessageIdsRef = useRef<Set<string>>(new Set());
  const lastTypingSentAtRef = useRef<Map<string, number>>(new Map());
  const reconnectTimerRef = useRef<number | null>(null);
  const pendingMessagesRef = useRef<Readonly<Record<string, ReadonlyArray<PendingMessage>>>>({});
  const messageCacheRef = useRef(createMessageLruCache(50));
  const readReceiptsCacheRef = useRef<Map<string, ReadonlyArray<ReadReceiptReader>>>(new Map());
  const prefetchInFlightRef = useRef(new Set<string>());
  const accountRefreshInFlightRef = useRef(false);
  const accountRefreshPendingRef = useRef(false);
  const refreshSeqRef = useRef(0);
  const latestAppliedSeqRef = useRef(0);

  const hasMoreMessages =
    selected !== null &&
    pagination.tenantId === selected.tenantId &&
    pagination.conversationId === selected.conversationId &&
    pagination.hasMore;
  const loadingOlderMessages =
    selected !== null &&
    loadingOlderTarget !== null &&
    loadingOlderTarget.tenantId === selected.tenantId &&
    loadingOlderTarget.conversationId === selected.conversationId;

  const refreshDesktopSettings = useCallback(() => {
    const desktop = window.teamdustDesktop;
    if (desktop === undefined) return;
    void desktop
      .getLaunchAtLogin()
      .then((next) => {
        if (next) {
          setLaunchAtLogin(next);
          setLaunchAtLoginError(null);
        }
      })
      .catch(() => undefined);
    void desktop
      .getCommandLineTool()
      .then((next) => {
        if (next) {
          setCliTool(next);
          setCliToolError(null);
        }
      })
      .catch(() => undefined);
  }, []);

  useEffect(() => {
    const desktop = window.teamdustDesktop;
    if (desktop === undefined) return;
    let active = true;
    const stop = desktop.onAppUpdateState((next) => {
      if (active) setAppUpdate(next);
    });
    void desktop
      .getAppUpdateState()
      .then((next) => {
        if (active && next) setAppUpdate(next);
      })
      .catch(() => undefined);
    refreshDesktopSettings();
    const onFocus = () => refreshDesktopSettings();
    window.addEventListener("focus", onFocus);
    return () => {
      active = false;
      window.removeEventListener("focus", onFocus);
      stop();
    };
  }, [refreshDesktopSettings]);

  useEffect(() => {
    if (paletteOpen) {
      refreshDesktopSettings();
    }
  }, [paletteOpen, refreshDesktopSettings]);

  useEffect(() => {
    selectedRef.current = selected;
  }, [selected]);

  useEffect(() => {
    threadRootRef.current = threadRoot;
  }, [threadRoot]);

  useEffect(() => {
    conversationsRef.current = conversations;
  }, [conversations]);

  useEffect(() => {
    calendarRef.current = calendar;
  }, [calendar]);

  useEffect(() => {
    statusRef.current = status;
  }, [status]);

  useEffect(() => {
    paginationRef.current = pagination;
  }, [pagination]);

  useEffect(() => {
    bookmarkedMessagesRef.current = bookmarkedMessages;
  }, [bookmarkedMessages]);

  useEffect(() => {
    pendingMessagesRef.current = pendingMessagesByKey;
  }, [pendingMessagesByKey]);

  const syncActiveTenant = useCallback((nextTenantId: string | null) => {
    if (activeTenantIdRef.current !== nextTenantId) {
      activeTenantIdRef.current = nextTenantId;
      accountEpochRef.current += 1;
    }
  }, []);

  const applySelectionWithCache = useCallback(
    (next: SelectedConversation, options?: { readonly supersedesPendingNavigation?: boolean }) => {
      if (options?.supersedesPendingNavigation !== false) {
        navigationSeqRef.current += 1;
      }
      const current = selectedRef.current;
      if (
        current !== null &&
        current.tenantId === next.tenantId &&
        current.conversationId === next.conversationId
      ) {
        return;
      }
      const key = conversationCacheKey(next.tenantId, next.conversationId);
      const cached = messageCacheRef.current.get(key);
      const cachedReceipts = readReceiptsCacheRef.current.get(key);
      selectedRef.current = next;
      threadRootRef.current = null;
      loadingOlderRef.current = false;
      setSelected(next);
      setMessages(cached ?? []);
      setReadReceipts(cachedReceipts ?? []);
      paginationRef.current = EMPTY_MESSAGE_PAGINATION;
      setPagination(EMPTY_MESSAGE_PAGINATION);
      setLoadingOlderTarget(null);
      setReplyTo(null);
      setThreadRoot(null);
      setThreadReplies([]);
    },
    [],
  );

  const refreshCallChatMessages = useCallback(async (tenantId: string, conversationId: string) => {
    const key = conversationCacheKey(tenantId, conversationId);
    const cached = messageCacheRef.current.get(key);
    if (cached !== undefined && activeCallRef.current?.conversationId === conversationId) {
      setCallChatMessages(cached);
    }
    const result = await fetchMessagesPage({
      tenantId,
      conversationId,
      limit: MESSAGE_PAGE_SIZE,
    });
    if (Exit.isSuccess(result)) {
      messageCacheRef.current.set(key, result.value.messages);
      if (activeCallRef.current?.conversationId === conversationId) {
        setCallChatMessages(result.value.messages);
      }
    }
  }, []);

  useEffect(() => {
    refreshCallChatMessagesRef.current = (tenantId, conversationId) => {
      void refreshCallChatMessages(tenantId, conversationId);
    };
  }, [refreshCallChatMessages]);

  const handleOpenCallChatDrawer = useCallback(() => {
    const call = activeCallRef.current;
    const tenantId =
      callTenantIdRef.current ??
      activeTenantIdRef.current ??
      activeAccountRef.current?.tenantId ??
      null;
    if (call === null || call.conversationId === null || tenantId === null) return;
    void refreshCallChatMessages(tenantId, call.conversationId);
  }, [refreshCallChatMessages]);

  const mergeOutOfListConversation = useCallback(
    (nextConversations: ReadonlyArray<Conversation>): ReadonlyArray<Conversation> => {
      const pinned = outOfListConversationRef.current;
      if (pinned === null) return nextConversations;
      const current = selectedRef.current;
      const stillSelected =
        current !== null &&
        current.tenantId === pinned.tenantId &&
        current.conversationId === pinned.id;
      if (!stillSelected) {
        outOfListConversationRef.current = null;
        return nextConversations;
      }
      if (nextConversations.some((c) => c.tenantId === pinned.tenantId && c.id === pinned.id)) {
        outOfListConversationRef.current = null;
        return nextConversations;
      }
      const latest =
        conversationsRef.current.find(
          (c) => c.tenantId === pinned.tenantId && c.id === pinned.id,
        ) ?? pinned;
      outOfListConversationRef.current = latest;
      return [...nextConversations, latest];
    },
    [],
  );

  const selectConversationAndJump = useCallback(
    (
      conv: Conversation,
      options?: {
        readonly messageId?: string | undefined;
        readonly rootMessageId?: string | null | undefined;
        readonly keepNonFullPanePlace?: boolean | undefined;
        readonly currentPlace?: Place | undefined;
      },
    ) => {
      setSearchActive(false);
      setSearchQuery("");
      if (conv.kind === "channel") {
        setPlace("channel");
      } else if (
        !options?.keepNonFullPanePlace ||
        options.currentPlace === "activity" ||
        options.currentPlace === "calendar"
      ) {
        setPlace("chats");
      }
      applySelectionWithCache({ tenantId: conv.tenantId, conversationId: conv.id });
      if (options?.messageId !== undefined) {
        jumpSeqRef.current += 1;
        setJumpRequest({
          conversationId: conv.id,
          messageId: options.messageId,
          rootMessageId: options.rootMessageId ?? null,
          seq: jumpSeqRef.current,
        });
      } else {
        setJumpRequest(null);
      }
    },
    [applySelectionWithCache],
  );

  const selectFallbackConversation = useCallback(
    (nextConversations: ReadonlyArray<Conversation>) => {
      const fallback =
        nextConversations.find((c) => c.kind !== "channel") ?? nextConversations[0] ?? null;
      if (fallback === null) {
        selectedRef.current = null;
        threadRootRef.current = null;
        loadingOlderRef.current = false;
        setSelected(null);
        setMessages([]);
        paginationRef.current = EMPTY_MESSAGE_PAGINATION;
        setPagination(EMPTY_MESSAGE_PAGINATION);
        setLoadingOlderTarget(null);
        setReplyTo(null);
        setThreadRoot(null);
        setThreadReplies([]);
        return;
      }
      applySelectionWithCache(
        {
          tenantId: fallback.tenantId,
          conversationId: fallback.id,
        },
        { supersedesPendingNavigation: false },
      );
    },
    [applySelectionWithCache],
  );

  const fetchAndSelectConversation = useCallback(
    (target: PendingNavigationTarget) => {
      const epoch = accountEpochRef.current;
      const navSeq = ++navigationSeqRef.current;
      void runTeamdust(
        Effect.gen(function* () {
          const rpc = yield* TeamdustClient;
          return yield* rpc["conversations.get"]({
            conversationId: target.conversationId,
            ...(target.tenantId !== undefined ? { tenantId: target.tenantId } : {}),
          });
        }),
      ).then((result) => {
        if (accountEpochRef.current !== epoch || navigationSeqRef.current !== navSeq) return;
        if (Exit.isFailure(result)) {
          if (selectedRef.current === null) {
            selectFallbackConversation(conversationsRef.current);
          }
          return;
        }
        const conv = result.value;
        if (activeTenantIdRef.current !== null && conv.tenantId !== activeTenantIdRef.current) {
          return;
        }
        outOfListConversationRef.current = conv;
        setConversations((prev) =>
          prev.some((c) => c.tenantId === conv.tenantId && c.id === conv.id)
            ? prev
            : [...prev, conv],
        );
        selectConversationAndJump(conv, {
          messageId: target.messageId,
          rootMessageId: target.rootMessageId,
        });
      });
    },
    [selectConversationAndJump, selectFallbackConversation],
  );

  const syncSelectedToConversations = useCallback(
    (nextConversations: ReadonlyArray<Conversation>) => {
      const pending = pendingNotificationTargetRef.current;
      if (pending !== null) {
        const pendingMatch = nextConversations.find(
          (c) =>
            c.id === pending.conversationId &&
            (pending.tenantId === undefined || c.tenantId === pending.tenantId),
        );
        if (pendingMatch !== undefined) {
          pendingNotificationTargetRef.current = null;
          selectConversationAndJump(pendingMatch, {
            messageId: pending.messageId,
            rootMessageId: pending.rootMessageId,
          });
          return;
        }
        if (pending.tenantId === undefined || activeTenantIdRef.current === pending.tenantId) {
          pendingNotificationTargetRef.current = null;
          fetchAndSelectConversation(pending);
          return;
        }
      }
      const prev = selectedRef.current;
      if (
        prev !== null &&
        nextConversations.some((c) => c.tenantId === prev.tenantId && c.id === prev.conversationId)
      ) {
        return;
      }
      selectFallbackConversation(nextConversations);
    },
    [fetchAndSelectConversation, selectConversationAndJump, selectFallbackConversation],
  );

  const applySnapshot = useCallback(
    (result: Awaited<ReturnType<typeof fetchCoreSnapshot>>, seq: number, epoch: number) => {
      if (seq < latestAppliedSeqRef.current || accountEpochRef.current !== epoch) return null;
      latestAppliedSeqRef.current = seq;
      if (Exit.isFailure(result)) {
        setError(failureMessage(result.cause));
        return null;
      }
      const data = result.value;
      const nextActiveAccount = data.accounts.find((acc) => acc.active) ?? data.accounts[0] ?? null;
      syncActiveTenant(nextActiveAccount?.tenantId ?? null);
      setError(null);
      setStatus(data.status);
      setAccounts(data.accounts);
      setCounts(data.counts);
      const mergedConversations = mergeOutOfListConversation(data.conversations);
      setConversations(mergedConversations);
      setTeams(data.teams);
      setCalendar(data.calendar);
      setActivity(data.activity);
      setPresenceList(data.presence);
      setBookmarkedMessages(data.bookmarkedMessages);
      setThemeState(data.themeState);
      setLocalConnections(data.connections);
      applyThemeState(data.themeState);
      syncSelectedToConversations(mergedConversations);
      return data;
    },
    [mergeOutOfListConversation, syncActiveTenant, syncSelectedToConversations],
  );

  const retryCoreSnapshot = useCallback(async () => {
    const seq = ++refreshSeqRef.current;
    const epoch = accountEpochRef.current;
    return applySnapshot(await fetchCoreSnapshot(), seq, epoch);
  }, [applySnapshot]);

  const refreshConversationsAndCounts = useCallback(
    async (tenantId?: string) => {
      const epoch = accountEpochRef.current;
      const requestedTenant = tenantId ?? activeTenantIdRef.current;
      if (
        requestedTenant !== null &&
        activeTenantIdRef.current !== null &&
        activeTenantIdRef.current !== requestedTenant
      ) {
        return null;
      }
      const tenantInput = requestedTenant !== null ? { tenantId: requestedTenant } : {};
      const result = await runTeamdust(
        Effect.gen(function* () {
          const rpc = yield* TeamdustClient;
          const [nextConversations, nextCounts] = yield* Effect.all(
            [rpc["conversations.list"](tenantInput), rpc["counts.get"](tenantInput)],
            { concurrency: "unbounded" },
          );
          return { conversations: nextConversations, counts: nextCounts };
        }),
      );
      if (
        Exit.isFailure(result) ||
        accountEpochRef.current !== epoch ||
        (requestedTenant !== null && activeTenantIdRef.current !== requestedTenant)
      ) {
        return null;
      }
      const mergedConversations = mergeOutOfListConversation(result.value.conversations);
      setConversations(mergedConversations);
      setCounts(result.value.counts);
      syncSelectedToConversations(mergedConversations);
      return mergedConversations;
    },
    [mergeOutOfListConversation, syncSelectedToConversations],
  );

  const refreshCounts = useCallback(
    async (tenantId: string, expectedEpoch?: number): Promise<boolean> => {
      const epoch = expectedEpoch ?? accountEpochRef.current;
      if (
        accountEpochRef.current !== epoch ||
        (activeTenantIdRef.current !== null && activeTenantIdRef.current !== tenantId)
      ) {
        return false;
      }
      try {
        const result = await runTeamdust(
          Effect.gen(function* () {
            const rpc = yield* TeamdustClient;
            return yield* rpc["counts.get"]({ tenantId });
          }),
        );
        if (
          Exit.isFailure(result) ||
          accountEpochRef.current !== epoch ||
          (activeTenantIdRef.current !== null && activeTenantIdRef.current !== tenantId)
        ) {
          return false;
        }
        setCounts(result.value);
        return true;
      } catch {
        return false;
      }
    },
    [],
  );

  const refreshTeams = useCallback(async (tenantId?: string) => {
    const epoch = accountEpochRef.current;
    const requestedTenant = tenantId ?? activeTenantIdRef.current;
    if (
      requestedTenant !== null &&
      activeTenantIdRef.current !== null &&
      activeTenantIdRef.current !== requestedTenant
    ) {
      return;
    }
    const tenantInput = requestedTenant !== null ? { tenantId: requestedTenant } : {};
    const result = await runTeamdust(
      Effect.gen(function* () {
        const rpc = yield* TeamdustClient;
        return yield* rpc["teams.list"](tenantInput);
      }),
    );
    if (
      Exit.isFailure(result) ||
      accountEpochRef.current !== epoch ||
      (requestedTenant !== null && activeTenantIdRef.current !== requestedTenant)
    ) {
      return;
    }
    setTeams(result.value);
  }, []);

  const refreshCalendarAndCounts = useCallback(async (tenantId?: string) => {
    const epoch = accountEpochRef.current;
    const requestedTenant = tenantId ?? activeTenantIdRef.current;
    if (
      requestedTenant !== null &&
      activeTenantIdRef.current !== null &&
      activeTenantIdRef.current !== requestedTenant
    ) {
      return;
    }
    const tenantInput = requestedTenant !== null ? { tenantId: requestedTenant } : {};
    const result = await runTeamdust(
      Effect.gen(function* () {
        const rpc = yield* TeamdustClient;
        const [nextCalendar, nextCounts] = yield* Effect.all(
          [rpc["calendar.list"](tenantInput), rpc["counts.get"](tenantInput)],
          { concurrency: "unbounded" },
        );
        return { calendar: nextCalendar, counts: nextCounts };
      }),
    );
    if (
      Exit.isFailure(result) ||
      accountEpochRef.current !== epoch ||
      (requestedTenant !== null && activeTenantIdRef.current !== requestedTenant)
    ) {
      return;
    }
    setCalendar(result.value.calendar);
    setCounts(result.value.counts);
  }, []);

  const refreshActivityAndCounts = useCallback(async (tenantId?: string) => {
    const epoch = accountEpochRef.current;
    const scopeEpoch = activityScopeEpochRef.current;
    const allTenants = showAllActivityAccountsRef.current;
    const requestedTenant = tenantId ?? activeTenantIdRef.current;
    if (
      !allTenants &&
      requestedTenant !== null &&
      activeTenantIdRef.current !== null &&
      activeTenantIdRef.current !== requestedTenant
    ) {
      return;
    }
    const activeTenant = activeTenantIdRef.current;
    const countsInput = activeTenant !== null ? { tenantId: activeTenant } : {};
    let activityInput: {
      readonly allTenants?: boolean;
      readonly limit?: number;
      readonly tenantId?: string;
    } = {};
    if (allTenants) {
      activityInput = { allTenants: true, limit: 100 };
    } else if (requestedTenant !== null) {
      activityInput = { tenantId: requestedTenant };
    }
    const result = await runTeamdust(
      Effect.gen(function* () {
        const rpc = yield* TeamdustClient;
        const [nextActivity, nextCounts] = yield* Effect.all(
          [rpc["activity.list"](activityInput), rpc["counts.get"](countsInput)],
          { concurrency: "unbounded" },
        );
        return { activity: nextActivity, counts: nextCounts };
      }),
    );
    if (
      Exit.isFailure(result) ||
      accountEpochRef.current !== epoch ||
      activityScopeEpochRef.current !== scopeEpoch ||
      (!allTenants && requestedTenant !== null && activeTenantIdRef.current !== requestedTenant)
    ) {
      return;
    }
    setActivity(result.value.activity);
    setCounts(result.value.counts);
  }, []);

  const refreshBookmarksAndCounts = useCallback(async (tenantId?: string) => {
    const epoch = accountEpochRef.current;
    const requestedTenant = tenantId ?? activeTenantIdRef.current;
    if (
      requestedTenant !== null &&
      activeTenantIdRef.current !== null &&
      activeTenantIdRef.current !== requestedTenant
    ) {
      return;
    }
    const tenantInput = requestedTenant !== null ? { tenantId: requestedTenant } : {};
    const result = await runTeamdust(
      Effect.gen(function* () {
        const rpc = yield* TeamdustClient;
        const [nextBookmarks, nextCounts] = yield* Effect.all(
          [rpc["messages.listBookmarked"](tenantInput), rpc["counts.get"](tenantInput)],
          { concurrency: "unbounded" },
        );
        return { bookmarkedMessages: nextBookmarks, counts: nextCounts };
      }),
    );
    if (
      Exit.isFailure(result) ||
      accountEpochRef.current !== epoch ||
      (requestedTenant !== null && activeTenantIdRef.current !== requestedTenant)
    ) {
      return;
    }
    setBookmarkedMessages(result.value.bookmarkedMessages);
    setCounts(result.value.counts);
  }, []);

  const refreshPresence = useCallback(
    async (tenantId: string, updatedMris: ReadonlyArray<string>) => {
      const epoch = accountEpochRef.current;
      const requestedTenant = tenantId ?? activeTenantIdRef.current;
      if (
        requestedTenant !== null &&
        activeTenantIdRef.current !== null &&
        activeTenantIdRef.current !== requestedTenant
      ) {
        return;
      }
      const mris = [...new Set(updatedMris.filter((mri) => mri.length > 0))];
      const result = await runTeamdust(
        Effect.gen(function* () {
          const rpc = yield* TeamdustClient;
          return yield* rpc["presence.get"]({
            ...(requestedTenant !== null ? { tenantId: requestedTenant } : {}),
            mris,
          });
        }),
      );
      if (
        Exit.isFailure(result) ||
        accountEpochRef.current !== epoch ||
        (requestedTenant !== null && activeTenantIdRef.current !== requestedTenant)
      ) {
        return;
      }
      setPresenceList((prev) => {
        if (mris.length === 0) return result.value;
        const merged = new Map<string, PresenceInfo>();
        for (const item of prev) merged.set(item.mri, item);
        for (const item of result.value) merged.set(item.mri, item);
        return [...merged.values()];
      });
    },
    [],
  );

  const refreshAccountSlices = useCallback(async () => {
    if (accountRefreshInFlightRef.current) {
      accountRefreshPendingRef.current = true;
      return;
    }
    accountRefreshInFlightRef.current = true;
    try {
      do {
        accountRefreshPendingRef.current = false;
        const seq = ++refreshSeqRef.current;
        const epoch = accountEpochRef.current;
        const scopeEpoch = activityScopeEpochRef.current;
        const result = await fetchAccountSlices(showAllActivityAccountsRef.current);
        if (seq < latestAppliedSeqRef.current || accountEpochRef.current !== epoch) continue;
        latestAppliedSeqRef.current = seq;
        if (Exit.isFailure(result)) {
          setError(failureMessage(result.cause));
          continue;
        }
        const data = result.value;
        const nextActiveAccount =
          data.accounts.find((acc) => acc.active) ?? data.accounts[0] ?? null;
        syncActiveTenant(nextActiveAccount?.tenantId ?? null);
        setError(null);
        setStatus(data.status);
        setAccounts(data.accounts);
        setCounts(data.counts);
        const mergedConversations = mergeOutOfListConversation(data.conversations);
        setConversations(mergedConversations);
        setTeams(data.teams);
        setCalendar(data.calendar);
        if (activityScopeEpochRef.current === scopeEpoch) {
          setActivity(data.activity);
        }
        setPresenceList(data.presence);
        setBookmarkedMessages(data.bookmarkedMessages);
        syncSelectedToConversations(mergedConversations);
      } while (accountRefreshPendingRef.current);
    } finally {
      accountRefreshInFlightRef.current = false;
    }
  }, [mergeOutOfListConversation, syncActiveTenant, syncSelectedToConversations]);

  const refreshLocalConnections = useCallback(async () => {
    const result = await runTeamdust(
      Effect.gen(function* () {
        const rpc = yield* TeamdustClient;
        return yield* rpc["localAccess.list"]();
      }),
    );
    if (Exit.isSuccess(result)) {
      setLocalConnections(result.value);
    }
  }, []);

  const prunePendingMessages = useCallback(
    (key: string, confirmedMessages: ReadonlyArray<Message>) => {
      if (confirmedMessages.length === 0) return;
      setPendingMessagesByKey((prev) => {
        const current = prev[key];
        if (current === undefined || current.length === 0) return prev;
        const next = pruneConfirmedPendingMessages(current, confirmedMessages);
        if (next === current) return prev;
        const remainingIds = new Set(next.map((item) => item.clientMessageId));
        for (const item of current) {
          if (!remainingIds.has(item.clientMessageId)) {
            removeInFlightPendingDraft(item.clientMessageId);
          }
        }
        if (next.length === 0) {
          const rest = { ...prev };
          delete rest[key];
          return rest;
        }
        return { ...prev, [key]: next };
      });
    },
    [],
  );

  const applyMessagesPage = useCallback(
    (
      tenantId: string,
      conversationId: string,
      page: {
        readonly messages: ReadonlyArray<Message>;
        readonly hasMore: boolean;
        readonly nextBefore: string | null;
        readonly readReceipts?: ReadonlyArray<ReadReceiptReader> | undefined;
      },
      preserveOlder: boolean,
    ) => {
      const key = conversationCacheKey(tenantId, conversationId);
      if (page.readReceipts !== undefined) {
        readReceiptsCacheRef.current.set(key, page.readReceipts);
        setReadReceipts(page.readReceipts);
      }
      const currentPagination = paginationRef.current;
      const sameConversation =
        currentPagination.tenantId === tenantId &&
        currentPagination.conversationId === conversationId;
      const nextPagination = resolveFirstPagePagination(
        currentPagination,
        {
          tenantId,
          conversationId,
          hasMore: page.hasMore,
          nextBefore: page.nextBefore,
        },
        preserveOlder,
      );
      if (preserveOlder && sameConversation) {
        const existingCached = messageCacheRef.current.get(key);
        messageCacheRef.current.set(
          key,
          existingCached !== undefined
            ? mergeMessages(existingCached, page.messages)
            : page.messages,
        );
        setMessages((prev) => mergeMessages(prev, page.messages));
        if (nextPagination !== currentPagination) {
          paginationRef.current = nextPagination;
          setPagination(nextPagination);
        }
        return;
      }
      messageCacheRef.current.set(key, page.messages);
      setMessages(page.messages);
      paginationRef.current = nextPagination;
      setPagination(nextPagination);
      setLoadingOlderTarget(null);
    },
    [],
  );

  const loadMessagesFor = useCallback(
    async (
      tenantId: string,
      conversationId: string,
      options?: { readonly preserveOlder?: boolean },
    ) => {
      const preserveOlder = options?.preserveOlder ?? false;
      const seq = ++messagesLoadSeqRef.current;
      if (!preserveOlder) {
        loadingOlderRef.current = false;
      }
      const result = await fetchMessagesPage({
        tenantId,
        conversationId,
        limit: MESSAGE_PAGE_SIZE,
      });
      if (Exit.isSuccess(result)) {
        const key = conversationCacheKey(tenantId, conversationId);
        prunePendingMessages(key, result.value.messages);
        const existingCached = messageCacheRef.current.get(key);
        messageCacheRef.current.set(
          key,
          preserveOlder && existingCached !== undefined
            ? mergeMessages(existingCached, result.value.messages)
            : result.value.messages,
        );
        if (
          selectedRef.current?.tenantId === tenantId &&
          selectedRef.current?.conversationId === conversationId &&
          seq === messagesLoadSeqRef.current
        ) {
          applyMessagesPage(tenantId, conversationId, result.value, preserveOlder);
        }
      }
    },
    [applyMessagesPage, prunePendingMessages],
  );

  const loadOlderMessages = useCallback(async () => {
    const current = selectedRef.current;
    const currentPagination = paginationRef.current;
    if (
      current === null ||
      loadingOlderRef.current ||
      currentPagination.tenantId !== current.tenantId ||
      currentPagination.conversationId !== current.conversationId ||
      !currentPagination.hasMore ||
      currentPagination.nextBefore === null
    ) {
      return;
    }
    const { tenantId, conversationId } = current;
    const cursor = currentPagination.nextBefore;
    loadingOlderRef.current = true;
    setLoadingOlderTarget(current);
    try {
      const result = await fetchMessagesPage({
        tenantId,
        conversationId,
        before: cursor,
        limit: MESSAGE_PAGE_SIZE,
      });
      if (
        Exit.isSuccess(result) &&
        selectedRef.current?.tenantId === tenantId &&
        selectedRef.current?.conversationId === conversationId
      ) {
        const page = result.value;
        const key = conversationCacheKey(tenantId, conversationId);
        prunePendingMessages(key, page.messages);
        const existingCached = messageCacheRef.current.get(key);
        if (existingCached !== undefined) {
          messageCacheRef.current.set(key, mergeMessages(existingCached, page.messages));
        }
        setMessages((prev) => mergeMessages(prev, page.messages));
        const nextPagination: MessagePaginationState = {
          tenantId,
          conversationId,
          hasMore: page.hasMore,
          nextBefore: page.nextBefore,
          loadedOlderPages: true,
        };
        paginationRef.current = nextPagination;
        setPagination(nextPagination);
      }
    } finally {
      loadingOlderRef.current = false;
      setLoadingOlderTarget((prev) =>
        prev !== null && prev.tenantId === tenantId && prev.conversationId === conversationId
          ? null
          : prev,
      );
    }
  }, [prunePendingMessages]);

  const handlePrefetchConversation = useCallback(
    (tenantId: string, conversationId: string) => {
      const key = conversationCacheKey(tenantId, conversationId);
      if (messageCacheRef.current.has(key) || prefetchInFlightRef.current.has(key)) {
        return;
      }
      prefetchInFlightRef.current.add(key);
      void fetchMessagesPage({
        tenantId,
        conversationId,
        limit: MESSAGE_PAGE_SIZE,
      })
        .then((result) => {
          if (Exit.isSuccess(result)) {
            const isSelected =
              selectedRef.current?.tenantId === tenantId &&
              selectedRef.current?.conversationId === conversationId;
            if (isSelected) {
              if (
                paginationRef.current.tenantId !== tenantId ||
                paginationRef.current.conversationId !== conversationId
              ) {
                prunePendingMessages(key, result.value.messages);
                applyMessagesPage(tenantId, conversationId, result.value, false);
              }
              return;
            }
            if (!messageCacheRef.current.has(key)) {
              messageCacheRef.current.set(key, result.value.messages);
            }
            if (result.value.readReceipts !== undefined && !readReceiptsCacheRef.current.has(key)) {
              readReceiptsCacheRef.current.set(key, result.value.readReceipts);
            }
          }
        })
        .finally(() => {
          prefetchInFlightRef.current.delete(key);
        });
    },
    [applyMessagesPage, prunePendingMessages],
  );

  const loadThreadReplies = useCallback(
    (tenantId: string, conversationId: string, rootId: string) =>
      fetchMessagesPage({
        tenantId,
        conversationId,
        rootMessageId: rootId,
        limit: 100,
      }).then((result) => {
        if (Exit.isSuccess(result)) {
          prunePendingMessages(
            conversationCacheKey(tenantId, conversationId),
            result.value.messages,
          );
          if (
            selectedRef.current?.tenantId === tenantId &&
            selectedRef.current?.conversationId === conversationId &&
            threadRootRef.current?.id === rootId
          ) {
            setThreadReplies(result.value.messages);
          }
        }
      }),
    [prunePendingMessages],
  );

  const reloadActiveConversation = useCallback(() => {
    const current = selectedRef.current;
    if (current === null) return;
    void loadMessagesFor(current.tenantId, current.conversationId, {
      preserveOlder: true,
    });
    const root = threadRootRef.current;
    if (root !== null) {
      void loadThreadReplies(current.tenantId, current.conversationId, root.id);
    }
  }, [loadMessagesFor, loadThreadReplies]);

  useEffect(() => {
    let cancelled = false;
    const seq = ++refreshSeqRef.current;
    const epoch = accountEpochRef.current;
    void fetchCoreSnapshot().then((result) => {
      if (!cancelled) applySnapshot(result, seq, epoch);
    });
    return () => {
      cancelled = true;
    };
  }, [applySnapshot]);

  useEffect(() => {
    const allEntries = Object.values(typingByConversation).flat();
    if (allEntries.length === 0) return;
    const now = Date.now();
    const earliestExpiry = Math.min(...allEntries.map((entry) => entry.expiresAtMs));
    const waitMs = Math.max(50, earliestExpiry - now + 20);
    const timer = window.setTimeout(() => {
      const cutoff = Date.now();
      setTypingByConversation((prev) => {
        let changed = false;
        const next: Record<string, ReadonlyArray<TypingEntry>> = {};
        for (const [convId, list] of Object.entries(prev)) {
          const active = list.filter((entry) => entry.expiresAtMs > cutoff);
          if (active.length !== list.length) changed = true;
          if (active.length > 0) next[convId] = active;
        }
        return changed ? next : prev;
      });
    }, waitMs);
    return () => {
      window.clearTimeout(timer);
    };
  }, [typingByConversation]);

  useEffect(() => {
    const controller = new AbortController();
    let hasSubscribed = false;
    const subscribe = Effect.gen(function* () {
      const rpc = yield* TeamdustClient;
      if (hasSubscribed) {
        const nextStatus = yield* rpc["engine.getStatus"]();
        setStatus(nextStatus);
        void refreshAccountSlices();
        reloadActiveConversation();
      }
      hasSubscribed = true;
      yield* Stream.runForEach(rpc["changes.subscribe"](), (change) =>
        Effect.gen(function* () {
          const nowMs = yield* Clock.currentTimeMillis;
          const isDifferentTenant =
            change._tag !== "AccountsUpdated" &&
            activeTenantIdRef.current !== null &&
            change.tenantId !== activeTenantIdRef.current;

          if (change._tag === "TypingIndicator") {
            if (isDifferentTenant) return;
            const parsedExpiry = Date.parse(change.expiresAt);
            const expiresAtMs = Number.isFinite(parsedExpiry) ? parsedExpiry : nowMs + 6_000;
            setTypingByConversation((prev) => {
              const current = prev[change.conversationId] ?? [];
              const withoutUser = current.filter((entry) => entry.userMri !== change.userMri);
              const updated = change.isTyping
                ? [
                    ...withoutUser,
                    {
                      userMri: change.userMri,
                      displayName: change.displayName,
                      expiresAtMs,
                    },
                  ]
                : withoutUser;
              if (updated.length === 0) {
                if (!(change.conversationId in prev)) return prev;
                const copy = { ...prev };
                delete copy[change.conversationId];
                return copy;
              }
              return { ...prev, [change.conversationId]: updated };
            });
            return;
          }

          if (change._tag === "SnoozeExpired") {
            window.teamdustDesktop?.showNotification({
              title: change.title,
              body: "Snoozed conversation is back",
              conversationId: change.conversationId,
              tenantId: change.tenantId,
            });
            void refreshConversationsAndCounts(change.tenantId);
            return;
          }

          if (change._tag === "MessagesUpdated") {
            const incoming = change.incoming;
            if (incoming !== undefined) {
              setManualUnreadSelection((prev) =>
                prev !== null &&
                prev.tenantId === change.tenantId &&
                prev.conversationId === change.conversationId
                  ? null
                  : prev,
              );
              if (!isDifferentTenant) {
                setTypingByConversation((prev) => {
                  if (!(change.conversationId in prev)) return prev;
                  const copy = { ...prev };
                  delete copy[change.conversationId];
                  return copy;
                });
              }

              const isUnfocused = document.hidden || !document.hasFocus();
              if (
                !incoming.isSelf &&
                (isUnfocused || isDifferentTenant) &&
                !notifiedMessageIdsRef.current.has(incoming.messageId)
              ) {
                const notifyWithConversation = (conv: Conversation | undefined) => {
                  const deliver = shouldDeliverDesktopNotification({
                    conversation: conv,
                    incoming,
                    inCall: activeCallRef.current !== null,
                    inMeeting: isInActiveMeeting(calendarRef.current, nowMs),
                    availability: selfAvailabilityRef.current,
                  });
                  if (!deliver) return;
                  const seen = notifiedMessageIdsRef.current;
                  if (seen.has(incoming.messageId)) return;
                  seen.add(incoming.messageId);
                  if (seen.size > 200) {
                    const oldest = seen.values().next().value;
                    if (oldest !== undefined) seen.delete(oldest);
                  }
                  const title =
                    conv?.title ?? incoming.conversationTitle ?? incoming.fromDisplayName;
                  const body =
                    conv && conv.kind !== "dm"
                      ? `${incoming.fromDisplayName}: ${incoming.preview}`
                      : incoming.preview;
                  const isChannel =
                    conv !== undefined
                      ? conv.kind === "channel"
                      : change.conversationId.toLowerCase().includes("@thread.tacv2");
                  const hasRealMessageId = incoming.syntheticMessageId !== true;
                  const canReply =
                    statusRef.current?.mode !== "readonly" && (!isChannel || hasRealMessageId);
                  window.teamdustDesktop?.showNotification({
                    title,
                    body: body || "New message",
                    conversationId: change.conversationId,
                    tenantId: change.tenantId,
                    ...(hasRealMessageId ? { messageId: incoming.messageId } : {}),
                    ...(hasRealMessageId && incoming.rootMessageId
                      ? { rootMessageId: incoming.rootMessageId }
                      : {}),
                    allowReply: canReply,
                  });
                };

                if (isDifferentTenant) {
                  void runTeamdust(
                    Effect.gen(function* () {
                      const rpc = yield* TeamdustClient;
                      return yield* rpc["conversations.get"]({
                        tenantId: change.tenantId,
                        conversationId: change.conversationId,
                      });
                    }),
                  ).then((result) => {
                    notifyWithConversation(Exit.isSuccess(result) ? result.value : undefined);
                  });
                } else {
                  const cachedConv = conversationsRef.current.find(
                    (c) => c.tenantId === change.tenantId && c.id === change.conversationId,
                  );
                  if (cachedConv !== undefined) {
                    notifyWithConversation(cachedConv);
                  } else {
                    void refreshConversationsAndCounts(change.tenantId).then(
                      (nextConversations) => {
                        const fetched = nextConversations?.find(
                          (c) => c.tenantId === change.tenantId && c.id === change.conversationId,
                        );
                        notifyWithConversation(fetched);
                      },
                    );
                  }
                }
              }
            }

            if (
              selectedRef.current?.tenantId === change.tenantId &&
              selectedRef.current?.conversationId === change.conversationId
            ) {
              reloadActiveConversation();
            }
            if (
              activeCallRef.current?.conversationId === change.conversationId &&
              (callTenantIdRef.current === null || callTenantIdRef.current === change.tenantId)
            ) {
              refreshCallChatMessagesRef.current(change.tenantId, change.conversationId);
            }
            const hasBookmarkedInConversation = bookmarkedMessagesRef.current.some(
              (entry) =>
                entry.message.tenantId === change.tenantId &&
                entry.message.conversationId === change.conversationId,
            );
            if (hasBookmarkedInConversation) {
              void refreshBookmarksAndCounts(change.tenantId);
            }
            void refreshConversationsAndCounts(change.tenantId);
          } else if (change._tag === "ConversationsUpdated") {
            void refreshConversationsAndCounts(change.tenantId);
          } else if (change._tag === "TeamsUpdated") {
            void refreshTeams(change.tenantId);
          } else if (change._tag === "CalendarUpdated") {
            void refreshCalendarAndCounts(change.tenantId);
          } else if (change._tag === "ActivityUpdated") {
            void refreshActivityAndCounts(change.tenantId);
          } else if (change._tag === "PresenceUpdated") {
            void refreshPresence(change.tenantId, change.mris);
          } else if (change._tag === "AccountsUpdated") {
            void refreshAccountSlices();
          }
        }),
      );
    });
    void runTeamdust(subscribe.pipe(Effect.ignore, Effect.repeat(Schedule.spaced("2 seconds"))), {
      signal: controller.signal,
    });
    return () => {
      controller.abort();
    };
  }, [refreshAccountSlices, reloadActiveConversation]);

  useEffect(() => {
    const controller = new AbortController();
    const subscribeStatus = Effect.gen(function* () {
      const rpc = yield* TeamdustClient;
      yield* Stream.runForEach(rpc["engine.subscribeStatus"](), (nextStatus) =>
        Effect.sync(() => {
          setStatus(nextStatus);
        }),
      );
    });
    void runTeamdust(
      subscribeStatus.pipe(Effect.ignore, Effect.repeat(Schedule.spaced("2 seconds"))),
      { signal: controller.signal },
    );
    return () => {
      controller.abort();
    };
  }, []);

  const runReconnect = useCallback(() => {
    setReconnecting(true);
    void runTeamdust(
      Effect.gen(function* () {
        const rpc = yield* TeamdustClient;
        return yield* rpc["engine.reconnect"]();
      }),
    ).then((result) => {
      setReconnecting(false);
      if (Exit.isSuccess(result)) {
        setStatus(result.value);
      }
      void refreshAccountSlices();
      reloadActiveConversation();
    });
  }, [refreshAccountSlices, reloadActiveConversation]);

  const triggerReconnect = useCallback(
    (options?: { readonly force?: boolean }) => {
      if (reconnectTimerRef.current !== null) {
        window.clearTimeout(reconnectTimerRef.current);
        reconnectTimerRef.current = null;
      }
      if (options?.force) {
        runReconnect();
        return;
      }
      reconnectTimerRef.current = window.setTimeout(() => {
        reconnectTimerRef.current = null;
        runReconnect();
      }, RECONNECT_DEBOUNCE_MS);
    },
    [runReconnect],
  );

  useEffect(() => {
    const onWake = () => triggerReconnect();
    const unsubscribeResume = window.teamdustDesktop?.onSystemResume(onWake);
    window.addEventListener("online", onWake);
    return () => {
      unsubscribeResume?.();
      window.removeEventListener("online", onWake);
      if (reconnectTimerRef.current !== null) {
        window.clearTimeout(reconnectTimerRef.current);
        reconnectTimerRef.current = null;
      }
    };
  }, [triggerReconnect]);

  const realtimeOffline =
    status !== null &&
    status.state === "ready" &&
    status.mode !== "fake" &&
    !status.realtimeConnected;

  useEffect(() => {
    if (!realtimeOffline) return;
    const timer = window.setTimeout(() => {
      setRealtimeDegradedReady(true);
    }, REALTIME_DEGRADED_GRACE_MS);
    return () => {
      window.clearTimeout(timer);
      setRealtimeDegradedReady(false);
    };
  }, [realtimeOffline]);

  const realtimeDegraded = realtimeOffline && realtimeDegradedReady;

  useEffect(() => {
    if (themeState === null || themeState.choice.appearance !== "system") return;
    const media = window.matchMedia("(prefers-color-scheme: dark)");
    const onChange = () => applyThemeState(themeState);
    media.addEventListener("change", onChange);
    return () => media.removeEventListener("change", onChange);
  }, [themeState]);

  useEffect(() => {
    if (selected === null) return;
    let cancelled = false;
    const seq = ++messagesLoadSeqRef.current;
    loadingOlderRef.current = false;
    void fetchMessagesPage({
      tenantId: selected.tenantId,
      conversationId: selected.conversationId,
      limit: MESSAGE_PAGE_SIZE,
    }).then((result) => {
      if (cancelled || seq !== messagesLoadSeqRef.current) return;
      if (Exit.isSuccess(result)) {
        const key = conversationCacheKey(selected.tenantId, selected.conversationId);
        prunePendingMessages(key, result.value.messages);
        applyMessagesPage(selected.tenantId, selected.conversationId, result.value, false);
      }
    });
    return () => {
      cancelled = true;
    };
  }, [applyMessagesPage, prunePendingMessages, selected]);

  useEffect(() => {
    if (selected === null || threadRoot === null) return;
    void loadThreadReplies(selected.tenantId, selected.conversationId, threadRoot.id);
  }, [loadThreadReplies, selected, threadRoot]);

  const selectConversationById = useCallback(
    (
      conversationId: string,
      options?: { readonly nextPlace?: Place | "auto"; readonly tenantId?: string },
    ): Conversation | null => {
      const target = conversationsRef.current.find(
        (c) =>
          c.id === conversationId &&
          (options?.tenantId === undefined || c.tenantId === options.tenantId),
      );
      if (target === undefined) return null;
      if (options?.nextPlace === "auto") {
        setPlace(target.kind === "channel" ? "channel" : "chats");
      } else if (options?.nextPlace !== undefined) {
        setPlace(options.nextPlace);
      }
      applySelectionWithCache({ tenantId: target.tenantId, conversationId: target.id });
      setReplyTo(null);
      setThreadRoot(null);
      return target;
    },
    [applySelectionWithCache],
  );

  useEffect(() => {
    const syncFocus = () => {
      setWindowFocused(!document.hidden && document.hasFocus());
    };
    window.addEventListener("focus", syncFocus);
    window.addEventListener("blur", syncFocus);
    document.addEventListener("visibilitychange", syncFocus);
    return () => {
      window.removeEventListener("focus", syncFocus);
      window.removeEventListener("blur", syncFocus);
      document.removeEventListener("visibilitychange", syncFocus);
    };
  }, []);

  useEffect(() => {
    if (counts === null) return;
    const totalUnread = counts.unreadChats + counts.unreadChannels + counts.unreadActivity;
    window.teamdustDesktop?.setBadgeCount(totalUnread);
  }, [counts]);

  useEffect(() => {
    const trimmed = searchQuery.trim();
    if (!searchActive || trimmed.length === 0) return;
    let cancelled = false;
    const timer = window.setTimeout(() => {
      setSearching(true);
      void runTeamdust(
        Effect.gen(function* () {
          const rpc = yield* TeamdustClient;
          return yield* rpc["messages.search"]({ query: trimmed });
        }),
      ).then((result) => {
        if (cancelled) return;
        setSearching(false);
        if (Exit.isSuccess(result)) setSearchResults(result.value);
      });
    }, 120);
    return () => {
      cancelled = true;
      window.clearTimeout(timer);
    };
  }, [searchActive, searchQuery]);

  const presenceByMri = useMemo(() => {
    const map: Record<string, PresenceInfo> = {};
    for (const item of presenceList) map[item.mri] = item;
    return map;
  }, [presenceList]);

  const activeAccount = accounts.find((acc) => acc.active) ?? accounts[0] ?? null;
  const activeAccountTenantId = activeAccount?.tenantId ?? null;
  const activeTenantId = status?.activeTenantId ?? activeAccount?.tenantId ?? null;
  useEffect(() => {
    syncActiveTenant(activeAccountTenantId);
  }, [activeAccountTenantId, syncActiveTenant]);
  const draftConversationIds = useDraftConversationIds(activeTenantId);
  const activeSelfMri = activeAccount ? canonicalUserMri(activeAccount.skypeId) : null;
  const selfAvailability =
    (activeSelfMri ? presenceByMri[activeSelfMri]?.availability : undefined) ?? "Available";
  useEffect(() => {
    selfAvailabilityRef.current = selfAvailability;
  }, [selfAvailability]);

  const visibleConversations = useMemo(() => {
    let list = conversations;
    if (searchActive && searchQuery.trim().length > 0) {
      const q = searchQuery.trim().toLowerCase();
      return list.filter(
        (c) =>
          c.title.toLowerCase().includes(q) ||
          c.lastMessageText.toLowerCase().includes(q) ||
          (c.teamName?.toLowerCase().includes(q) ?? false),
      );
    }
    if (place === "chats") {
      list = list.filter((c) => c.kind !== "channel");
      if (kindFilter !== "all") list = list.filter((c) => c.kind === kindFilter);
    } else if (place === "unread") {
      list = list.filter((c) => c.isUnread || c.unreadCount > 0);
    } else if (place === "saved") {
      list = list.filter((c) => c.saved);
    } else if (place === "snoozed") {
      list = list.filter((c) => c.snoozedUntil !== null && Date.parse(c.snoozedUntil) > nowMillis);
    }
    return list;
  }, [conversations, kindFilter, nowMillis, place, searchActive, searchQuery]);

  const showFtsSearchPane = searchActive && searchQuery.trim().length > 0;
  const threadVisible = !showFtsSearchPane && place !== "activity" && place !== "calendar";

  const activeConversation =
    selected === null
      ? null
      : (conversations.find(
          (c) => c.tenantId === selected.tenantId && c.id === selected.conversationId,
        ) ?? null);
  const activeConversationTenantId = activeConversation?.tenantId ?? null;
  const activeConversationId = activeConversation?.id ?? null;
  const activeConversationUnread =
    activeConversation !== null &&
    (activeConversation.isUnread || activeConversation.unreadCount > 0);
  const activeMessagesLoaded =
    activeConversationTenantId !== null &&
    activeConversationId !== null &&
    pagination.tenantId === activeConversationTenantId &&
    pagination.conversationId === activeConversationId;
  const activeManuallyUnread = selected !== null && manualUnreadSelection === selected;

  useEffect(() => {
    if (
      activeConversationTenantId === null ||
      activeConversationId === null ||
      !activeMessagesLoaded ||
      !threadVisible ||
      !windowFocused ||
      status?.mode === "readonly" ||
      !activeConversationUnread ||
      activeManuallyUnread
    ) {
      return;
    }
    const tenantId = activeConversationTenantId;
    const convId = activeConversationId;
    const timer = window.setTimeout(() => {
      if (
        selectedRef.current?.tenantId !== tenantId ||
        selectedRef.current?.conversationId !== convId
      ) {
        return;
      }
      if (document.hidden || !document.hasFocus()) return;
      void runTeamdust(
        Effect.gen(function* () {
          const rpc = yield* TeamdustClient;
          yield* rpc["conversations.markRead"]({
            tenantId,
            conversationId: convId,
            read: true,
          });
        }),
      ).then(() => {
        void refreshConversationsAndCounts();
      });
    }, 600);
    return () => {
      window.clearTimeout(timer);
    };
  }, [
    activeConversationId,
    activeConversationTenantId,
    activeConversationUnread,
    activeManuallyUnread,
    activeMessagesLoaded,
    refreshConversationsAndCounts,
    status?.mode,
    threadVisible,
    windowFocused,
  ]);

  const handleJumpRequestHandled = useCallback((seq: number) => {
    setJumpRequest((prev) => (prev?.seq === seq ? null : prev));
  }, []);

  const handleLoadOlderMessages = useCallback(() => {
    void loadOlderMessages();
  }, [loadOlderMessages]);

  const openConversation = useCallback(
    (conversationId: string, jumpMessageId?: string, threadRootId?: string | null) => {
      const target = conversationsRef.current.find((c) => c.id === conversationId);
      if (target === undefined) {
        fetchAndSelectConversation({
          conversationId,
          ...(jumpMessageId !== undefined ? { messageId: jumpMessageId } : {}),
          ...(threadRootId !== undefined ? { rootMessageId: threadRootId } : {}),
        });
        return;
      }
      selectConversationAndJump(target, {
        messageId: jumpMessageId,
        rootMessageId: threadRootId,
        keepNonFullPanePlace: true,
        currentPlace: place,
      });
    },
    [fetchAndSelectConversation, place, selectConversationAndJump],
  );

  const toggleRead = useCallback(async () => {
    if (activeConversation === null) return;
    const epoch = accountEpochRef.current;
    const previous = activeConversation;
    const nextRead = previous.isUnread || previous.unreadCount > 0;
    const nextManualUnread = nextRead ? null : selected;
    setManualUnreadSelection(nextManualUnread);
    const countDelta = nextRead ? -1 : 1;
    setConversations((prev) =>
      patchConversation(prev, previous.tenantId, previous.id, {
        isUnread: !nextRead,
        unreadCount: nextRead ? 0 : Math.max(1, previous.unreadCount),
      }),
    );
    setCounts((prev) => {
      if (prev === null) return prev;
      if (previous.kind === "channel") {
        return { ...prev, unreadChannels: Math.max(0, prev.unreadChannels + countDelta) };
      }
      return { ...prev, unreadChats: Math.max(0, prev.unreadChats + countDelta) };
    });

    const result = await runTeamdust(
      Effect.gen(function* () {
        const rpc = yield* TeamdustClient;
        return yield* rpc["conversations.markRead"]({
          tenantId: previous.tenantId,
          conversationId: previous.id,
          read: nextRead,
        });
      }),
    );
    if (accountEpochRef.current !== epoch) return;
    if (Exit.isSuccess(result)) {
      setConversations((prev) =>
        patchConversation(prev, previous.tenantId, previous.id, {
          isUnread: result.value.isUnread,
          unreadCount: result.value.unreadCount,
        }),
      );
      return;
    }
    setManualUnreadSelection((prev) => (prev === nextManualUnread ? null : prev));
    setConversations((prev) =>
      patchConversation(prev, previous.tenantId, previous.id, {
        isUnread: previous.isUnread,
        unreadCount: previous.unreadCount,
      }),
    );
    const refreshed = await refreshCounts(previous.tenantId, epoch);
    if (
      !refreshed &&
      accountEpochRef.current === epoch &&
      (activeTenantIdRef.current === null || activeTenantIdRef.current === previous.tenantId)
    ) {
      setCounts((prev) => {
        if (prev === null) return prev;
        if (previous.kind === "channel") {
          return { ...prev, unreadChannels: Math.max(0, prev.unreadChannels - countDelta) };
        }
        return { ...prev, unreadChats: Math.max(0, prev.unreadChats - countDelta) };
      });
    }
  }, [activeConversation, refreshCounts, selected]);

  const toggleFavorite = useCallback(async () => {
    if (activeConversation === null) return;
    const epoch = accountEpochRef.current;
    const previous = activeConversation;
    const nextFavorite = !previous.favorite;
    setConversations((prev) =>
      patchConversation(prev, previous.tenantId, previous.id, { favorite: nextFavorite }),
    );

    const result = await runTeamdust(
      Effect.gen(function* () {
        const rpc = yield* TeamdustClient;
        return yield* rpc["conversations.setFavorite"]({
          tenantId: previous.tenantId,
          conversationId: previous.id,
          favorite: nextFavorite,
        });
      }),
    );
    if (accountEpochRef.current !== epoch) return;
    if (Exit.isSuccess(result)) {
      setConversations((prev) =>
        patchConversation(prev, previous.tenantId, previous.id, {
          favorite: result.value.favorite,
        }),
      );
      return;
    }
    setConversations((prev) =>
      patchConversation(prev, previous.tenantId, previous.id, { favorite: previous.favorite }),
    );
  }, [activeConversation]);

  const toggleMuted = useCallback(async () => {
    if (activeConversation === null) return;
    await runTeamdust(
      Effect.gen(function* () {
        const rpc = yield* TeamdustClient;
        yield* rpc["conversations.setMuted"]({
          tenantId: activeConversation.tenantId,
          conversationId: activeConversation.id,
          muted: !activeConversation.muted,
        });
      }),
    );
    void refreshConversationsAndCounts();
  }, [activeConversation, refreshConversationsAndCounts]);

  const handleTyping = useCallback(() => {
    const current = selectedRef.current;
    if (current === null || status?.mode === "readonly") return;
    const convKey = `${current.tenantId}:${current.conversationId}`;
    const now = Date.now();
    const lastSent = lastTypingSentAtRef.current.get(convKey) ?? 0;
    if (now - lastSent < 4_000) return;
    lastTypingSentAtRef.current.set(convKey, now);
    void runTeamdust(
      Effect.gen(function* () {
        const rpc = yield* TeamdustClient;
        yield* rpc["messages.sendTyping"]({
          tenantId: current.tenantId,
          conversationId: current.conversationId,
        });
      }),
    );
  }, [status?.mode]);

  const toggleSaved = useCallback(async () => {
    if (activeConversation === null) return;
    const epoch = accountEpochRef.current;
    const previous = activeConversation;
    const nextSaved = !previous.saved;
    const countDelta = nextSaved ? 1 : -1;
    setConversations((prev) =>
      patchConversation(prev, previous.tenantId, previous.id, { saved: nextSaved }),
    );
    setCounts((prev) =>
      prev === null ? prev : { ...prev, savedCount: Math.max(0, prev.savedCount + countDelta) },
    );

    const result = await runTeamdust(
      Effect.gen(function* () {
        const rpc = yield* TeamdustClient;
        return yield* rpc["conversations.setSaved"]({
          tenantId: previous.tenantId,
          conversationId: previous.id,
          saved: nextSaved,
        });
      }),
    );
    if (accountEpochRef.current !== epoch) return;
    if (Exit.isSuccess(result)) {
      setConversations((prev) =>
        patchConversation(prev, previous.tenantId, previous.id, { saved: result.value.saved }),
      );
      return;
    }
    setConversations((prev) =>
      patchConversation(prev, previous.tenantId, previous.id, { saved: previous.saved }),
    );
    const refreshed = await refreshCounts(previous.tenantId, epoch);
    if (
      !refreshed &&
      accountEpochRef.current === epoch &&
      (activeTenantIdRef.current === null || activeTenantIdRef.current === previous.tenantId)
    ) {
      setCounts((prev) =>
        prev === null ? prev : { ...prev, savedCount: Math.max(0, prev.savedCount - countDelta) },
      );
    }
  }, [activeConversation, refreshCounts]);

  const snoozeActive = useCallback(
    async (until: string | null) => {
      if (activeConversation === null) return;
      const epoch = accountEpochRef.current;
      const previous = activeConversation;
      const wasSnoozed =
        previous.snoozedUntil !== null && Date.parse(previous.snoozedUntil) > Date.now();
      const willBeSnoozed = until !== null && Date.parse(until) > Date.now();
      const countDelta = (willBeSnoozed ? 1 : 0) - (wasSnoozed ? 1 : 0);

      setConversations((prev) =>
        patchConversation(prev, previous.tenantId, previous.id, { snoozedUntil: until }),
      );
      if (countDelta !== 0) {
        setCounts((prev) =>
          prev === null
            ? prev
            : { ...prev, snoozedCount: Math.max(0, prev.snoozedCount + countDelta) },
        );
      }

      const result = await runTeamdust(
        Effect.gen(function* () {
          const rpc = yield* TeamdustClient;
          return yield* rpc["conversations.snooze"]({
            tenantId: previous.tenantId,
            conversationId: previous.id,
            until,
          });
        }),
      );
      if (accountEpochRef.current !== epoch) return;
      if (Exit.isSuccess(result)) {
        setConversations((prev) =>
          patchConversation(prev, previous.tenantId, previous.id, {
            snoozedUntil: result.value.snoozedUntil,
          }),
        );
        return;
      }
      setConversations((prev) =>
        patchConversation(prev, previous.tenantId, previous.id, {
          snoozedUntil: previous.snoozedUntil,
        }),
      );
      const refreshed = await refreshCounts(previous.tenantId, epoch);
      if (
        !refreshed &&
        countDelta !== 0 &&
        accountEpochRef.current === epoch &&
        (activeTenantIdRef.current === null || activeTenantIdRef.current === previous.tenantId)
      ) {
        setCounts((prev) =>
          prev === null
            ? prev
            : { ...prev, snoozedCount: Math.max(0, prev.snoozedCount - countDelta) },
        );
      }
    },
    [activeConversation, refreshCounts],
  );

  useEffect(() => {
    const onKeyDown = (event: KeyboardEvent) => {
      if ((event.metaKey || event.ctrlKey) && event.key.toLowerCase() === "k") {
        event.preventDefault();
        setPaletteOpen((open) => !open);
        return;
      }
      if ((event.metaKey || event.ctrlKey) && event.key === "\\") {
        event.preventDefault();
        setSidebarCollapsed((collapsed) => !collapsed);
        return;
      }
      if (event.key === "Escape" && event.shiftKey) {
        if (
          activeConversation !== null &&
          (activeConversation.isUnread || activeConversation.unreadCount > 0)
        ) {
          event.preventDefault();
          void toggleRead();
        }
        return;
      }
      if (event.key === "Escape") {
        if (paletteOpen) setPaletteOpen(false);
        else if (newChatOpen) setNewChatOpen(false);
        else if (forwardTarget !== null) setForwardTarget(null);
        else if (snoozeOpen) setSnoozeOpen(false);
        else if (shortcutsOpen) setShortcutsOpen(false);
        else if (searchActive) {
          setSearchActive(false);
          setSearchQuery("");
        } else if (threadRoot !== null) setThreadRoot(null);
        else if (replyTo !== null) setReplyTo(null);
        return;
      }
      if (paletteOpen || newChatOpen || forwardTarget !== null || snoozeOpen || shortcutsOpen) {
        return;
      }
      if (isEditableElement(event.target)) return;

      if (event.key === "/") {
        event.preventDefault();
        if (place === "activity" || place === "calendar" || place === "channel") {
          setPlace("chats");
        }
        setSearchActive(true);
        return;
      }
      if (event.key === "c") {
        event.preventDefault();
        setNewChatOpen(true);
        return;
      }
      if (place === "activity") return;
      if (event.key === "j" || event.key === "k") {
        if (visibleConversations.length === 0 || searchActive) return;
        event.preventDefault();
        const currentIdx = visibleConversations.findIndex(
          (c) => c.tenantId === selected?.tenantId && c.id === selected?.conversationId,
        );
        const delta = event.key === "j" ? 1 : -1;
        const nextIdx =
          currentIdx === -1
            ? 0
            : Math.max(0, Math.min(visibleConversations.length - 1, currentIdx + delta));
        const target = visibleConversations[nextIdx];
        if (target) {
          applySelectionWithCache({ tenantId: target.tenantId, conversationId: target.id });
          const adjacent = visibleConversations[nextIdx + delta];
          if (adjacent !== undefined) {
            handlePrefetchConversation(adjacent.tenantId, adjacent.id);
          }
        }
      } else if (event.key === "u") {
        event.preventDefault();
        void toggleRead();
      } else if (event.key === "f") {
        event.preventDefault();
        void toggleFavorite();
      } else if (event.key === "m") {
        event.preventDefault();
        void toggleMuted();
      } else if (event.key === "s") {
        event.preventDefault();
        void toggleSaved();
      } else if (event.key === "h" && activeConversation !== null) {
        event.preventDefault();
        setSnoozeOpen(true);
      } else if (event.key === "r" && messages.length > 0) {
        event.preventDefault();
        const latest = messages[messages.length - 1];
        if (latest) setReplyTo(latest);
      }
    };
    window.addEventListener("keydown", onKeyDown);
    return () => window.removeEventListener("keydown", onKeyDown);
  }, [
    activeConversation,
    applySelectionWithCache,
    forwardTarget,
    handlePrefetchConversation,
    messages,
    newChatOpen,
    paletteOpen,
    place,
    replyTo,
    searchActive,
    selected,
    shortcutsOpen,
    snoozeOpen,
    threadRoot,
    toggleFavorite,
    toggleMuted,
    toggleRead,
    toggleSaved,
    visibleConversations,
  ]);

  const removePendingMessage = useCallback((key: string, clientMessageId: string) => {
    removeInFlightPendingDraft(clientMessageId);
    setPendingMessagesByKey((prev) => {
      const current = prev[key];
      if (current === undefined) return prev;
      const next = current.filter((item) => item.clientMessageId !== clientMessageId);
      if (next.length === 0) {
        const rest = { ...prev };
        delete rest[key];
        return rest;
      }
      return { ...prev, [key]: next };
    });
  }, []);

  const updatePendingStatus = useCallback(
    (
      key: string,
      clientMessageId: string,
      nextStatus: PendingMessageStatus,
      errorMessage: string | null,
    ) => {
      setPendingMessagesByKey((prev) => {
        const current = prev[key];
        if (current === undefined) return prev;
        return {
          ...prev,
          [key]: current.map((item) =>
            item.clientMessageId === clientMessageId
              ? { ...item, status: nextStatus, errorMessage }
              : item,
          ),
        };
      });
    },
    [],
  );

  const deliverPendingMessage = useCallback(
    async (
      pending: PendingMessage,
    ): Promise<{ readonly delivered: boolean; readonly rejection: SendRejection | null }> => {
      const key = conversationCacheKey(pending.tenantId, pending.conversationId);
      const result = await runTeamdust(
        Effect.gen(function* () {
          const rpc = yield* TeamdustClient;
          return yield* rpc["messages.send"]({
            tenantId: pending.tenantId,
            conversationId: pending.conversationId,
            content: pending.contentHtml,
            format: "html",
            clientMessageId: pending.clientMessageId,
            ...(pending.subject !== null ? { subject: pending.subject } : {}),
            ...(pending.rootMessageId !== null ? { rootMessageId: pending.rootMessageId } : {}),
            ...(pending.replyToMessageId !== null && pending.rootMessageId === null
              ? { replyToMessageId: pending.replyToMessageId }
              : {}),
            ...(pending.mentions.length > 0 ? { mentions: [...pending.mentions] } : {}),
          });
        }),
      );

      if (Exit.isSuccess(result)) {
        const confirmed = result.value;
        removePendingMessage(key, pending.clientMessageId);
        if (pending.rootMessageId === null) {
          const existingCached = messageCacheRef.current.get(key) ?? [];
          const mergedCache = mergeConfirmedMessage(existingCached, confirmed);
          messageCacheRef.current.set(key, mergedCache);
          if (
            selectedRef.current?.tenantId === pending.tenantId &&
            selectedRef.current?.conversationId === pending.conversationId
          ) {
            setMessages((prev) => mergeConfirmedMessage(prev, confirmed));
          }
        } else if (
          selectedRef.current?.tenantId === pending.tenantId &&
          selectedRef.current?.conversationId === pending.conversationId &&
          threadRootRef.current?.id === pending.rootMessageId
        ) {
          setThreadReplies((prev) => mergeConfirmedMessage(prev, confirmed));
        }
        setConversations((prev) =>
          prev.map((c) =>
            c.tenantId === pending.tenantId && c.id === pending.conversationId
              ? applyConfirmedSendPreview(c, confirmed)
              : c,
          ),
        );
        return { delivered: true, rejection: null };
      }

      const failure = classifySendFailure(result.cause);
      if (failure.deterministic) {
        updatePendingStatus(key, pending.clientMessageId, "failed", failure.message);
        return {
          delivered: false,
          rejection: {
            clientMessageId: pending.clientMessageId,
            message: failure.message,
          },
        };
      }
      updatePendingStatus(key, pending.clientMessageId, "uncertain", failure.message);
      return { delivered: false, rejection: null };
    },
    [removePendingMessage, updatePendingStatus],
  );

  useEffect(() => {
    migrateLegacyOutboxToDrafts();
  }, []);

  useEffect(() => {
    activeAccountRef.current = activeAccount;
  }, [activeAccount]);

  useEffect(() => {
    accountsRef.current = accounts;
  }, [accounts]);

  const enqueueAndDeliverPending = useCallback(
    (pending: PendingMessage) => {
      const key = conversationCacheKey(pending.tenantId, pending.conversationId);
      saveInFlightPendingDraft({
        id: pending.clientMessageId,
        tenantId: pending.tenantId,
        conversationId: pending.conversationId,
        rootMessageId: pending.rootMessageId,
        html: pending.contentHtml,
        plainText: pending.plainText,
        subject: pending.subject,
        mentions: pending.mentions,
      });
      setPendingMessagesByKey((prev) => ({
        ...prev,
        [key]: [...(prev[key] ?? []), pending],
      }));
      return deliverPendingMessage(pending);
    },
    [deliverPendingMessage],
  );

  const handleSendMessage = async (payload: {
    readonly html: string;
    readonly plainText: string;
    readonly mentions: ReadonlyArray<MessageMention>;
    readonly subject?: string | undefined;
    readonly rootMessageId?: string | undefined;
  }): Promise<SendRejection | null> => {
    if (activeConversation === null) return null;
    if (activeAccount !== null && activeConversation.tenantId !== activeAccount.tenantId) {
      return {
        clientMessageId: "",
        message: "Switch back to this workspace to send.",
      };
    }
    const convId = activeConversation.id;
    const tenantId = activeConversation.tenantId;
    const clientMessageId = crypto.randomUUID();
    const quoted = replyTo !== null && !payload.rootMessageId ? replyTo : null;
    const trimmedSubject = payload.subject?.trim() || null;
    const pending: PendingMessage = {
      clientMessageId,
      tenantId,
      conversationId: convId,
      rootMessageId: payload.rootMessageId ?? null,
      replyToMessageId: quoted?.id ?? null,
      subject: trimmedSubject,
      contentHtml: payload.html,
      plainText: payload.plainText,
      mentions: payload.mentions,
      quote:
        quoted === null
          ? null
          : {
              messageId: quoted.id,
              authorName: quoted.fromDisplayName,
              content: quoted.plainText.slice(0, 240),
              timestamp: quoted.createdAt,
            },
      fromMri: activeAccount?.skypeId ?? "",
      fromDisplayName: activeAccount?.displayName ?? "You",
      createdAt: new Date().toISOString(),
      status: "sending",
      errorMessage: null,
    };

    const outcome = await enqueueAndDeliverPending(pending);
    return outcome.rejection;
  };

  const handleRetryPendingMessage = useCallback(
    (clientMessageId: string) => {
      const allPending = pendingMessagesRef.current;
      for (const [key, list] of Object.entries(allPending)) {
        const found = list.find((item) => item.clientMessageId === clientMessageId);
        if (found !== undefined) {
          const retrying: PendingMessage = {
            ...found,
            status: "sending",
            errorMessage: null,
          };
          updatePendingStatus(key, clientMessageId, "sending", null);
          void deliverPendingMessage(retrying);
          return;
        }
      }
    },
    [deliverPendingMessage, updatePendingStatus],
  );

  const handleDismissPendingMessage = useCallback((clientMessageId: string) => {
    removeInFlightPendingDraft(clientMessageId);
    setPendingMessagesByKey((prev) => {
      let changed = false;
      const next: Record<string, ReadonlyArray<PendingMessage>> = {};
      for (const [key, list] of Object.entries(prev)) {
        const filtered = list.filter((item) => item.clientMessageId !== clientMessageId);
        if (filtered.length !== list.length) {
          changed = true;
        }
        if (filtered.length > 0) {
          next[key] = filtered;
        }
      }
      return changed ? next : prev;
    });
  }, []);

  const handleSearchInConversation = useCallback(
    async (tenantId: string, conversationId: string, query: string) => {
      const result = await runTeamdust(
        Effect.gen(function* () {
          const rpc = yield* TeamdustClient;
          return yield* rpc["messages.search"]({
            tenantId,
            conversationId,
            query,
            limit: 100,
          });
        }),
      );
      return Exit.isSuccess(result) ? result.value : [];
    },
    [],
  );

  const handleLookupProfile = useCallback(
    async (target: {
      readonly tenantId: string;
      readonly mri: string;
      readonly displayName: string;
      readonly email: string | null;
    }): Promise<UserProfile | null> => {
      const activeTenant = activeAccountRef.current?.tenantId;
      if (!activeTenant || target.tenantId !== activeTenant) return null;
      const cacheKey = `${target.tenantId}:${target.mri}`;
      if (profileCacheRef.current.has(cacheKey)) {
        return profileCacheRef.current.get(cacheKey) ?? null;
      }
      const query = target.email?.trim() || target.displayName.trim();
      if (query.length === 0) return null;
      const result = await runTeamdust(
        Effect.gen(function* () {
          const rpc = yield* TeamdustClient;
          return yield* rpc["people.search"]({ tenantId: target.tenantId, query, limit: 10 });
        }),
      );
      const list = Exit.isSuccess(result) ? result.value : [];
      const found =
        list.find((p) => p.mri === target.mri) ??
        (target.email
          ? list.find((p) => p.email?.toLowerCase() === target.email?.toLowerCase())
          : undefined) ??
        null;
      profileCacheRef.current.set(cacheKey, found);
      return found;
    },
    [],
  );

  const handleStartDirectChat = useCallback(
    async (tenantId: string, mri: string) => {
      const activeTenant = activeAccountRef.current?.tenantId;
      if (!activeTenant || tenantId !== activeTenant) return;
      const existing = conversationsRef.current.find(
        (c) => c.tenantId === tenantId && c.kind === "dm" && c.otherMri === mri,
      );
      if (existing !== undefined) {
        openConversation(existing.id);
        return;
      }
      const result = await runTeamdust(
        Effect.gen(function* () {
          const rpc = yield* TeamdustClient;
          return yield* rpc["conversations.create"]({
            tenantId,
            memberMris: [mri],
          });
        }),
      );
      if (Exit.isSuccess(result)) {
        const created = result.value;
        setPlace("chats");
        applySelectionWithCache({ tenantId: created.tenantId, conversationId: created.id });
        setReplyTo(null);
        setThreadRoot(null);
        void refreshConversationsAndCounts(created.tenantId);
      }
    },
    [applySelectionWithCache, openConversation, refreshConversationsAndCounts],
  );
  const handleSendAttachment = async (file: {
    readonly fileName: string;
    readonly mimeType: string;
    readonly dataBase64: string;
    readonly caption?: string | undefined;
    readonly rootMessageId?: string | undefined;
  }): Promise<boolean> => {
    if (activeConversation === null) return false;
    const convId = activeConversation.id;
    const tenantId = activeConversation.tenantId;
    const result = await runTeamdust(
      Effect.gen(function* () {
        const rpc = yield* TeamdustClient;
        return yield* rpc["messages.sendAttachment"]({
          tenantId,
          conversationId: convId,
          fileName: file.fileName,
          mimeType: file.mimeType,
          dataBase64: file.dataBase64,
          ...(file.caption ? { caption: file.caption } : {}),
          ...(file.rootMessageId ? { rootMessageId: file.rootMessageId } : {}),
        });
      }),
    );
    if (Exit.isFailure(result)) return false;
    const key = conversationCacheKey(tenantId, convId);
    if (file.rootMessageId === undefined) {
      const existingCached = messageCacheRef.current.get(key) ?? [];
      messageCacheRef.current.set(key, mergeConfirmedMessage(existingCached, result.value));
      if (
        selectedRef.current?.tenantId === tenantId &&
        selectedRef.current?.conversationId === convId
      ) {
        setMessages((prev) => mergeConfirmedMessage(prev, result.value));
      }
    } else if (
      selectedRef.current?.tenantId === tenantId &&
      selectedRef.current?.conversationId === convId &&
      threadRootRef.current?.id === file.rootMessageId
    ) {
      setThreadReplies((prev) => mergeConfirmedMessage(prev, result.value));
    }
    void refreshConversationsAndCounts(tenantId);
    return true;
  };

  const handleForwardMessage = async (payload: {
    readonly targetConversationId: string;
    readonly comment?: string | undefined;
  }): Promise<boolean> => {
    if (forwardTarget === null || activeAccount === null) return false;
    if (forwardTarget.tenantId !== activeAccount.tenantId) {
      setError(
        `Refused to forward: message belongs to ${forwardTarget.tenantId}, active account is ${activeAccount.tenantId}.`,
      );
      return false;
    }
    const targetConv = conversations.find((c) => c.id === payload.targetConversationId);
    if (targetConv !== undefined && targetConv.tenantId !== activeAccount.tenantId) {
      setError(
        `Refused to forward: target conversation belongs to ${targetConv.tenantId}, active account is ${activeAccount.tenantId}.`,
      );
      return false;
    }
    const tenantId = forwardTarget.tenantId;
    const sourceConvId = forwardTarget.conversationId;
    const msgId = forwardTarget.id;
    const result = await runTeamdust(
      Effect.gen(function* () {
        const rpc = yield* TeamdustClient;
        return yield* rpc["messages.forward"]({
          tenantId,
          sourceConversationId: sourceConvId,
          messageId: msgId,
          targetConversationId: payload.targetConversationId,
          ...(payload.comment ? { comment: payload.comment } : {}),
        });
      }),
    );
    if (Exit.isFailure(result)) return false;
    if (
      selectedRef.current?.tenantId === tenantId &&
      selectedRef.current?.conversationId === payload.targetConversationId
    ) {
      void loadMessagesFor(tenantId, payload.targetConversationId, { preserveOlder: true });
    }
    void refreshConversationsAndCounts(tenantId);
    return true;
  };

  const handleTogglePin = async (messageId: string, pinned: boolean): Promise<void> => {
    if (activeConversation === null) return;
    const tenantId = activeConversation.tenantId;
    const convId = activeConversation.id;
    const result = await runTeamdust(
      Effect.gen(function* () {
        const rpc = yield* TeamdustClient;
        return yield* rpc["messages.pin"]({ tenantId, conversationId: convId, messageId, pinned });
      }),
    );
    if (Exit.isSuccess(result)) {
      const key = conversationCacheKey(tenantId, convId);
      const updated = result.value;
      const existingCached = messageCacheRef.current.get(key);
      if (existingCached !== undefined) {
        messageCacheRef.current.set(
          key,
          existingCached.map((m) => (m.id === messageId ? updated : m)),
        );
      }
      if (
        selectedRef.current?.tenantId === tenantId &&
        selectedRef.current?.conversationId === convId
      ) {
        setMessages((prev) => prev.map((m) => (m.id === messageId ? updated : m)));
      }
    }
  };

  const handleToggleBookmark = async (
    conversationId: string,
    messageId: string,
    bookmarked: boolean,
  ): Promise<void> => {
    const matched =
      conversations.find((c) => c.id === conversationId) ??
      bookmarkedMessages.find((b) => b.message.conversationId === conversationId)?.message;
    const tenantId = matched?.tenantId ?? activeAccount?.tenantId;
    if (!tenantId) return;
    const result = await runTeamdust(
      Effect.gen(function* () {
        const rpc = yield* TeamdustClient;
        return yield* rpc["messages.bookmark"]({ tenantId, conversationId, messageId, bookmarked });
      }),
    );
    if (Exit.isSuccess(result)) {
      const key = conversationCacheKey(tenantId, conversationId);
      const updated = result.value;
      const existingCached = messageCacheRef.current.get(key);
      if (existingCached !== undefined) {
        messageCacheRef.current.set(
          key,
          existingCached.map((m) => (m.id === messageId ? updated : m)),
        );
      }
      if (
        selectedRef.current?.tenantId === tenantId &&
        selectedRef.current?.conversationId === conversationId
      ) {
        setMessages((prev) => prev.map((m) => (m.id === messageId ? updated : m)));
      }
    }
    void refreshBookmarksAndCounts(tenantId);
  };

  const handleEditMessage = async (messageId: string, content: string): Promise<boolean> => {
    if (activeConversation === null) return false;
    const tenantId = activeConversation.tenantId;
    const convId = activeConversation.id;
    const result = await runTeamdust(
      Effect.gen(function* () {
        const rpc = yield* TeamdustClient;
        return yield* rpc["messages.edit"]({
          tenantId,
          conversationId: convId,
          messageId,
          content,
        });
      }),
    );
    if (Exit.isFailure(result)) return false;
    const key = conversationCacheKey(tenantId, convId);
    const updated = result.value;
    const existingCached = messageCacheRef.current.get(key);
    if (existingCached !== undefined) {
      messageCacheRef.current.set(
        key,
        existingCached.map((m) => (m.id === messageId ? updated : m)),
      );
    }
    if (
      selectedRef.current?.tenantId === tenantId &&
      selectedRef.current?.conversationId === convId
    ) {
      setMessages((prev) => prev.map((m) => (m.id === messageId ? updated : m)));
    }
    const hasBookmarkedMessage = bookmarkedMessagesRef.current.some(
      (entry) =>
        entry.message.tenantId === tenantId &&
        entry.message.conversationId === convId &&
        entry.message.id === messageId,
    );
    if (hasBookmarkedMessage) {
      void refreshBookmarksAndCounts(tenantId);
    }
    return true;
  };

  const handleDeleteMessage = async (messageId: string): Promise<void> => {
    if (activeConversation === null) return;
    const tenantId = activeConversation.tenantId;
    const convId = activeConversation.id;
    const result = await runTeamdust(
      Effect.gen(function* () {
        const rpc = yield* TeamdustClient;
        yield* rpc["messages.delete"]({ tenantId, conversationId: convId, messageId });
      }),
    );
    if (Exit.isFailure(result)) return;
    const key = conversationCacheKey(tenantId, convId);
    const markDeleted = (list: ReadonlyArray<Message>) =>
      list.map((m) =>
        m.id === messageId
          ? {
              ...m,
              deleted: true,
              pinned: false,
              bookmarked: false,
              contentHtml: "",
              plainText: "",
            }
          : m,
      );
    const existingCached = messageCacheRef.current.get(key);
    if (existingCached !== undefined) {
      messageCacheRef.current.set(key, markDeleted(existingCached));
    }
    if (
      selectedRef.current?.tenantId === tenantId &&
      selectedRef.current?.conversationId === convId
    ) {
      setMessages((prev) => markDeleted(prev));
    }
    const hasBookmarkedMessage = bookmarkedMessagesRef.current.some(
      (entry) =>
        entry.message.tenantId === tenantId &&
        entry.message.conversationId === convId &&
        entry.message.id === messageId,
    );
    if (hasBookmarkedMessage) {
      void refreshBookmarksAndCounts(tenantId);
    }
  };

  const handleToggleReaction = async (
    messageId: string,
    reactionKey: string,
    currentlyReacted: boolean,
  ): Promise<void> => {
    if (activeConversation === null) return;
    const tenantId = activeConversation.tenantId;
    const convId = activeConversation.id;
    const key = conversationCacheKey(tenantId, convId);
    const selfMri = activeAccount?.skypeId ?? "";
    const previousMessage = messages.find((m) => m.id === messageId) ?? null;

    const replaceMessage = (target: Message) => {
      const existingCached = messageCacheRef.current.get(key);
      if (existingCached !== undefined) {
        messageCacheRef.current.set(
          key,
          existingCached.map((m) => (m.id === messageId ? target : m)),
        );
      }
      if (
        selectedRef.current?.tenantId === tenantId &&
        selectedRef.current?.conversationId === convId
      ) {
        setMessages((prev) => prev.map((m) => (m.id === messageId ? target : m)));
      }
    };

    if (previousMessage !== null) {
      replaceMessage(
        applyOptimisticReaction(previousMessage, reactionKey, currentlyReacted, selfMri),
      );
    }

    const result = await runTeamdust(
      Effect.gen(function* () {
        const rpc = yield* TeamdustClient;
        return yield* rpc["messages.react"]({
          tenantId,
          conversationId: convId,
          messageId,
          reactionKey,
          action: currentlyReacted ? "remove" : "add",
        });
      }),
    );
    if (Exit.isSuccess(result)) {
      replaceMessage(result.value);
      return;
    }
    if (previousMessage !== null) {
      replaceMessage(previousMessage);
    }
  };

  const handleSwitchAccount = useCallback(
    async (tenantId: string) => {
      accountEpochRef.current += 1;
      activeTenantIdRef.current = tenantId;
      outOfListConversationRef.current = null;
      selectedRef.current = null;
      threadRootRef.current = null;
      loadingOlderRef.current = false;
      setSelected(null);
      setMessages([]);
      setReadReceipts([]);
      readReceiptsCacheRef.current.clear();
      paginationRef.current = EMPTY_MESSAGE_PAGINATION;
      setPagination(EMPTY_MESSAGE_PAGINATION);
      setLoadingOlderTarget(null);
      setTypingByConversation({});
      setThreadRoot(null);
      setThreadReplies([]);
      setReplyTo(null);
      setForwardTarget(null);
      await runTeamdust(
        Effect.gen(function* () {
          const rpc = yield* TeamdustClient;
          yield* rpc["accounts.switch"]({ tenantId });
        }),
      );
      void refreshAccountSlices();
    },
    [refreshAccountSlices],
  );

  useEffect(() => {
    const desktop = window.teamdustDesktop;
    if (desktop === undefined) return;
    const unsubscribeClick = desktop.onNotificationClick((target) => {
      if (
        target.tenantId !== undefined &&
        activeTenantIdRef.current !== null &&
        target.tenantId !== activeTenantIdRef.current
      ) {
        pendingNotificationTargetRef.current = target;
        void handleSwitchAccount(target.tenantId);
        return;
      }
      const existing = conversationsRef.current.find(
        (c) =>
          c.id === target.conversationId &&
          (target.tenantId === undefined || c.tenantId === target.tenantId),
      );
      if (existing !== undefined) {
        selectConversationAndJump(existing, {
          messageId: target.messageId,
          rootMessageId: target.rootMessageId ?? null,
        });
        return;
      }
      fetchAndSelectConversation({
        conversationId: target.conversationId,
        ...(target.tenantId !== undefined ? { tenantId: target.tenantId } : {}),
        ...(target.messageId !== undefined ? { messageId: target.messageId } : {}),
        ...(target.rootMessageId !== undefined ? { rootMessageId: target.rootMessageId } : {}),
      });
    });

    const unsubscribeReply = desktop.onNotificationReply((payload) => {
      if (statusRef.current?.mode === "readonly") return;
      const trimmed = payload.reply.trim();
      if (trimmed.length === 0) return;
      const tenantId = payload.tenantId ?? activeTenantIdRef.current;
      if (tenantId === null) return;
      const conversation = conversationsRef.current.find(
        (c) => c.id === payload.conversationId && c.tenantId === tenantId,
      );
      const isChannel =
        conversation !== undefined
          ? conversation.kind === "channel"
          : payload.conversationId.toLowerCase().includes("@thread.tacv2");
      const threadRootId = isChannel ? (payload.rootMessageId ?? payload.messageId ?? null) : null;
      if (isChannel && threadRootId === null) return;

      const senderAccount =
        accountsRef.current.find((acc) => acc.tenantId === tenantId) ?? activeAccountRef.current;
      const clientMessageId = crypto.randomUUID();
      const contentHtml = `<p>${escapeHtml(trimmed).replaceAll("\n", "<br/>")}</p>`;
      const pending: PendingMessage = {
        clientMessageId,
        tenantId,
        conversationId: payload.conversationId,
        rootMessageId: threadRootId,
        replyToMessageId: null,
        subject: null,
        contentHtml,
        plainText: trimmed,
        mentions: [],
        quote: null,
        fromMri: senderAccount?.skypeId ?? "",
        fromDisplayName: senderAccount?.displayName ?? "You",
        createdAt: new Date().toISOString(),
        status: "sending",
        errorMessage: null,
      };

      void enqueueAndDeliverPending(pending).then(async (outcome) => {
        if (!outcome.delivered) {
          desktop.showNotification({
            title: "Couldn’t send reply",
            body: outcome.rejection?.message ?? "Open Teamdust to retry your reply.",
            conversationId: payload.conversationId,
            tenantId,
            ...(threadRootId !== null ? { rootMessageId: threadRootId } : {}),
            allowReply: false,
          });
          return;
        }
        await runTeamdust(
          Effect.gen(function* () {
            const rpc = yield* TeamdustClient;
            yield* rpc["conversations.markRead"]({
              tenantId,
              conversationId: payload.conversationId,
              read: true,
            });
          }),
        );
        void refreshConversationsAndCounts(tenantId);
      });
    });

    const unsubscribeMarkRead = desktop.onNotificationMarkRead((target) => {
      if (statusRef.current?.mode === "readonly") return;
      const tenantId = target.tenantId ?? activeTenantIdRef.current ?? undefined;
      void runTeamdust(
        Effect.gen(function* () {
          const rpc = yield* TeamdustClient;
          yield* rpc["conversations.markRead"]({
            ...(tenantId !== undefined ? { tenantId } : {}),
            conversationId: target.conversationId,
            read: true,
          });
        }),
      ).then((result) => {
        if (Exit.isFailure(result)) return;
        void refreshConversationsAndCounts(tenantId);
      });
    });

    return () => {
      unsubscribeClick();
      unsubscribeReply();
      unsubscribeMarkRead();
    };
  }, [
    enqueueAndDeliverPending,
    fetchAndSelectConversation,
    handleSwitchAccount,
    refreshConversationsAndCounts,
    selectConversationAndJump,
  ]);

  const handleToggleAllActivityAccounts = useCallback(() => {
    const next = !showAllActivityAccountsRef.current;
    showAllActivityAccountsRef.current = next;
    activityScopeEpochRef.current += 1;
    setShowAllActivityAccounts(next);
    void refreshActivityAndCounts();
  }, [refreshActivityAndCounts]);

  const handleMarkActivityItemsRead = useCallback(
    (tenantId: string, itemIds: ReadonlyArray<string>) => {
      if (itemIds.length === 0) return;
      const idSet = new Set(itemIds);
      setActivity((prev) =>
        prev.map((item) =>
          item.tenantId === tenantId && idSet.has(item.id) ? { ...item, isUnread: false } : item,
        ),
      );
      void runTeamdust(
        Effect.gen(function* () {
          const rpc = yield* TeamdustClient;
          return yield* rpc["activity.markRead"]({
            tenantId,
            itemIds: [...itemIds],
          });
        }),
      ).then(() => {
        void refreshActivityAndCounts(tenantId);
      });
    },
    [refreshActivityAndCounts],
  );

  const handleMarkAllActivityRead = useCallback(() => {
    const allTenants = showAllActivityAccountsRef.current;
    const activeTenant = activeTenantIdRef.current;
    setActivity((prev) =>
      prev.map((item) =>
        allTenants || activeTenant === null || item.tenantId === activeTenant
          ? { ...item, isUnread: false }
          : item,
      ),
    );
    void runTeamdust(
      Effect.gen(function* () {
        const rpc = yield* TeamdustClient;
        return yield* rpc["activity.markRead"]({
          all: true,
          allTenants,
          ...(!allTenants && activeTenant !== null ? { tenantId: activeTenant } : {}),
        });
      }),
    ).then(() => {
      void refreshActivityAndCounts();
    });
  }, [refreshActivityAndCounts]);

  const handleOpenActivityItem = useCallback(
    (target: ActivityOpenTarget) => {
      handleMarkActivityItemsRead(target.tenantId, target.itemIds);
      if (activeTenantIdRef.current !== null && target.tenantId !== activeTenantIdRef.current) {
        pendingNotificationTargetRef.current = {
          tenantId: target.tenantId,
          conversationId: target.conversationId,
          messageId: target.messageId,
          rootMessageId: target.rootMessageId,
        };
        void handleSwitchAccount(target.tenantId);
        return;
      }
      openConversation(target.conversationId, target.messageId, target.rootMessageId);
    },
    [handleMarkActivityItemsRead, handleSwitchAccount, openConversation],
  );

  const handleActivityQuickReply = useCallback(
    async (input: {
      readonly tenantId: string;
      readonly conversationId: string;
      readonly messageId: string;
      readonly rootMessageId: string | null;
      readonly text: string;
      readonly itemIds: ReadonlyArray<string>;
    }): Promise<boolean> => {
      const conversation = conversationsRef.current.find(
        (c) => c.tenantId === input.tenantId && c.id === input.conversationId,
      );
      const isChannel =
        conversation !== undefined
          ? conversation.kind === "channel"
          : input.conversationId.toLowerCase().includes("@thread.tacv2");
      const threadRootId = isChannel ? (input.rootMessageId ?? input.messageId) : null;
      const result = await runTeamdust(
        Effect.gen(function* () {
          const rpc = yield* TeamdustClient;
          return yield* rpc["messages.send"]({
            tenantId: input.tenantId,
            conversationId: input.conversationId,
            content: input.text,
            ...(threadRootId !== null ? { rootMessageId: threadRootId } : {}),
          });
        }),
      );
      if (Exit.isFailure(result)) return false;
      handleMarkActivityItemsRead(input.tenantId, input.itemIds);
      return true;
    },
    [handleMarkActivityItemsRead],
  );

  const handleSetAvailability = useCallback(
    async (availability: SettableAvailability) => {
      if (activeAccount === null) return;
      const tenantId = activeAccount.tenantId;
      const result = await runTeamdust(
        Effect.gen(function* () {
          const rpc = yield* TeamdustClient;
          return yield* rpc["presence.set"]({ tenantId, availability });
        }),
      );
      if (Exit.isSuccess(result)) {
        const updated = result.value;
        setPresenceList((prev) => {
          const exists = prev.some((item) => item.mri === updated.mri);
          return exists
            ? prev.map((item) => (item.mri === updated.mri ? updated : item))
            : [...prev, updated];
        });
      }
    },
    [activeAccount],
  );

  const handleRsvp = async (eventId: string, action: MeetingRsvpAction) => {
    const matchedEvent = calendar.find((item) => item.id === eventId);
    const tenantId = matchedEvent?.tenantId ?? activeAccount?.tenantId;
    if (!tenantId) return;
    const result = await runTeamdust(
      Effect.gen(function* () {
        const rpc = yield* TeamdustClient;
        return yield* rpc["calendar.rsvp"]({ tenantId, eventId, action });
      }),
    );
    if (Exit.isSuccess(result)) {
      setCalendar((prev) => prev.map((item) => (item.id === eventId ? result.value : item)));
    }
  };

  const handleSearchPeople = useCallback(async (query: string) => {
    const result = await runTeamdust(
      Effect.gen(function* () {
        const rpc = yield* TeamdustClient;
        return yield* rpc["people.search"]({ query });
      }),
    );
    return Exit.isSuccess(result) ? result.value : [];
  }, []);

  const handleCreateChat = async (payload: {
    readonly memberMris: ReadonlyArray<string>;
    readonly topic?: string | undefined;
    readonly initialMessage?: string | undefined;
  }): Promise<boolean> => {
    if (activeAccount === null) return false;
    const tenantId = activeAccount.tenantId;
    const result = await runTeamdust(
      Effect.gen(function* () {
        const rpc = yield* TeamdustClient;
        return yield* rpc["conversations.create"]({
          tenantId,
          memberMris: [...payload.memberMris],
          ...(payload.topic ? { topic: payload.topic } : {}),
          ...(payload.initialMessage ? { initialMessage: payload.initialMessage } : {}),
        });
      }),
    );
    if (Exit.isFailure(result)) return false;
    setPlace("chats");
    applySelectionWithCache({ tenantId: result.value.tenantId, conversationId: result.value.id });
    void refreshConversationsAndCounts(result.value.tenantId);
    return true;
  };

  const handleSelectTheme = async (themeId: string) => {
    const result = await runTeamdust(
      Effect.gen(function* () {
        const rpc = yield* TeamdustClient;
        return yield* rpc["themes.select"]({ themeId });
      }),
    );
    if (Exit.isSuccess(result)) {
      setThemeState(result.value);
      applyThemeState(result.value);
    }
  };

  const handleSetAppearance = async (appearance: ThemeMode) => {
    const result = await runTeamdust(
      Effect.gen(function* () {
        const rpc = yield* TeamdustClient;
        return yield* rpc["themes.setAppearance"]({ appearance });
      }),
    );
    if (Exit.isSuccess(result)) {
      setThemeState(result.value);
      applyThemeState(result.value);
    }
  };

  const handleCreateConnection = async (name: string) => {
    const result = await runTeamdust(
      Effect.gen(function* () {
        const rpc = yield* TeamdustClient;
        return yield* rpc["localAccess.create"]({ name });
      }),
    );
    if (Exit.isFailure(result)) return null;
    void refreshLocalConnections();
    return result.value;
  };

  const handleRevokeConnection = async (id: string) => {
    await runTeamdust(
      Effect.gen(function* () {
        const rpc = yield* TeamdustClient;
        yield* rpc["localAccess.revoke"]({ id });
      }),
    );
    void refreshLocalConnections();
  };

  const selectedKey =
    selected === null ? null : conversationCacheKey(selected.tenantId, selected.conversationId);

  const displayMessages = useMemo<ReadonlyArray<DisplayMessage>>(() => {
    if (selectedKey === null) return messages;
    const pending = pendingMessagesByKey[selectedKey];
    if (pending === undefined || pending.length === 0) return messages;
    const rootPending = pending
      .filter((item) => item.rootMessageId === null)
      .map(pendingToDisplayMessage);
    return rootPending.length === 0 ? messages : [...messages, ...rootPending];
  }, [messages, pendingMessagesByKey, selectedKey]);

  const displayThreadReplies = useMemo<ReadonlyArray<DisplayMessage>>(() => {
    if (selectedKey === null || threadRoot === null) return threadReplies;
    const pending = pendingMessagesByKey[selectedKey];
    if (pending === undefined || pending.length === 0) return threadReplies;
    const replyPending = pending
      .filter((item) => item.rootMessageId === threadRoot.id)
      .map(pendingToDisplayMessage);
    return replyPending.length === 0 ? threadReplies : [...threadReplies, ...replyPending];
  }, [pendingMessagesByKey, selectedKey, threadReplies, threadRoot]);

  const paletteActions = useMemo<ReadonlyArray<PaletteAction>>(() => {
    const updateDetail = describeAppUpdateState(appUpdate);
    const launchAtLoginDetail = describeLaunchAtLogin(launchAtLogin, launchAtLoginError);
    const cliToolDetail = describeCommandLineTool(cliTool, cliToolError);
    const desktopActions: ReadonlyArray<PaletteAction> =
      typeof window !== "undefined" && window.teamdustDesktop !== undefined
        ? [
            {
              id: "check-for-updates",
              label: appUpdate?.status === "downloaded" ? "Restart to update" : "Check for updates",
              ...(updateDetail !== undefined ? { detail: updateDetail } : {}),
              group: "App",
              keywords: "update upgrade version release",
              run: () => {
                setPaletteOpen(false);
                const desktop = window.teamdustDesktop;
                if (desktop === undefined) return;
                if (appUpdate?.status === "downloaded") {
                  void desktop.installAppUpdate();
                } else {
                  void desktop.checkForAppUpdates().then((next) => {
                    if (next !== null) setAppUpdate(next);
                  });
                }
              },
            },
            {
              id: "toggle-launch-at-login",
              label: launchAtLogin?.enabled ? "Disable launch at login" : "Launch at login",
              ...(launchAtLoginDetail !== undefined ? { detail: launchAtLoginDetail } : {}),
              group: "App",
              keywords: "startup login autostart macos",
              run: () => {
                const desktop = window.teamdustDesktop;
                if (desktop === undefined) return;
                void desktop
                  .getLaunchAtLogin()
                  .then((current) => {
                    if (current === null) return null;
                    setLaunchAtLogin(current);
                    if (!current.canChange) return current;
                    return desktop.setLaunchAtLogin(!current.enabled);
                  })
                  .then((next) => {
                    if (next !== null) {
                      setLaunchAtLogin(next);
                      setLaunchAtLoginError(null);
                    }
                  })
                  .catch(() => {
                    setLaunchAtLoginError("Could not update login setting");
                  });
              },
            },
            {
              id: "link-cli-tool",
              label: "Install teamdust CLI",
              ...(cliToolDetail !== undefined ? { detail: cliToolDetail } : {}),
              group: "App",
              keywords: "cli path symlink terminal mcp",
              run: () => {
                const desktop = window.teamdustDesktop;
                if (desktop === undefined) return;
                void desktop
                  .linkCommandLineTool()
                  .then((next) => {
                    if (next !== null) {
                      setCliTool(next);
                      setCliToolError(null);
                    }
                  })
                  .catch(() => {
                    setCliToolError("Could not link CLI");
                  });
              },
            },
          ]
        : [];
    return [
      {
        id: "new-chat",
        label: "New chat",
        group: "Actions",
        keywords: "compose dm message",
        run: () => {
          setPaletteOpen(false);
          setNewChatOpen(true);
        },
      },
      {
        id: "search-messages",
        label: "Search messages",
        group: "Actions",
        keywords: "find query",
        run: () => {
          setPaletteOpen(false);
          if (place === "activity" || place === "calendar" || place === "channel") {
            setPlace("chats");
          }
          setSearchActive(true);
        },
      },
      {
        id: "bookmarked-messages",
        label: "View bookmarked messages",
        group: "Actions",
        keywords: "bookmarks saved messages",
        run: () => {
          setPaletteOpen(false);
          setPlace("saved");
          setSavedTab("messages");
          setSearchActive(false);
          setSearchQuery("");
        },
      },
      {
        id: "sync-now",
        label: "Sync now",
        keywords: "refresh reload",
        group: "Actions",
        run: () => {
          setPaletteOpen(false);
          void runTeamdust(
            Effect.gen(function* () {
              const rpc = yield* TeamdustClient;
              yield* rpc["engine.syncNow"]();
            }),
          ).then(() => void refreshAccountSlices());
        },
      },
      {
        id: "toggle-sidebar",
        label: sidebarCollapsed ? "Show sidebar" : "Hide sidebar",
        group: "View",
        run: () => {
          setPaletteOpen(false);
          setSidebarCollapsed((prev) => !prev);
        },
      },
      ...desktopActions,
      ...(activeConversation !== null
        ? [
            {
              id: "toggle-read",
              label:
                activeConversation.isUnread || activeConversation.unreadCount > 0
                  ? "Mark read"
                  : "Mark unread",
              group: `This ${conversationNoun(activeConversation)}`,
              run: () => {
                setPaletteOpen(false);
                void toggleRead();
              },
            },
            {
              id: "toggle-favorite",
              label: activeConversation.favorite ? "Remove favorite" : "Favorite",
              group: `This ${conversationNoun(activeConversation)}`,
              run: () => {
                setPaletteOpen(false);
                void toggleFavorite();
              },
            },
            {
              id: "toggle-muted",
              label: activeConversation.muted ? "Unmute conversation" : "Mute conversation",
              group: "Current chat",
              run: () => {
                setPaletteOpen(false);
                void toggleMuted();
              },
            },
            {
              id: "toggle-saved",
              label: activeConversation.saved ? "Remove from Saved" : "Save",
              group: `This ${conversationNoun(activeConversation)}`,
              run: () => {
                setPaletteOpen(false);
                void toggleSaved();
              },
            },
            {
              id: "snooze",
              label: activeConversation.snoozedUntil ? "Change snooze" : "Snooze",
              group: `This ${conversationNoun(activeConversation)}`,
              run: () => {
                setPaletteOpen(false);
                setSnoozeOpen(true);
              },
            },
          ]
        : []),
      ...SETTABLE_AVAILABILITY.filter((option) => option.value !== selfAvailability).map(
        (option) => ({
          id: `status:${option.value}`,
          label: `Set status to ${option.label}`,
          group: "Status",
          keywords: "presence availability",
          run: () => {
            setPaletteOpen(false);
            void handleSetAvailability(option.value);
          },
        }),
      ),
      ...accounts
        .filter((account) => !account.active)
        .map((account) => ({
          id: `account:${account.tenantId}`,
          label: `Switch to ${account.tenantName ?? account.displayName}`,
          detail: account.upn,
          group: "Accounts",
          keywords: "tenant workspace organisation",
          run: () => {
            setPaletteOpen(false);
            void handleSwitchAccount(account.tenantId);
          },
        })),
    ];
  }, [
    accounts,
    activeConversation,
    appUpdate,
    cliTool,
    cliToolError,
    launchAtLogin,
    launchAtLoginError,
    handleSetAvailability,
    handleSwitchAccount,
    place,
    refreshAccountSlices,
    selfAvailability,
    sidebarCollapsed,
    toggleFavorite,
    toggleMuted,
    toggleRead,
    toggleSaved,
  ]);

  if (error !== null && status === null) {
    return (
      <div className="flex h-full flex-col items-start justify-center gap-1 bg-ground px-reader pb-24">
        <h1 className="text-title text-fg">Can’t reach Teamdust</h1>
        <p className="max-w-[60ch] text-ui text-secondary">
          The local Teamdust server isn’t answering. Try again, or quit and reopen the app.
        </p>
        <p className="line-clamp-2 max-w-[60ch] text-meta text-muted select-text">{error}</p>
        <Button tone="soft" className="mt-3" onClick={() => void retryCoreSnapshot()}>
          Try again
        </Button>
      </div>
    );
  }

  if (status === null) {
    return <div className="h-full w-full bg-ground app-drag" />;
  }

  const isDesktop = window.teamdustDesktop !== undefined;
  const engineNeedsUser = status.state === "needsTeams" || status.state === "error";
  let notice: string | null = null;
  let noticeAction: "retry" | "reconnect" = "retry";
  if (engineNeedsUser) {
    notice = status.detail ?? "Sign in to Microsoft Teams on this Mac, then try again.";
  } else if (error !== null) {
    notice = "Couldn’t refresh from Teams. What you see may be out of date.";
  } else if (realtimeDegraded) {
    const lastSyncClock = status.lastSyncAt ? formatClock(status.lastSyncAt) : "";
    notice =
      lastSyncClock.length > 0
        ? `Live updates paused · Last synced ${lastSyncClock}`
        : "Live updates paused";
    noticeAction = "reconnect";
  }

  const showListPane =
    place === "chats" || place === "unread" || place === "saved" || place === "snoozed";
  let listHeading = "Chats";
  let listEmptyText = KIND_EMPTY_TEXT[kindFilter];
  if (place === "unread") {
    listHeading = "Unread";
    listEmptyText = "Nothing unread.";
  } else if (place === "saved") {
    listHeading = "Saved";
    listEmptyText = "Nothing saved.";
  } else if (place === "snoozed") {
    listHeading = "Snoozed";
    listEmptyText = "Nothing snoozed.";
  }
  if (searchActive && searchQuery.trim().length > 0) {
    listEmptyText = `No chats match “${searchQuery.trim()}”.`;
  }

  const handleSendCallChatMessage = async (text: string): Promise<string | null> => {
    const call = activeCallRef.current;
    const tenantId =
      callTenantIdRef.current ?? status?.activeTenantId ?? activeAccount?.tenantId ?? null;
    if (call === null || call.conversationId === null || tenantId === null) {
      return "No linked chat for this call.";
    }
    const html = escapePlainTextToHtml(text);
    const clientMessageId = crypto.randomUUID();
    const result = await runTeamdust(
      Effect.gen(function* () {
        const rpc = yield* TeamdustClient;
        return yield* rpc["messages.send"]({
          tenantId,
          conversationId: call.conversationId as string,
          content: html,
          format: "html",
          clientMessageId,
        });
      }),
    );
    if (Exit.isFailure(result)) {
      return classifySendFailure(result.cause).message;
    }
    const confirmed = result.value;
    const key = conversationCacheKey(tenantId, call.conversationId);
    const existingCached = messageCacheRef.current.get(key) ?? [];
    const mergedCache = mergeConfirmedMessage(existingCached, confirmed);
    messageCacheRef.current.set(key, mergedCache);
    if (activeCallRef.current?.conversationId === call.conversationId) {
      setCallChatMessages((prev) => mergeConfirmedMessage(prev, confirmed));
    }
    if (
      selectedRef.current?.tenantId === tenantId &&
      selectedRef.current?.conversationId === call.conversationId
    ) {
      setMessages((prev) => mergeConfirmedMessage(prev, confirmed));
    }
    setConversations((prev) =>
      prev.map((c) =>
        c.tenantId === tenantId && c.id === call.conversationId
          ? applyConfirmedSendPreview(c, confirmed)
          : c,
      ),
    );
    return null;
  };

  let mainPane: React.ReactNode;
  if (activeCall !== null && !callMinimized) {
    mainPane = (
      <CallStage
        call={activeCall}
        localStream={localCallStream}
        remoteTracks={remoteCallTracks}
        stats={callStats}
        speakingWhileMuted={speakingWhileMuted}
        devices={callDevices}
        deviceSelection={callDeviceSelection}
        chatMessages={callChatMessages}
        onMinimize={() => setCallMinimized(true)}
        onToggleMute={handleToggleCallMute}
        onSetMuted={handleSetCallMuted}
        onToggleCamera={handleToggleCallCamera}
        onToggleScreenShare={handleToggleCallScreenShare}
        onSelectPreset={handleSelectCallPreset}
        onChangeDevices={handleChangeCallDevices}
        onRefreshDevices={() => void refreshCallDevices()}
        onOpenChatDrawer={handleOpenCallChatDrawer}
        onSendChatMessage={handleSendCallChatMessage}
        onLeave={handleLeaveCall}
      />
    );
  } else if (showFtsSearchPane) {
    mainPane = (
      <SearchPane
        query={searchQuery}
        results={searchResults}
        searching={searching}
        onOpenConversation={openConversation}
      />
    );
  } else if (place === "activity") {
    mainPane = (
      <ActivityPane
        items={activity}
        accounts={accounts}
        activeTenantId={activeTenantId}
        showAllAccounts={showAllActivityAccounts}
        isReadOnly={status?.mode === "readonly"}
        sidebarCollapsed={sidebarCollapsed}
        shortcutsDisabled={
          paletteOpen || newChatOpen || forwardTarget !== null || snoozeOpen || shortcutsOpen
        }
        onToggleSidebar={() => setSidebarCollapsed((c) => !c)}
        onToggleAllAccounts={handleToggleAllActivityAccounts}
        onOpenItem={handleOpenActivityItem}
        onMarkItemsRead={handleMarkActivityItemsRead}
        onMarkAllRead={handleMarkAllActivityRead}
        onQuickReply={handleActivityQuickReply}
      />
    );
  } else if (place === "calendar") {
    mainPane = (
      <CalendarPane
        events={calendar}
        sidebarCollapsed={sidebarCollapsed}
        onToggleSidebar={() => setSidebarCollapsed((c) => !c)}
        onRsvp={handleRsvp}
        onOpenMeetingChat={openConversation}
        onJoinMeeting={(event) => {
          if (!event.joinUrl) return;
          setCallJoinError(null);
          setCallLaunchTarget({
            kind: "meeting",
            title: event.subject,
            joinUrl: event.joinUrl,
            ...(event.conversationId ? { conversationId: event.conversationId } : {}),
          });
        }}
      />
    );
  } else {
    mainPane = (
      <ThreadPane
        tenantId={activeTenantId}
        selfMri={activeSelfMri}
        conversation={activeConversation}
        activeAccount={activeAccount}
        showSendingAccount={accounts.length > 1}
        messages={displayMessages}
        readReceipts={readReceipts}
        jumpRequest={jumpRequest}
        hasMoreMessages={hasMoreMessages}
        loadingOlderMessages={loadingOlderMessages}
        typingUsers={activeConversation ? (typingByConversation[activeConversation.id] ?? []) : []}
        threadRoot={threadRoot}
        threadReplies={displayThreadReplies}
        presenceByMri={presenceByMri}
        replyTo={replyTo}
        showSidebarToggle={sidebarCollapsed && !showListPane}
        onToggleSidebar={() => setSidebarCollapsed((c) => !c)}
        onLoadOlderMessages={handleLoadOlderMessages}
        onJumpRequestHandled={handleJumpRequestHandled}
        onSearchInConversation={handleSearchInConversation}
        onLookupProfile={handleLookupProfile}
        onStartDirectChat={handleStartDirectChat}
        onSetReplyTo={setReplyTo}
        onOpenThread={setThreadRoot}
        onOpenForward={setForwardTarget}
        onSendMessage={handleSendMessage}
        onRetryPendingMessage={handleRetryPendingMessage}
        onDismissPendingMessage={handleDismissPendingMessage}
        onSendAttachment={handleSendAttachment}
        onEditMessage={handleEditMessage}
        onDeleteMessage={handleDeleteMessage}
        onToggleReaction={handleToggleReaction}
        onTogglePin={handleTogglePin}
        onToggleBookmark={(messageId, bookmarked) =>
          activeConversation !== null
            ? handleToggleBookmark(activeConversation.id, messageId, bookmarked)
            : Promise.resolve()
        }
        onToggleRead={() => void toggleRead()}
        onToggleFavorite={() => void toggleFavorite()}
        onToggleMuted={() => void toggleMuted()}
        onToggleSaved={() => void toggleSaved()}
        onOpenSnooze={() => setSnoozeOpen(true)}
        onStartCall={({ peerMri, peerDisplayName, conversationId, audioOnly }) => {
          setCallJoinError(null);
          setCallLaunchTarget({
            kind: "oneToOne",
            title: peerDisplayName,
            peerMri,
            peerDisplayName,
            conversationId,
            defaultAudioOnly: audioOnly,
          });
        }}
        onTyping={handleTyping}
      />
    );
  }

  return (
    <div className="flex h-full w-full flex-col overflow-hidden bg-ground">
      {activeCall !== null ? (
        <CallAudioSinks
          remoteTracks={remoteCallTracks}
          audioOutputId={callDeviceSelection.audioOutputId}
        />
      ) : null}
      {activeCall !== null && callMinimized ? (
        <CallMiniBar
          call={activeCall}
          stats={callStats}
          onExpand={() => setCallMinimized(false)}
          onToggleMute={handleToggleCallMute}
          onLeave={handleLeaveCall}
        />
      ) : null}
      {notice !== null ? (
        <div
          role="status"
          className={`flex h-10 shrink-0 items-center gap-3 border-b border-hairline pr-3 text-label text-fg-read app-drag ${
            isDesktop ? "pl-22" : "pl-5"
          }`}
        >
          <span className="min-w-0 flex-1 truncate" title={error ?? undefined}>
            {notice}
          </span>
          {noticeAction === "reconnect" ? (
            <Button
              tone="plain"
              size="small"
              disabled={reconnecting}
              onClick={() => triggerReconnect({ force: true })}
            >
              {reconnecting ? "Reconnecting…" : "Reconnect"}
            </Button>
          ) : (
            <Button tone="plain" size="small" onClick={() => void refreshAccountSlices()}>
              Try again
            </Button>
          )}
        </div>
      ) : null}

      <div className="flex min-h-0 flex-1 overflow-hidden">
        {sidebarCollapsed ? null : (
          <NavRail
            place={place}
            activeChannelId={place === "channel" ? (selected?.conversationId ?? null) : null}
            counts={counts}
            teams={teams}
            accounts={accounts}
            selfAvailability={selfAvailability}
            appUpdate={appUpdate}
            onInstallUpdate={() => {
              void window.teamdustDesktop?.installAppUpdate();
            }}
            onToggleSidebar={() => setSidebarCollapsed(true)}
            onSelectPlace={(nextPlace) => {
              setPlace(nextPlace);
              setSearchActive(false);
              setSearchQuery("");
              setThreadRoot(null);
              setReplyTo(null);
              if (nextPlace === "chats" && activeConversation?.kind === "channel") {
                const firstChat = conversations.find((c) => c.kind !== "channel");
                if (firstChat) {
                  applySelectionWithCache({
                    tenantId: firstChat.tenantId,
                    conversationId: firstChat.id,
                  });
                }
              }
            }}
            onSelectChannel={(channelId) => {
              setSearchActive(false);
              setSearchQuery("");
              selectConversationById(channelId, { nextPlace: "channel" });
            }}
            onSwitchAccount={(tenantId) => void handleSwitchAccount(tenantId)}
            onSetAvailability={(avail) => void handleSetAvailability(avail)}
          />
        )}

        {showListPane ? (
          <ConversationList
            heading={listHeading}
            emptyText={listEmptyText}
            conversations={visibleConversations}
            bookmarkedMessages={bookmarkedMessages}
            draftConversationIds={draftConversationIds}
            selected={selected}
            presenceByMri={presenceByMri}
            typingByConversation={typingByConversation}
            sidebarCollapsed={sidebarCollapsed}
            showKindFilter={place === "chats"}
            kindFilter={kindFilter}
            showSavedTabs={place === "saved"}
            savedTab={savedTab}
            onSavedTabChange={setSavedTab}
            onRemoveBookmark={(convId, msgId) => void handleToggleBookmark(convId, msgId, false)}
            searchActive={searchActive}
            searchQuery={searchQuery}
            onToggleSidebar={() => setSidebarCollapsed(false)}
            onKindFilterChange={setKindFilter}
            onSearchActiveChange={setSearchActive}
            onSearchQueryChange={setSearchQuery}
            onSelect={openConversation}
            onPrefetchConversation={handlePrefetchConversation}
            onNewChat={() => setNewChatOpen(true)}
          />
        ) : null}

        {mainPane}
      </div>

      {paletteOpen ? (
        <CommandPalette
          onClose={() => setPaletteOpen(false)}
          conversations={conversations}
          themeState={themeState}
          localConnections={localConnections}
          actions={paletteActions}
          onSelectPlace={(nextPlace) => {
            setPlace(nextPlace);
            setSearchActive(false);
            setSearchQuery("");
          }}
          onSelectConversation={openConversation}
          onSelectTheme={(id) => void handleSelectTheme(id)}
          onSetAppearance={(mode) => void handleSetAppearance(mode)}
          onCreateConnection={handleCreateConnection}
          onRevokeConnection={handleRevokeConnection}
          onOpenShortcuts={() => setShortcutsOpen(true)}
        />
      ) : null}

      {newChatOpen ? (
        <NewChatModal
          onClose={() => setNewChatOpen(false)}
          onSearchPeople={handleSearchPeople}
          onCreateChat={handleCreateChat}
        />
      ) : null}

      {forwardTarget !== null ? (
        <ForwardMessageModal
          key={forwardTarget.id}
          message={forwardTarget}
          conversations={conversations}
          onClose={() => setForwardTarget(null)}
          onForward={handleForwardMessage}
        />
      ) : null}

      <SnoozeModal
        open={snoozeOpen}
        currentlySnoozed={Boolean(activeConversation?.snoozedUntil)}
        onClose={() => setSnoozeOpen(false)}
        onSelectUntil={(until) => void snoozeActive(until)}
      />

      <ShortcutsModal open={shortcutsOpen} onClose={() => setShortcutsOpen(false)} />

      <CallPreJoinModal
        target={callLaunchTarget}
        joining={callJoining}
        error={callJoinError}
        devices={callDevices}
        deviceSelection={callDeviceSelection}
        onChangeDevices={handleChangeCallDevices}
        onRefreshDevices={() => void refreshCallDevices()}
        onClose={() => {
          if (!callJoining) setCallLaunchTarget(null);
        }}
        onJoin={handleConfirmJoinCall}
      />
    </div>
  );
}
